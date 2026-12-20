"""
1. Recover caliper-excluded high-cited papers by querying OpenAlex with a targeted
   cited_by_count bracket within their (journal, pub_year) cell.
2. Audit a stratified sample of 120 retracted papers' citing works in k=0 and k=+1
   to quantify retraction-notice citations and author self-citations.
"""

from __future__ import annotations

import json
import time
from pathlib import Path

import numpy as np
import pandas as pd
import requests

from src.data_pipeline import (
    OPENALEX_WORKS_URL,
    OpenAlexClient,
    build_matched_panel,
    load_and_filter_retraction_watch,
)


def recover_unmatched_controls(
    api_key: str,
    src_dir: Path = Path("outputs_v3"),
    dst_dir: Path = Path("outputs_v4"),
) -> None:
    dst_dir.mkdir(parents=True, exist_ok=True)
    rw_path = src_dir / "retraction_watch.csv"
    cohort, all_ret = load_and_filter_retraction_watch(rw_path, max_papers=None)
    tw = json.loads((src_dir / "cache_treated_works.json").read_text(encoding="utf-8"))
    cp = json.loads((src_dir / "cache_control_pool.json").read_text(encoding="utf-8"))

    # Find which DOIs failed matching under current pool
    _, pairs_old = build_matched_panel(cohort, tw, cp, all_ret)
    matched_dois = set(pairs_old["treated_doi"])

    client = OpenAlexClient(api_key=api_key)
    select_fields = (
        "id,doi,publication_year,publication_date,type,cited_by_count,"
        "counts_by_year,primary_location,is_retracted"
    )

    unmatched_rows = [
        r for _, r in cohort.iterrows()
        if r["doi_norm"] not in matched_dois and r["doi_norm"] in tw
    ]
    print(f"[Recover] Targeting {len(unmatched_rows)} caliper/pool-unmatched treated papers...")

    recovered_calls = 0
    for idx, r in enumerate(unmatched_rows):
        w = tw[r["doi_norm"]]
        src_id = ((w.get("primary_location") or {}).get("source") or {}).get("id")
        if not src_id:
            continue
        py = int(r["pub_year"])
        c_tot = int(w.get("cited_by_count") or 0)
        lo = max(0, int(0.4 * c_tot))
        hi = max(5, int(1.6 * c_tot) + 5)
        short_src = src_id.split("/")[-1]
        key = f"{src_id}::{py}"
        try:
            data = client._get(
                OPENALEX_WORKS_URL,
                {
                    "filter": (
                        f"primary_location.source.id:{short_src},"
                        f"publication_year:{py},"
                        f"is_retracted:false,"
                        f"type:article,"
                        f"cited_by_count:{lo}-{hi}"
                    ),
                    "per-page": 25,
                    "sample": 25,
                    "seed": 42,
                    "select": select_fields,
                },
            )
            existing_ids = {x.get("id") for x in cp.get(key, [])}
            new_cands = [x for x in data.get("results", []) if x.get("id") not in existing_ids]
            cp.setdefault(key, []).extend(new_cands)
            recovered_calls += 1
        except Exception as exc:
            print(f"[Recover] Skipped {r['doi_norm']}: {exc}")

        if idx % 25 == 0 or idx == len(unmatched_rows) - 1:
            (dst_dir / "cache_control_pool.json").write_text(json.dumps(cp), encoding="utf-8")

    (dst_dir / "cache_treated_works.json").write_text(json.dumps(tw), encoding="utf-8")
    if not (dst_dir / "retraction_watch.csv").exists():
        (dst_dir / "retraction_watch.csv").write_bytes(rw_path.read_bytes())
    print(f"[Recover] Finished {recovered_calls} targeted range queries.")


def audit_citing_works(
    api_key: str,
    src_dir: Path = Path("outputs_v3"),
    out_json: Path = Path("outputs_v4/citing_audit.json"),
    n_sample: int = 100,
) -> None:
    pairs = pd.read_csv(src_dir / "matched_pairs_metadata.csv")
    tw = json.loads((src_dir / "cache_treated_works.json").read_text(encoding="utf-8"))

    # Stratified sample: half fast lag=2, half slow lag>2, among papers with post-retraction citations
    fast = pairs[pairs["ret_lag"] == 2].sample(n=min(n_sample // 2, (pairs["ret_lag"] == 2).sum()), random_state=42)
    slow = pairs[pairs["ret_lag"] > 2].sample(n=min(n_sample // 2, (pairs["ret_lag"] > 2).sum()), random_state=42)
    sample_df = pd.concat([fast, slow], ignore_index=True)

    client = OpenAlexClient(api_key=api_key)
    total_cites_checked = 0
    notice_cites = 0
    self_cites = 0
    papers_audited = 0

    for _, row in sample_df.iterrows():
        w = tw.get(row["treated_doi"])
        if not w:
            continue
        wid = w["id"].split("/")[-1]
        ry = int(row["ret_year"])
        # Fetch treated authors via full work endpoint
        try:
            full_w = client._get(f"https://api.openalex.org/works/{wid}", {"select": "id,authorships"})
            t_authors = {
                a["author"]["id"]
                for a in full_w.get("authorships", [])
                if a.get("author") and a["author"].get("id")
            }
            citing = client._get(
                OPENALEX_WORKS_URL,
                {
                    "filter": f"cites:{wid},publication_year:{ry}|{ry+1}",
                    "per-page": 50,
                    "select": "id,title,type,authorships",
                },
            ).get("results", [])
        except Exception:
            continue

        papers_audited += 1
        for cw in citing:
            total_cites_checked += 1
            title = (cw.get("title") or "").lower()
            ctype = (cw.get("type") or "").lower()
            if (
                "retract" in title
                or "erratum" in title
                or "corrigendum" in title
                or ctype in {"erratum", "retraction"}
            ):
                notice_cites += 1
            c_authors = {
                a["author"]["id"]
                for a in cw.get("authorships", [])
                if a.get("author") and a["author"].get("id")
            }
            if t_authors and c_authors and (t_authors & c_authors):
                self_cites += 1

    summary = {
        "papers_audited": papers_audited,
        "total_citing_works_k0_k1": total_cites_checked,
        "retraction_notice_cites": notice_cites,
        "retraction_notice_share": notice_cites / total_cites_checked if total_cites_checked else 0.0,
        "self_cites": self_cites,
        "self_cite_share": self_cites / total_cites_checked if total_cites_checked else 0.0,
    }
    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(json.dumps(summary, indent=2), encoding="utf-8")
    print("[Citing Audit]", summary)


if __name__ == "__main__":
    key = "uiDDRkdordWhPdR5lKWJRm"
    recover_unmatched_controls(key)
    audit_citing_works(key)
