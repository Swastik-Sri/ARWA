"""
Per-paper OpenAlex citing-work audit in k in {0, +1} on the 2,995 primary random pool:
- Samples 50 fast-lag (lag = 2) and 50 slow-lag (lag >= 3) retracted articles
  from outputs_v3/matched_pairs_metadata.csv (the 2,995 random-pool pairs).
- Audits citing works in OpenAlex during {ret_year, ret_year + 1} via keep-alive
  HTTP requests (threaded with IPv4 socket forcing to avoid Windows IPv6 stall):
  * Retraction/erratum notice: work.type in {'erratum', 'retraction'} OR
    title contains 'retract', 'erratum', or 'corrigendum' (case-insensitive).
  * Self-citation: non-empty intersection of OpenAlex author.id sets between
    the retracted work and the citing work.
- Saves per-paper counts to outputs_v4/citing_audit_per_paper.csv and computes:
  1. Unweighted pooled shares across the 100 audited articles.
  2. Post-stratified population-weighted shares (weighting Fast and Slow strata
     by their exact shares in the 2,995 primary pool: 1,086/2,995 and 1,909/2,995).
  3. 1,000-replicate stratified paper-cluster bootstrap 95% confidence intervals.
"""

from __future__ import annotations

import json
import socket
import threading
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import numpy as np
import pandas as pd
import requests
import urllib3.util.connection as urllib3_cn

# Force IPv4 on Windows to prevent 15s IPv6 DNS/socket fallback delays
urllib3_cn.allowed_gai_family = lambda: socket.AF_INET

API_KEY = "uiDDRkdordWhPdR5lKWJRm"
_local = threading.local()


def get_session() -> requests.Session:
    if not hasattr(_local, "session"):
        s = requests.Session()
        s.headers.update({"User-Agent": "ARWA-Audit/1.0"})
        _local.session = s
    return _local.session


def fetch_json(url: str) -> dict:
    s = get_session()
    for attempt in range(4):
        try:
            r = s.get(url, timeout=25)
            if r.status_code == 429:
                time.sleep(1.0 + attempt)
                continue
            r.raise_for_status()
            return r.json()
        except Exception:
            if attempt == 3:
                raise
            time.sleep(0.5 * (attempt + 1))
    return {}


def audit_one(row: dict, t_cache: dict) -> dict:
    doi = str(row["treated_doi"]).lower().strip()
    tw = t_cache.get(doi)
    if not tw:
        u = f"https://api.openalex.org/works/https://doi.org/{urllib.parse.quote(doi)}?api_key={API_KEY}"
        tw = fetch_json(u)
    wid = tw["id"].split("/")[-1]
    tw_full = fetch_json(
        f"https://api.openalex.org/works/{wid}?select=id,authorships&api_key={API_KEY}"
    )
    t_authors = {
        a["author"]["id"]
        for a in tw_full.get("authorships", [])
        if a.get("author") and a["author"].get("id")
    }
    ret_y = int(row["ret_year"])
    flt = f"cites:{wid},publication_year:{ret_y}|{ret_y + 1}"
    u_cite = (
        f"https://api.openalex.org/works?filter={urllib.parse.quote(flt)}"
        f"&select=id,title,type,publication_year,authorships&per-page=200&api_key={API_KEY}"
    )
    res = fetch_json(u_cite)
    citing_works = res.get("results", [])

    n_cites = 0
    n_notice = 0
    n_self = 0
    for cw in citing_works:
        n_cites += 1
        wtype = str(cw.get("type") or "").lower()
        title = str(cw.get("title") or "").lower()
        if wtype in {"erratum", "retraction"} or any(
            tok in title for tok in ("retract", "erratum", "corrigendum")
        ):
            n_notice += 1
        c_authors = {
            a["author"]["id"]
            for a in cw.get("authorships", [])
            if a.get("author") and a["author"].get("id")
        }
        if t_authors & c_authors:
            n_self += 1

    return {
        "pair_id": int(row["pair_id"]),
        "treated_doi": doi,
        "stratum": "fast_lag2" if int(row["ret_lag"]) <= 2 else "slow_lag3plus",
        "ret_lag": int(row["ret_lag"]),
        "ret_year": ret_y,
        "n_citing_k0_k1": n_cites,
        "n_notice": n_notice,
        "n_self": n_self,
    }


def main() -> None:
    meta_v3 = pd.read_csv("outputs_v3/matched_pairs_metadata.csv")
    n_fast_pop = int((meta_v3["ret_lag"] <= 2).sum())
    n_slow_pop = int((meta_v3["ret_lag"] >= 3).sum())
    n_pop = len(meta_v3)

    fast_sample = meta_v3[meta_v3["ret_lag"] <= 2].sample(n=50, random_state=42)
    slow_sample = meta_v3[meta_v3["ret_lag"] >= 3].sample(n=50, random_state=42)
    sample_records = pd.concat([fast_sample, slow_sample], ignore_index=True).to_dict("records")

    t_cache = json.loads(Path("outputs_v3/cache_treated_works.json").read_text(encoding="utf-8"))

    rows = []
    with ThreadPoolExecutor(max_workers=6) as ex:
        futs = [ex.submit(audit_one, rec, t_cache) for rec in sample_records]
        for i, fut in enumerate(as_completed(futs), 1):
            rows.append(fut.result())
            if i % 25 == 0:
                print(f"Audited {i}/100 papers...", flush=True)

    df = pd.DataFrame(rows).sort_values(["stratum", "pair_id"]).reset_index(drop=True)
    Path("outputs_v4/citing_audit_per_paper.csv").write_text(df.to_csv(index=False), encoding="utf-8")

    tot_c = int(df["n_citing_k0_k1"].sum())
    tot_n = int(df["n_notice"].sum())
    tot_s = int(df["n_self"].sum())

    f_df = df[df["stratum"] == "fast_lag2"]
    s_df = df[df["stratum"] == "slow_lag3plus"]

    def post_strat_ratio(f_sub: pd.DataFrame, s_sub: pd.DataFrame, col: str) -> float:
        num = n_fast_pop * f_sub[col].mean() + n_slow_pop * s_sub[col].mean()
        den = n_fast_pop * f_sub["n_citing_k0_k1"].mean() + n_slow_pop * s_sub["n_citing_k0_k1"].mean()
        return float(num / den) if den > 0 else 0.0

    w_notice = post_strat_ratio(f_df, s_df, "n_notice")
    w_self = post_strat_ratio(f_df, s_df, "n_self")

    rng = np.random.default_rng(42)
    boot_notice, boot_self = [], []
    boot_unw_notice, boot_unw_self = [], []
    nf, ns = len(f_df), len(s_df)
    for _ in range(1000):
        fi = f_df.iloc[rng.integers(0, nf, size=nf)]
        si = s_df.iloc[rng.integers(0, ns, size=ns)]
        boot_notice.append(post_strat_ratio(fi, si, "n_notice"))
        boot_self.append(post_strat_ratio(fi, si, "n_self"))
        comb = pd.concat([fi, si], ignore_index=True)
        cc = comb["n_citing_k0_k1"].sum()
        boot_unw_notice.append(comb["n_notice"].sum() / cc if cc else 0.0)
        boot_unw_self.append(comb["n_self"].sum() / cc if cc else 0.0)

    summary = {
        "papers_audited": len(df),
        "n_fast_sample": nf,
        "n_slow_sample": ns,
        "pop_fast": n_fast_pop,
        "pop_slow": n_slow_pop,
        "pop_total": n_pop,
        "pop_weight_fast": n_fast_pop / n_pop,
        "pop_weight_slow": n_slow_pop / n_pop,
        "total_citing_works_k0_k1": tot_c,
        "fast_citing_works": int(f_df["n_citing_k0_k1"].sum()),
        "slow_citing_works": int(s_df["n_citing_k0_k1"].sum()),
        "retraction_notice_cites_unweighted": tot_n,
        "retraction_notice_share_unweighted": float(tot_n / tot_c),
        "retraction_notice_unw_boot_ci": [float(np.percentile(boot_unw_notice, 2.5)), float(np.percentile(boot_unw_notice, 97.5))],
        "retraction_notice_share_weighted": w_notice,
        "retraction_notice_weighted_boot_ci": [float(np.percentile(boot_notice, 2.5)), float(np.percentile(boot_notice, 97.5))],
        "self_cites_unweighted": tot_s,
        "self_cite_share_unweighted": float(tot_s / tot_c),
        "self_cite_unw_boot_ci": [float(np.percentile(boot_unw_self, 2.5)), float(np.percentile(boot_unw_self, 97.5))],
        "self_cite_share_weighted": w_self,
        "self_cite_weighted_boot_ci": [float(np.percentile(boot_self, 2.5)), float(np.percentile(boot_self, 97.5))],
        "fast_notice_share": float(f_df["n_notice"].sum() / f_df["n_citing_k0_k1"].sum()),
        "slow_notice_share": float(s_df["n_notice"].sum() / s_df["n_citing_k0_k1"].sum()),
        "fast_self_share": float(f_df["n_self"].sum() / f_df["n_citing_k0_k1"].sum()),
        "slow_self_share": float(s_df["n_self"].sum() / s_df["n_citing_k0_k1"].sum()),
    }
    Path("outputs_v4/citing_audit_weighted.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")
    print(json.dumps(summary, indent=2))


if __name__ == "__main__":
    main()
