"""
Standalone Placebo Falsification Test for Retraction Watch + OpenAlex PPML Study.

Assigns each matched pair a fake retraction year shifted 2 years earlier
(fake_ret_year = ret_year - 2) and restricts the sample to years strictly
prior to the actual retraction (year < ret_year) so that no true post-retraction
effect contaminates the placebo window. Re-estimates PPML DiD using pyfixest.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import numpy as np
import pandas as pd
import pyfixest as pf

from src.data_pipeline import (
    extract_yearly_citations,
    load_and_filter_retraction_watch,
    normalize_doi,
)


def run_placebo_test(
    outputs_dir: str | Path = "outputs",
    out_csv: str | Path = "output/table4_placebo_robustness.csv",
) -> pd.DataFrame:
    out_dir = Path(outputs_dir)
    pairs_df = pd.read_csv(out_dir / "matched_pairs_metadata.csv")
    treated_works = json.loads((out_dir / "cache_treated_works.json").read_text(encoding="utf-8"))
    control_pool = json.loads((out_dir / "cache_control_pool.json").read_text(encoding="utf-8"))

    # Build lookup for control works by OpenAlex ID
    ctrl_by_id = {}
    for cell_list in control_pool.values():
        for w in cell_list:
            if w.get("id"):
                ctrl_by_id[w["id"]] = w

    rows = []
    for _, pair in pairs_df.iterrows():
        pair_id = int(pair["pair_id"])
        pub_year = int(pair["pub_year"])
        ret_year = int(pair["ret_year"])
        fake_ret_year = ret_year - 2
        if fake_ret_year <= pub_year:
            continue

        t_work = treated_works.get(pair["treated_doi"])
        c_work = ctrl_by_id.get(pair["control_id"])
        if not t_work or not c_work:
            continue

        t_cites = extract_yearly_citations(t_work, pub_year, ret_year - 1)
        c_cites = extract_yearly_citations(c_work, pub_year, ret_year - 1)

        # Restrict strictly to pre-actual-retraction years: [pub_year, ret_year - 1]
        for yr in range(pub_year, ret_year):
            fake_post = int(yr >= fake_ret_year)
            for tr, pid_str, cmap in (
                (1, f"T_{pair_id}", t_cites),
                (0, f"C_{pair_id}", c_cites),
            ):
                rows.append(
                    {
                        "paper_id": pid_str,
                        "pair_id": pair_id,
                        "treated": tr,
                        "year": yr,
                        "pair_year": f"{pair_id}_{yr}",
                        "fake_post": fake_post,
                        "fake_post_treated": fake_post * tr,
                        "citations": int(cmap.get(yr, 0)),
                    }
                )

    df = pd.DataFrame(rows)
    results = []
    for label, fe in (
        ("Placebo TWFE PPML (paper + year FE)", "paper_id + year"),
        ("Placebo Pair x Year FE PPML", "paper_id + pair_year"),
    ):
        fit = pf.fepois(
            f"citations ~ fake_post_treated | {fe}",
            data=df,
            vcov={"CRV1": "pair_id"},
        )
        r = fit.tidy().loc["fake_post_treated"]
        b, se = float(r["Estimate"]), float(r["Std. Error"])
        results.append(
            {
                "Specification": label,
                "Beta": b,
                "SE": se,
                "z-stat": float(r["t value"]),
                "p-value": float(r["Pr(>|t|)"]),
                "IRR": float(np.exp(b)),
                "N obs": int(fit._N),
            }
        )

    res_df = pd.DataFrame(results)
    Path(out_csv).parent.mkdir(parents=True, exist_ok=True)
    res_df.to_csv(out_csv, index=False)
    return res_df


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser()
    p.add_argument("--outputs-dir", default="outputs_v2")
    args = p.parse_args()
    df_res = run_placebo_test(outputs_dir=args.outputs_dir)
    print(f"=== PLACEBO FALSIFICATION TEST ({args.outputs_dir}: fake_ret_year = ret_year - 2, year < ret_year) ===")
    print(df_res.to_string(index=False))
