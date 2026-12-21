"""
Round 4 JOI Referee Checks:
  1. Table 5 expansion: + Quartiles alone, + PubYear + Quartiles (no RetYear),
     and exact-month lag within (PubYear, RetYear) cells (breaking APC identity!).
  2. Separate Pair x Year FE estimates for:
     - 2,995 uncontaminated random-pool pairs (primary)
     - 179 targeted-recovery pairs (conditioned on 2026 lifetime cited_by_count)
     - 3,174 combined pairs
  3. Article-article only pairs, Drop k = 0, Top-1% trim, Quartiles Q1-Q4.
  4. Linear pre-trend extrapolation / Rambachan-Roth-style sensitivity bound.
"""

from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd
import pyfixest as pf

from src.comprehensive_analysis import build_v4_panel


def _row(fit, term: str, label: str) -> dict:
    r = fit.tidy().loc[term]
    b, se = float(r["Estimate"]), float(r["Std. Error"])
    return {
        "Model": label,
        "Beta": b,
        "SE": se,
        "p_value": float(r["Pr(>|t|)"]),
        "IRR": float(np.exp(b)),
        "IRR_CI_Low": float(np.exp(b - 1.96 * se)),
        "IRR_CI_High": float(np.exp(b + 1.96 * se)),
        "Pct_Change": float((np.exp(b) - 1.0) * 100.0),
        "N_Obs": int(fit._N),
    }


def main() -> None:
    panel, pairs, _ = build_v4_panel(Path("outputs_v4"))
    panel["post_treated"] = panel["post"] * panel["treated"]
    panel["pt_slow"] = panel["post_treated"] * panel["is_slow_lag"]
    panel["pre_q"] = pd.qcut(panel["treated_pre_win"].rank(method="first"), 4, labels=["Q1", "Q2", "Q3", "Q4"])

    v3_dois = set(pd.read_csv("outputs_v3/matched_pairs_metadata.csv")["treated_doi"])
    tw = json.loads(Path("outputs_v4/cache_treated_works.json").read_text(encoding="utf-8"))
    article_dois = {d for d, w in tw.items() if w.get("type") == "article"}

    pairs["is_random"] = pairs["treated_doi"].isin(v3_dois)
    pairs["is_article"] = pairs["treated_doi"].isin(article_dois)
    rand_pids = set(pairs.loc[pairs["is_random"], "pair_id"])
    rec_pids = set(pairs.loc[~pairs["is_random"], "pair_id"])
    art_pids = set(pairs.loc[pairs["is_article"], "pair_id"])
    art_rand_pids = rand_pids & art_pids

    # ------------------------------------------------------------------
    # 1. Sample-Split & Robustness Matrix (Table 3B)
    # ------------------------------------------------------------------
    rob_rows = []
    # (a) Primary: 2,995 uncontaminated random-pool pairs
    fit_rand = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(rand_pids)], vcov={"CRV1": "pair_id"})
    rob_rows.append(_row(fit_rand, "post_treated", "Primary: Random-pool pairs (N_pairs=2,995)"))

    # (b) 179 targeted-recovery pairs
    fit_rec = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(rec_pids)], vcov={"CRV1": "pair_id"})
    rob_rows.append(_row(fit_rec, "post_treated", "Recovered-only pairs (N_pairs=179)"))

    # (c) Combined 3,174 pairs
    fit_comb = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    rob_rows.append(_row(fit_comb, "post_treated", "Combined sample (N_pairs=3,174)"))

    # (d) Article-article only (random-pool & combined)
    fit_art_rand = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(art_rand_pids)], vcov={"CRV1": "pair_id"})
    rob_rows.append(_row(fit_art_rand, "post_treated", f"Article-article only, random pool (N_pairs={len(art_rand_pids):,})"))

    fit_art_all = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(art_pids)], vcov={"CRV1": "pair_id"})
    rob_rows.append(_row(fit_art_all, "post_treated", f"Article-article only, combined (N_pairs={len(art_pids):,})"))

    # (e) Drop k = 0 (random-pool & combined)
    fit_nk0_rand = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[(panel["pair_id"].isin(rand_pids)) & (panel["rel_time"] != 0)], vcov={"CRV1": "pair_id"})
    rob_rows.append(_row(fit_nk0_rand, "post_treated", "Drop k = 0, random pool"))

    fit_nk0_all = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["rel_time"] != 0], vcov={"CRV1": "pair_id"})
    rob_rows.append(_row(fit_nk0_all, "post_treated", "Drop k = 0, combined"))

    # (f) Top-1% trim & Quartiles (on random pool and combined)
    p99 = pairs["treated_pre_cum"].quantile(0.99)
    trim_pids = set(pairs.loc[pairs["treated_pre_cum"] <= p99, "pair_id"])
    fit_trim = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(trim_pids)], vcov={"CRV1": "pair_id"})
    rob_rows.append(_row(fit_trim, "post_treated", "Top-1% citation trim (combined)"))

    for q in ("Q1", "Q2", "Q3", "Q4"):
        fit_q = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pre_q"] == q], vcov={"CRV1": "pair_id"})
        rob_rows.append(_row(fit_q, "post_treated", f"Pre-citation quartile {q}"))

    rob_df = pd.DataFrame(rob_rows)
    rob_df.to_csv("outputs_v4/table_r4_robustness_main.csv", index=False)
    print("\n=== TABLE 3B: SAMPLE-SPLIT & CORE ROBUSTNESS ===\n", rob_df[["Model", "Beta", "SE", "Pct_Change", "N_Obs"]].to_string(index=False))

    # ------------------------------------------------------------------
    # 2. Table 5 Expansion: + Quartiles alone, + PubYear + Quartiles,
    #    and Within-(PubYear, RetYear) Exact-Month Lag!
    # ------------------------------------------------------------------
    q_terms = []
    for q in ("Q2", "Q3", "Q4"):
        col = f"pt_{q}"
        panel[col] = panel["post_treated"] * (panel["pre_q"] == q).astype(int)
        q_terms.append(col)
    py_terms = []
    for py in range(2013, 2019):
        col = f"pt_py_{py}"
        panel[col] = panel["post_treated"] * (panel["pub_year"] == py).astype(int)
        py_terms.append(col)

    # Exact-month lag centered (in years = months / 12) + within-(PubYear, RetYear) cell FE
    panel["pt_exact_lag_yrs"] = panel["post_treated"] * (panel["exact_lag_months"] / 12.0)
    panel["pt_exact_slow24"] = panel["post_treated"] * (panel["exact_lag_months"] > 24.0).astype(int)
    panel["pub_ret_cell"] = panel["pub_year"].astype(str) + "_" + panel["ret_year"].astype(str)
    cell_terms = []
    for cell_val in sorted(panel["pub_ret_cell"].unique())[1:]:
        col = f"pt_c_{cell_val}"
        panel[col] = panel["post_treated"] * (panel["pub_ret_cell"] == cell_val).astype(int)
        cell_terms.append(col)

    t5_rows = []
    # (i) + Quartiles alone
    fit_q_only = pf.fepois(f"citations ~ post_treated + pt_slow + {' + '.join(q_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    t5_rows.append(_row(fit_q_only, "pt_slow", "2a. + Pre-Citation Quartiles alone (Slow lag >= 3)"))
    # (ii) + PubYear FE + Quartiles (without RetYear FE)
    fit_py_q = pf.fepois(f"citations ~ post_treated + pt_slow + {' + '.join(py_terms + q_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    t5_rows.append(_row(fit_py_q, "pt_slow", "2b. + PubYear FE + Quartiles (no RetYear FE)"))
    # (iii) Exact-month continuous lag (years) within (PubYear, RetYear) cells!
    fit_within_cont = pf.fepois(f"citations ~ post_treated + pt_exact_lag_yrs + {' + '.join(cell_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    t5_rows.append(_row(fit_within_cont, "pt_exact_lag_yrs", "6a. Within-(PubYear x RetYear): Exact lag (years)"))
    # (iv) Exact-month >24mo binary within (PubYear, RetYear) cells!
    fit_within_bin = pf.fepois(f"citations ~ post_treated + pt_exact_slow24 + {' + '.join(cell_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    t5_rows.append(_row(fit_within_bin, "pt_exact_slow24", "6b. Within-(PubYear x RetYear): Exact lag > 24 mo"))

    t5_df = pd.DataFrame(t5_rows)
    t5_df.to_csv("outputs_v4/table_r4_lag_within_cell.csv", index=False)
    print("\n=== TABLE 5 EXPANSION (QUARTILES & WITHIN-CELL EXACT LAG) ===\n", t5_df[["Model", "Beta", "SE", "p_value", "N_Obs"]].to_string(index=False))

    # ------------------------------------------------------------------
    # 3. Linear Pre-Trend Extrapolation / Rambachan-Roth-style Bound
    # ------------------------------------------------------------------
    es_bal = pd.read_csv("outputs_v4/table3_balanced_v4.csv")
    b_m3 = float(es_bal.loc[es_bal["rel_time"] == -3, "Beta"].values[0])
    b_m1 = 0.0
    slope_per_yr = (b_m1 - b_m3) / 2.0  # -0.0356 per year
    b_p5 = float(es_bal.loc[es_bal["rel_time"] == 5, "Beta"].values[0])
    se_p5 = float(es_bal.loc[es_bal["rel_time"] == 5, "SE"].values[0])
    extrap_p5 = slope_per_yr * 6.0  # 6 years from k=-1 to k=+5
    net_p5 = b_p5 - extrap_p5
    print(f"\n=== PRE-TREND EXTRAPOLATION BOUND (Balanced lag>=3) ===")
    print(f"Pre-trend slope (k=-3 to k=-1): {slope_per_yr:.4f}/yr; extrapolated drift at k=+5: {extrap_p5:.4f}")
    print(f"Observed k=+5: {b_p5:.4f} (SE={se_p5:.4f}); Net of linear drift: {net_p5:.4f} (IRR={np.exp(net_p5):.3f}, {(np.exp(net_p5)-1)*100:.1f}%, z={net_p5/se_p5:.2f})")


if __name__ == "__main__":
    main()
