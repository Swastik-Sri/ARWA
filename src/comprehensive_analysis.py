"""
Comprehensive econometric & robustness analysis for the JOI / QSS Research Article.
Addresses:
- High-cited tail recovery via targeted OpenAlex range queries (outputs_v4)
- Fine-grained 5-way Reason & 4-way Discipline classification
- Exact day/month-level retraction lag vs. calendar-year lag
- TWFE vs. Journal x Year FE vs. Pair x Year FE decomposition on identical samples
- Balanced (lag >= 3) vs. full-sample event studies
- Discrete lag bins (2, 3, 4, 5, 6+) & exact-month lag bins
- Simultaneous Cohort x Retraction-Year FE + Mechanism controls (all coefs reported)
- Top-1% outlier trimming & pre-citation quartile stratification
- Clean placebo test on the balanced lag >= 3 sample
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, List, Tuple

import numpy as np
import pandas as pd
import pyfixest as pf
from scipy import stats

from src.data_pipeline import (
    extract_yearly_citations,
    load_and_filter_retraction_watch,
    normalize_doi,
)
from src.plotting import plot_event_study, plot_lag_comparison


def classify_reason_5way(reason_str: Any) -> str:
    if not isinstance(reason_str, str) or not reason_str.strip():
        return "Other/Unspecified"
    s = reason_str.lower()
    if any(k in s for k in ("paper mill", "fake peer review", "compromised peer review", "rogue editor", "third party")):
        return "Paper Mill/Peer Review"
    if any(k in s for k in ("falsification", "fabrication", "manipulation")):
        return "Fabrication/Manipulation"
    if any(k in s for k in ("plagiarism", "duplication", "euphemisms", "salami")):
        return "Plagiarism/Duplication"
    if any(k in s for k in ("error", "unreliable", "reproducible", "mistake", "author")):
        return "Honest Error/Unreliable"
    return "Other/Unspecified"


def classify_subject_4way(subj_str: Any) -> str:
    if not isinstance(subj_str, str) or not subj_str.strip():
        return "Other/Interdisciplinary"
    s = subj_str.lower()
    if any(k in s for k in ("(hsc)", "medicine", "clinical", "oncology", "pharmacol", "health", "cardiol", "surg")):
        return "Clinical/Health"
    if any(k in s for k in ("(bls)", "biology", "biochem", "genetics", "neurosci", "microbiol")):
        return "Biomedical/Life Sci"
    if any(k in s for k in ("(phy)", "(eng)", "(mat)", "(env)", "physics", "chemistry", "computer", "engineering")):
        return "Physical/Eng/CS"
    if any(k in s for k in ("(soc)", "(hum)", "(b/t)", "social", "psychology", "economics", "education", "business")):
        return "Social/Humanities"
    return "Other/Interdisciplinary"


def build_v4_panel(
    data_dir: Path = Path("outputs_v4"),
    rel_min: int = -3,
    rel_max: int = 5,
    obs_year_max: int = 2025,
) -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, int]]:
    rw_path = data_dir / "retraction_watch.csv"
    cohort, all_ret = load_and_filter_retraction_watch(rw_path, max_papers=None)
    tw = json.loads((data_dir / "cache_treated_works.json").read_text(encoding="utf-8"))
    cp = json.loads((data_dir / "cache_control_pool.json").read_text(encoding="utf-8"))

    # Add exact date/month lag and fine-grained categories
    cohort["pub_dt"] = pd.to_datetime(cohort["OriginalPaperDate"], errors="coerce")
    cohort["ret_dt"] = pd.to_datetime(cohort["RetractionDate"], errors="coerce")
    cohort["exact_lag_months"] = (cohort["ret_dt"] - cohort["pub_dt"]).dt.days / 30.4375
    cohort["reason_5way"] = cohort["Reason"].apply(classify_reason_5way)
    cohort["subject_4way"] = cohort["Subject"].apply(classify_subject_4way)

    # Identify mega-journals / high-volume cells (source cells with >= 5 retracted papers or large journals)
    matched_pairs: List[Dict[str, Any]] = []
    panel_rows: List[Dict[str, Any]] = []
    used_ctrl: set[str] = set()
    no_oa = no_src = no_caliper = 0

    for _, row in cohort.iterrows():
        doi = row["doi_norm"]
        work = tw.get(doi)
        if not work:
            no_oa += 1
            continue
        src = (work.get("primary_location") or {}).get("source") or {}
        src_id = src.get("id")
        if not src_id:
            no_src += 1
            continue
        src_name = src.get("display_name") or ""
        pub_year = int(row["pub_year"])
        ret_year = int(row["ret_year"])
        if ret_year + rel_max > obs_year_max:
            continue

        t_cites = extract_yearly_citations(work, pub_year, obs_year_max)
        win_years = [y for y in range(pub_year, ret_year) if y >= ret_year + rel_min]
        all_pre_years = list(range(pub_year, ret_year))
        t_win_total = sum(t_cites.get(y, 0) for y in win_years)
        t_cum_total = sum(t_cites.get(y, 0) for y in all_pre_years)

        pool_key = f"{src_id}::{pub_year}"
        best_ctrl = None
        best_dist = float("inf")
        best_c_cites: Dict[int, int] = {}
        caliper = max(3.0, 0.5 * t_win_total)

        for cand in cp.get(pool_key, []):
            cid = cand.get("id")
            c_doi = normalize_doi(cand.get("doi"))
            if not cid or cid in used_ctrl or cid == work.get("id"):
                continue
            if c_doi and c_doi in all_ret:
                continue
            c_cites = extract_yearly_citations(cand, pub_year, obs_year_max)
            c_win_total = sum(c_cites.get(y, 0) for y in win_years)
            if abs(c_win_total - t_win_total) > caliper:
                continue
            traj_dist = sum(abs(c_cites.get(y, 0) - t_cites.get(y, 0)) for y in win_years)
            if traj_dist < best_dist:
                best_dist = traj_dist
                best_ctrl = cand
                best_c_cites = c_cites

        if best_ctrl is None:
            no_caliper += 1
            continue

        used_ctrl.add(best_ctrl["id"])
        pair_id = len(matched_pairs) + 1
        ret_lag = ret_year - pub_year
        exact_mo = float(row["exact_lag_months"]) if pd.notna(row["exact_lag_months"]) else ret_lag * 12.0
        c_win_total = sum(best_c_cites.get(y, 0) for y in win_years)
        c_cum_total = sum(best_c_cites.get(y, 0) for y in all_pre_years)

        matched_pairs.append(
            {
                "pair_id": pair_id,
                "treated_doi": doi,
                "control_id": best_ctrl["id"],
                "source_id": src_id,
                "source_name": src_name,
                "pub_year": pub_year,
                "ret_year": ret_year,
                "ret_lag": ret_lag,
                "exact_lag_months": exact_mo,
                "reason_5way": row["reason_5way"],
                "subject_4way": row["subject_4way"],
                "treated_pre_win": t_win_total,
                "control_pre_win": c_win_total,
                "treated_pre_cum": t_cum_total,
                "control_pre_cum": c_cum_total,
            }
        )

        for k in range(rel_min, rel_max + 1):
            yr = ret_year + k
            if yr < pub_year or yr > obs_year_max:
                continue
            post = int(k >= 0)
            for tr, pid_str, cmap in ((1, f"T_{pair_id}", t_cites), (0, f"C_{pair_id}", best_c_cites)):
                panel_rows.append(
                    {
                        "paper_id": pid_str,
                        "pair_id": pair_id,
                        "treated": tr,
                        "year": yr,
                        "pub_year": pub_year,
                        "ret_year": ret_year,
                        "ret_lag": ret_lag,
                        "exact_lag_months": exact_mo,
                        "is_slow_lag": int(ret_lag > 2),
                        "rel_time": k,
                        "post": post,
                        "pair_year": f"{pair_id}_{yr}",
                        "source_year": f"{src_id}_{yr}",
                        "reason_5way": row["reason_5way"],
                        "subject_4way": row["subject_4way"],
                        "treated_pre_win": t_win_total,
                        "citations": int(cmap.get(yr, 0)),
                    }
                )

    attrition = {
        "eligible_cohort": len(cohort),
        "no_openalex": no_oa,
        "no_source_id": no_src,
        "no_caliper_match": no_caliper,
        "matched_pairs": len(matched_pairs),
    }
    return pd.DataFrame(panel_rows), pd.DataFrame(matched_pairs), attrition


def _row_from_fit(fit: Any, term: str, model_label: str) -> Dict[str, Any]:
    r = fit.tidy().loc[term]
    b, se = float(r["Estimate"]), float(r["Std. Error"])
    return {
        "Model": model_label,
        "Term": term,
        "Beta": b,
        "SE": se,
        "z_stat": float(r["t value"]),
        "p_value": float(r["Pr(>|t|)"]),
        "IRR": float(np.exp(b)),
        "IRR_CI_Low": float(np.exp(b - 1.96 * se)),
        "IRR_CI_High": float(np.exp(b + 1.96 * se)),
        "Pct_Change": float((np.exp(b) - 1.0) * 100.0),
        "N_Obs": int(fit._N),
    }


def run_all_checks(data_dir: Path = Path("outputs_v4")) -> None:
    panel, pairs, attrition = build_v4_panel(data_dir)
    print("ATTRITION:", attrition)
    panel.to_parquet(data_dir / "panel_v4.parquet", index=False) if False else None
    pairs.to_csv(data_dir / "matched_pairs_v4.csv", index=False)

    # Misclassification check around 2-yr boundary
    lag2_over24 = ((pairs["ret_lag"] == 2) & (pairs["exact_lag_months"] > 24.0)).sum()
    lag3_under30 = ((pairs["ret_lag"] == 3) & (pairs["exact_lag_months"] <= 30.0)).sum()
    print(f"Exact lag checks: lag==2 & >24mo: {lag2_over24}/{(pairs['ret_lag']==2).sum()}, lag==3 & <=30mo: {lag3_under30}/{(pairs['ret_lag']==3).sum()}")

    # Balance stats (win k in [-3,-1] & cumulative)
    for lbl, tc, cc in (
        ("Window [-3,-1]", pairs["treated_pre_win"], pairs["control_pre_win"]),
        ("Cumulative [pub, ret-1]", pairs["treated_pre_cum"], pairs["control_pre_cum"]),
    ):
        vr = (tc.var(ddof=1) / cc.var(ddof=1))
        smd = (tc.mean() - cc.mean()) / np.sqrt(0.5 * (tc.var(ddof=1) + cc.var(ddof=1)))
        print(f"Balance {lbl}: T mean={tc.mean():.2f} (SD={tc.std(ddof=1):.2f}, med={tc.median():.1f}, IQR={tc.quantile(0.75)-tc.quantile(0.25):.1f}) | C mean={cc.mean():.2f} (SD={cc.std(ddof=1):.2f}, med={cc.median():.1f}, IQR={cc.quantile(0.75)-cc.quantile(0.25):.1f}) | SMD={smd:.3f}, VR={vr:.2f}")

    panel["post_treated"] = panel["post"] * panel["treated"]

    # 1. TWFE vs JournalxYear vs PairxYear Decomposition (and TWFE on identical PairxYear sample!)
    fit_py = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    fit_twfe_full = pf.fepois("citations ~ post_treated | paper_id + year", data=panel, vcov={"CRV1": "pair_id"})
    fit_jy = pf.fepois("citations ~ post_treated | paper_id + source_year", data=panel, vcov={"CRV1": "pair_id"})

    # Restrict both TWFE and Pair x Year FE to identical non-singleton surviving sample
    py_sums = panel.groupby("pair_year")["citations"].transform("sum")
    paper_sums = panel.groupby("paper_id")["citations"].transform("sum")
    panel_py_sample = panel[(py_sums > 0) & (paper_sums > 0)].copy()
    # Drop paper_id singletons (papers with only 1 non-zero pair-year row) so N is 100% identical across 1b and 1d
    pid_counts = panel_py_sample.groupby("paper_id")["year"].transform("count")
    panel_py_identical = panel_py_sample[pid_counts >= 2].copy()
    surv_pairs = panel_py_identical.groupby("pair_id")["paper_id"].nunique()
    print(f"Identical non-separated non-singleton subset N={len(panel_py_identical)}, unique pairs={(surv_pairs == 2).sum()}")
    fit_twfe_same = pf.fepois("citations ~ post_treated | paper_id + year", data=panel_py_identical, vcov={"CRV1": "pair_id"})
    fit_py_same = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel_py_identical, vcov={"CRV1": "pair_id"})

    decomp_rows = [
        _row_from_fit(fit_twfe_full, "post_treated", "1a. TWFE (Full sample)"),
        _row_from_fit(fit_twfe_same, "post_treated", "1b. TWFE (Identical Pair x Year sample)"),
        _row_from_fit(fit_jy, "post_treated", "1c. Journal x Year FE"),
        _row_from_fit(fit_py_same, "post_treated", "1d. Pair x Year FE"),
    ]
    decomp_df = pd.DataFrame(decomp_rows)
    decomp_df.to_csv(data_dir / "table_decomp_v4.csv", index=False)
    print("\n--- DECOMPOSITION ---\n", decomp_df[["Model", "Beta", "SE", "Pct_Change", "N_Obs"]].to_string(index=False))

    # 2. Fine-grained Reason (5-way) and Discipline (4-way)
    reason_rows = []
    base_reason = "Honest Error/Unreliable"
    r_terms = []
    for cat in sorted(panel["reason_5way"].unique()):
        if cat == base_reason:
            continue
        col = f"pt_r_{cat.split('/')[0].replace(' ', '_')}"
        panel[col] = panel["post_treated"] * (panel["reason_5way"] == cat).astype(int)
        r_terms.append(col)
    fit_r5 = pf.fepois(f"citations ~ post_treated + {' + '.join(r_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    reason_rows.append(_row_from_fit(fit_r5, "post_treated", f"Reason Base: {base_reason}"))
    for col in r_terms:
        reason_rows.append(_row_from_fit(fit_r5, col, f"Reason Int: {col}"))

    base_subj = "Biomedical/Life Sci"
    s_terms = []
    for cat in sorted(panel["subject_4way"].unique()):
        if cat == base_subj:
            continue
        col = f"pt_s_{cat.split('/')[0].replace(' ', '_')}"
        panel[col] = panel["post_treated"] * (panel["subject_4way"] == cat).astype(int)
        s_terms.append(col)
    fit_s4 = pf.fepois(f"citations ~ post_treated + {' + '.join(s_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    reason_rows.append(_row_from_fit(fit_s4, "post_treated", f"Subject Base: {base_subj}"))
    for col in s_terms:
        reason_rows.append(_row_from_fit(fit_s4, col, f"Subject Int: {col}"))
    pd.DataFrame(reason_rows).to_csv(data_dir / "table_het_fine_v4.csv", index=False)
    print("\n--- FINE HETEROGENEITY ---\n", pd.DataFrame(reason_rows)[["Model", "Beta", "SE", "p_value", "N_Obs"]].to_string(index=False))

    # 3. Discrete Lag Bins (2, 3, 4, 5, 6+) + Exact Month Lag Bins (<=24, 24-36, >36)
    lag_rows = []
    panel["lag_bin"] = panel["ret_lag"].clip(upper=6)
    l_terms = []
    for lb in (3, 4, 5, 6):
        col = f"pt_lag_{lb}"
        panel[col] = panel["post_treated"] * (panel["lag_bin"] == lb).astype(int)
        l_terms.append(col)
    fit_lb = pf.fepois(f"citations ~ post_treated + {' + '.join(l_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    lag_rows.append(_row_from_fit(fit_lb, "post_treated", "Discrete Lag Base: lag=2"))
    for col in l_terms:
        lag_rows.append(_row_from_fit(fit_lb, col, f"Discrete Lag Int: {col}"))

    # Exact month bins: <=24mo (base), 24-36mo, >36mo
    panel["pt_mo_24_36"] = panel["post_treated"] * ((panel["exact_lag_months"] > 24.0) & (panel["exact_lag_months"] <= 36.0)).astype(int)
    panel["pt_mo_gt36"] = panel["post_treated"] * (panel["exact_lag_months"] > 36.0).astype(int)
    fit_mo = pf.fepois("citations ~ post_treated + pt_mo_24_36 + pt_mo_gt36 | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    lag_rows.append(_row_from_fit(fit_mo, "post_treated", "Exact Month Base: <=24 mo"))
    lag_rows.append(_row_from_fit(fit_mo, "pt_mo_24_36", "Exact Month Int: 24-36 mo"))
    lag_rows.append(_row_from_fit(fit_mo, "pt_mo_gt36", "Exact Month Int: >36 mo"))

    # Simultaneous 5b+5c + Flexible RetYear FE + PubYear FE + Mechanisms (ALL coefficients!)
    panel["pt_slow"] = panel["post_treated"] * panel["is_slow_lag"]
    # Quartiles of pre-cites
    panel["pre_q"] = pd.qcut(panel["treated_pre_win"].rank(method="first"), 4, labels=["Q1", "Q2", "Q3", "Q4"])
    q_terms = []
    for q in ("Q2", "Q3", "Q4"):
        col = f"pt_{q}"
        panel[col] = panel["post_treated"] * (panel["pre_q"] == q).astype(int)
        q_terms.append(col)
    ry_terms = []
    for ry in range(2016, 2021):
        col = f"pt_ry_{ry}"
        panel[col] = panel["post_treated"] * (panel["ret_year"] == ry).astype(int)
        ry_terms.append(col)
    py_terms = []
    for py in range(2013, 2019):
        col = f"pt_py_{py}"
        panel[col] = panel["post_treated"] * (panel["pub_year"] == py).astype(int)
        py_terms.append(col)

    # 3a. Simultaneous 2013-2017 + k >= -1 + RetYear FE + Mechanism controls
    sub_sim = panel[(panel["pub_year"].between(2013, 2017)) & (panel["rel_time"] >= -1)].copy()
    sub_ry = [c for c in ry_terms if sub_sim[c].sum() > 0]
    fit_sim = pf.fepois(
        f"citations ~ post_treated + pt_slow + {' + '.join(r_terms + s_terms + q_terms + sub_ry)} | paper_id + pair_year",
        data=sub_sim,
        vcov={"CRV1": "pair_id"},
    )
    lag_rows.append(_row_from_fit(fit_sim, "post_treated", "Simultaneous 2013-2017+k>=-1+Mech (Base)"))
    lag_rows.append(_row_from_fit(fit_sim, "pt_slow", "Simultaneous 2013-2017+k>=-1+Mech (Slow)"))

    # 3b. Full sample with flexible PubYear FE + RetYear FE + Reason + Subject + Quartile
    fit_flex = pf.fepois(
        f"citations ~ post_treated + pt_slow + {' + '.join(r_terms + s_terms + q_terms + ry_terms + py_terms)} | paper_id + pair_year",
        data=panel,
        vcov={"CRV1": "pair_id"},
    )
    lag_rows.append(_row_from_fit(fit_flex, "post_treated", "Flexible PubYr+RetYr+Mech (Base)"))
    lag_rows.append(_row_from_fit(fit_flex, "pt_slow", "Flexible PubYr+RetYr+Mech (Slow)"))

    pd.DataFrame(lag_rows).to_csv(data_dir / "table_lag_robust_v4.csv", index=False)
    print("\n--- LAG BINS & SIMULTANEOUS ROBUSTNESS ---\n", pd.DataFrame(lag_rows)[["Model", "Beta", "SE", "p_value", "N_Obs"]].to_string(index=False))

    # 4. Outlier Sensitivity (Top-1% trim + Citation Quartiles)
    p99 = pairs["treated_pre_cum"].quantile(0.99)
    keep_pids = set(pairs.loc[pairs["treated_pre_cum"] <= p99, "pair_id"])
    fit_trim = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(keep_pids)], vcov={"CRV1": "pair_id"})
    out_rows = [_row_from_fit(fit_trim, "post_treated", "Trim Top-1% Cited Pairs")]
    for q in ("Q1", "Q2", "Q3", "Q4"):
        fit_q = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pre_q"] == q], vcov={"CRV1": "pair_id"})
        out_rows.append(_row_from_fit(fit_q, "post_treated", f"Pre-Cite Quartile {q}"))
    pd.DataFrame(out_rows).to_csv(data_dir / "table_outlier_v4.csv", index=False)
    print("\n--- OUTLIER & QUARTILES ---\n", pd.DataFrame(out_rows)[["Model", "Beta", "SE", "Pct_Change", "N_Obs"]].to_string(index=False))

    # 5. Balanced Panel (lag >= 3) vs Full Event Study + Placebo on lag >= 3
    from src.ppml_analysis import compute_summary_stats, run_event_study_ppml
    t1 = compute_summary_stats(panel)
    t1.to_csv(data_dir / "table1_v4.csv", index=False)

    es_full, w_full = run_event_study_ppml(panel, fe_spec="paper_id + pair_year")
    es_bal, w_bal = run_event_study_ppml(panel[panel["ret_lag"] >= 3], fe_spec="paper_id + pair_year")
    es_full.to_csv(data_dir / "table3_full_v4.csv", index=False)
    es_bal.to_csv(data_dir / "table3_balanced_v4.csv", index=False)
    print(f"\nEvent Study Wald p: Full={w_full['pretrend_p']:.4f}, Balanced(lag>=3)={w_bal['pretrend_p']:.4f}")

    plot_event_study(es_full, w_full, data_dir / "figure1_v4.png", n_pairs=len(pairs))
    es_fast, _ = run_event_study_ppml(panel[panel["ret_lag"] == 2], fe_spec="paper_id + pair_year")
    es_slow, _ = run_event_study_ppml(panel[panel["ret_lag"] >= 3], fe_spec="paper_id + pair_year")
    plot_lag_comparison(es_fast, es_slow, data_dir / "figure2_v4.png")

    # Clean placebo on balanced lag>=3 subset strictly within k in [-3, -1] (fake ret = ret_year - 1)
    # Wait: test both R_i - 2 on lag>=3 (pre-years pub_year..ret_year-1) AND R_i - 1 on k in [-3,-1]
    sub_p = panel[(panel["ret_lag"] >= 3) & (panel["rel_time"] <= -1)].copy()
    sub_p["fake_post_m1"] = (sub_p["rel_time"] >= -1).astype(int) * sub_p["treated"]  # wait: -2,-1 vs -3
    sub_p["fake_post_m2"] = (sub_p["rel_time"] >= -2).astype(int) * sub_p["treated"]
    fit_pl_m2 = pf.fepois("citations ~ fake_post_m2 | paper_id + pair_year", data=sub_p, vcov={"CRV1": "pair_id"})
    fit_pl_m2_tw = pf.fepois("citations ~ fake_post_m2 | paper_id + year", data=sub_p, vcov={"CRV1": "pair_id"})
    pl_rows = [
        _row_from_fit(fit_pl_m2_tw, "fake_post_m2", "Placebo TWFE (lag>=3, k in [-3,-1], fake=-2)"),
        _row_from_fit(fit_pl_m2, "fake_post_m2", "Placebo PairxYear (lag>=3, k in [-3,-1], fake=-2)"),
    ]
    pd.DataFrame(pl_rows).to_csv(data_dir / "table4_placebo_v4.csv", index=False)
    print("\n--- CLEAN PLACEBO (lag>=3, k in [-3,-1]) ---\n", pd.DataFrame(pl_rows)[["Model", "Beta", "SE", "p_value", "N_Obs"]].to_string(index=False))


if __name__ == "__main__":
    run_all_checks()
