"""
Round 5 Primary 2,995-Pair Analyses (Outcome-Blind Benchmark) + Delta-Method Bound + Fig. 3:
  - Shifts Table 2, Table 3A, Table 3B, Table 4 (Event Study + Fig. 1),
    Table 5 (+ within-cell SD & identifying N_pairs + Fig. 2),
    and Table 6 (+ Fig. 3) onto the uncontaminated 2,995 random-pool sample!
  - Computes formal z-test & pooled interaction test comparing 2,995 random-pool vs. 179 recovered.
  - Computes exact covariance-propagated delta-method SE for the linear pre-trend bound.
  - Saves combined 3,174-pair sensitivity tables for supplementary_JOI.docx.
"""

from __future__ import annotations

import json
import math
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import pyfixest as pf

from src.comprehensive_analysis import build_v4_panel
from src.plotting import plot_event_study, plot_lag_comparison
from src.ppml_analysis import compute_summary_stats, run_event_study_ppml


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


def plot_placebo_diagnosis(m3_df: pd.DataFrame, out_path: Path) -> None:
    plt.rcParams.update({"font.family": "sans-serif", "font.size": 9.5, "axes.spines.top": False, "axes.spines.right": False})
    fig, ax = plt.subplots(figsize=(7.2, 3.8), dpi=300)
    y_pos = np.arange(len(m3_df))[::-1]
    betas = m3_df["Beta"].to_numpy()
    ses = m3_df["SE"].to_numpy()
    labels = [s.replace(" x ", " × ").replace("PubxRet", "Pub×Ret") for s in m3_df["Specification"]]
    colors = ["#b91c1c" if b > 0 else "#1d4ed8" for b in betas]

    ax.axvline(0.0, color="#374151", linestyle="--", linewidth=1.0)
    for yp, b, se, col in zip(y_pos, betas, ses, colors):
        ax.errorbar(b, yp, xerr=1.96 * se, fmt="o", color=col, ecolor=col, capsize=4, markersize=6, elinewidth=1.6)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels)
    ax.set_xlabel("Placebo PPML Estimate (95% CI), Balanced lag ≥ 3, k ∈ [−3, −1]")
    ax.set_title("Placebo Falsification Estimates Across Fixed-Effects Specifications (2,995 Random Pool)", fontsize=10.5, fontweight="bold")
    fig.tight_layout()
    fig.savefig(out_path, dpi=300, bbox_inches="tight")
    plt.close(fig)


def main() -> None:
    out_dir = Path("outputs_v4")
    panel_all, pairs_all, _ = build_v4_panel(out_dir)
    panel_all["post_treated"] = panel_all["post"] * panel_all["treated"]
    panel_all["pt_slow"] = panel_all["post_treated"] * panel_all["is_slow_lag"]

    v3_dois = set(pd.read_csv("outputs_v3/matched_pairs_metadata.csv")["treated_doi"])
    tw = json.loads((out_dir / "cache_treated_works.json").read_text(encoding="utf-8"))
    article_dois = {d for d, w in tw.items() if w.get("type") == "article"}

    pairs_all["is_random"] = pairs_all["treated_doi"].isin(v3_dois)
    pairs_all["is_article"] = pairs_all["treated_doi"].isin(article_dois)
    rand_pids = set(pairs_all.loc[pairs_all["is_random"], "pair_id"])
    rec_pids = set(pairs_all.loc[~pairs_all["is_random"], "pair_id"])

    # Primary 2,995 random-pool dataset
    panel = panel_all[panel_all["pair_id"].isin(rand_pids)].copy()
    pairs = pairs_all[pairs_all["is_random"]].copy()
    print(f"PRIMARY RANDOM-POOL: {len(pairs)} pairs, {len(panel)} paper-years")

    # 1. Table 2 (Primary 2,995 summary stats + balance)
    t2_primary = compute_summary_stats(panel)
    t2_primary.to_csv(out_dir / "table2_primary_2995.csv", index=False)
    for lbl, tc, cc in (
        ("Window [-3,-1]", pairs["treated_pre_win"], pairs["control_pre_win"]),
        ("Cumulative [pub, ret-1]", pairs["treated_pre_cum"], pairs["control_pre_cum"]),
    ):
        vr = tc.var(ddof=1) / cc.var(ddof=1)
        smd = (tc.mean() - cc.mean()) / np.sqrt(0.5 * (tc.var(ddof=1) + cc.var(ddof=1)))
        print(f"Primary Balance {lbl}: T={tc.mean():.2f} (SD={tc.std(ddof=1):.2f}, med={tc.median():.1f}) | C={cc.mean():.2f} (SD={cc.std(ddof=1):.2f}, med={cc.median():.1f}) | SMD={smd:.3f}, VR={vr:.2f}")

    # 2. Table 3A (Decomposition on Primary 2,995 sample)
    fit_py = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    fit_twfe_full = pf.fepois("citations ~ post_treated | paper_id + year", data=panel, vcov={"CRV1": "pair_id"})
    fit_jy = pf.fepois("citations ~ post_treated | paper_id + source_year", data=panel, vcov={"CRV1": "pair_id"})
    py_sums = panel.groupby("pair_year")["citations"].transform("sum")
    paper_sums = panel.groupby("paper_id")["citations"].transform("sum")
    panel_py_sample = panel[(py_sums > 0) & (paper_sums > 0)].copy()
    fit_twfe_same = pf.fepois("citations ~ post_treated | paper_id + year", data=panel_py_sample, vcov={"CRV1": "pair_id"}, fixef_rm="none")
    surv_pairs = panel_py_sample.groupby("pair_id")["paper_id"].nunique()
    print(f"Primary Decomposition Surviving: TWFE_full={fit_twfe_full._N}, JY={fit_jy._N}, PY={fit_py._N} ({(surv_pairs==2).sum()} pairs)")

    decomp_2995 = pd.DataFrame([
        _row(fit_twfe_full, "post_treated", "1a. TWFE (Full primary sample)"),
        _row(fit_twfe_same, "post_treated", "1b. TWFE (Identical Pair x Year sample)"),
        _row(fit_jy, "post_treated", "1c. Journal x Year FE"),
        _row(fit_py, "post_treated", "1d. Pair x Year FE (primary)"),
    ])
    decomp_2995.to_csv(out_dir / "table3a_decomp_2995.csv", index=False)

    # 3. Table 3B (Core Robustness on Primary 2,995 + Formal Recovered vs. Random Test)
    panel["pre_q"] = pd.qcut(panel["treated_pre_win"].rank(method="first"), 4, labels=["Q1", "Q2", "Q3", "Q4"])
    art_rand_pids = set(pairs.loc[pairs["is_article"], "pair_id"])
    p99_rand = pairs["treated_pre_cum"].quantile(0.99)
    trim_rand_pids = set(pairs.loc[pairs["treated_pre_cum"] <= p99_rand, "pair_id"])

    fit_rec = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel_all[panel_all["pair_id"].isin(rec_pids)], vcov={"CRV1": "pair_id"})
    fit_comb = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel_all, vcov={"CRV1": "pair_id"})
    # Pooled interaction test on combined sample
    panel_all["pt_recovered"] = panel_all["post_treated"] * (~panel_all["pair_id"].isin(rand_pids)).astype(int)
    fit_pool_int = pf.fepois("citations ~ post_treated + pt_recovered | paper_id + pair_year", data=panel_all, vcov={"CRV1": "pair_id"})
    r_int = fit_pool_int.tidy().loc["pt_recovered"]
    print(f"FORMAL RANDOM vs RECOVERED TEST (pooled interaction): Beta={r_int['Estimate']:.4f}, SE={r_int['Std. Error']:.4f}, z={r_int['t value']:.3f}, p={r_int['Pr(>|t|)']:.4f}")

    fit_art_rand = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(art_rand_pids)], vcov={"CRV1": "pair_id"})
    fit_nk0_rand = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["rel_time"] != 0], vcov={"CRV1": "pair_id"})
    fit_trim_rand = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(trim_rand_pids)], vcov={"CRV1": "pair_id"})

    rob_2995 = [
        _row(fit_py, "post_treated", f"Primary random-pool (2,576 of 2,995 pairs)"),
        _row(fit_rec, "post_treated", "Recovered-only (164 of 179 pairs, lifetime-bracket)"),
        _row(fit_comb, "post_treated", "Combined sample (2,740 of 3,174 pairs)"),
        _row(fit_art_rand, "post_treated", f"Article–article only, random pool ({len(art_rand_pids):,} matched)"),
        _row(fit_nk0_rand, "post_treated", "Drop k = 0, random pool"),
        _row(fit_trim_rand, "post_treated", "Top-1% citation trim, random pool"),
    ]
    for q in ("Q1", "Q2", "Q3", "Q4"):
        fit_q = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pre_q"] == q], vcov={"CRV1": "pair_id"}, fixef_rm="none")
        rob_2995.append(_row(fit_q, "post_treated", f"Pre-citation quartile {q} (random pool)"))
    rob_2995_df = pd.DataFrame(rob_2995)
    rob_2995_df.to_csv(out_dir / "table3b_robustness_2995.csv", index=False)
    print("\n=== TABLE 3B (PRIMARY 2,995) ===\n", rob_2995_df[["Model", "Beta", "SE", "Pct_Change", "N_Obs"]].to_string(index=False))

    # 4. Table 4 & Fig. 1 (Event Study on Primary 2,995 + Exact Covariance-Propagated Pre-Trend Bound!)
    es_full, w_full = run_event_study_ppml(panel, fe_spec="paper_id + pair_year")
    es_bal, w_bal = run_event_study_ppml(panel[panel["ret_lag"] >= 3], fe_spec="paper_id + pair_year")
    es_full.to_csv(out_dir / "table4_es_full_2995.csv", index=False)
    es_bal.to_csv(out_dir / "table4_es_bal_2995.csv", index=False)
    plot_event_study(es_full, w_full, out_dir / "figure1_2995.png", n_pairs=len(pairs))
    print(f"\nEvent Study Wald p (Primary 2,995): Full={w_full['pretrend_p']:.4f}, Balanced(lag>=3)={w_bal['pretrend_p']:.4f}")

    # Exact delta-method SE on balanced lag>=3 sample using fit._vcov
    sub_b = panel[panel["ret_lag"] >= 3].copy()
    est_k = [k for k in sorted(sub_b["rel_time"].unique()) if k != -1]
    icols = []
    for k in est_k:
        c = f"D_k_{'m'+str(abs(k)) if k<0 else 'p'+str(k)}"
        sub_b[c] = ((sub_b["rel_time"] == k) & (sub_b["treated"] == 1)).astype(int)
        icols.append(c)
    fit_b = pf.fepois(f"citations ~ {' + '.join(icols)} | paper_id + pair_year", data=sub_b, vcov={"CRV1": "pair_id"})
    tidy_b = fit_b.tidy()
    vcov_b = np.asarray(fit_b._vcov, dtype=float)
    names_b = list(tidy_b.index)
    i_m3, i_p5 = names_b.index("D_k_m3"), names_b.index("D_k_p5")
    b_m3 = float(tidy_b.loc["D_k_m3", "Estimate"])
    b_p5 = float(tidy_b.loc["D_k_p5", "Estimate"])
    net_p5 = b_p5 + 3.0 * b_m3  # = b_p5 - 6 * (-b_m3 / 2)
    var_net = vcov_b[i_p5, i_p5] + 9.0 * vcov_b[i_m3, i_m3] + 6.0 * vcov_b[i_p5, i_m3]
    se_net = math.sqrt(max(0.0, var_net))
    print(f"EXACT DELTA-METHOD PRE-TREND BOUND (2,995 Balanced lag>=3): b_m3={b_m3:.4f}, b_p5={b_p5:.4f}, slope={-b_m3/2:.4f}/yr, net_p5={net_p5:.4f}, exact_SE={se_net:.4f}, z={net_p5/se_net:.2f}, IRR={math.exp(net_p5):.3f}, pct={(math.exp(net_p5)-1)*100:.1f}%")

    # 5. Table 5 & Fig. 2 (Lag Diagnostics on Primary 2,995)
    es_fast, _ = run_event_study_ppml(panel[panel["ret_lag"] == 2], fe_spec="paper_id + pair_year")
    es_slow, _ = run_event_study_ppml(panel[panel["ret_lag"] >= 3], fe_spec="paper_id + pair_year")
    plot_lag_comparison(es_fast, es_slow, out_dir / "figure2_2995.png")

    py_terms = []
    for py in range(2013, 2019):
        col = f"pt_py_{py}"
        panel[col] = panel["post_treated"] * (panel["pub_year"] == py).astype(int)
        py_terms.append(col)
    ry_terms = []
    for ry in range(2016, 2021):
        col = f"pt_ry_{ry}"
        panel[col] = panel["post_treated"] * (panel["ret_year"] == ry).astype(int)
        ry_terms.append(col)
    q_terms = []
    for q in ("Q2", "Q3", "Q4"):
        col = f"pt_{q}"
        panel[col] = panel["post_treated"] * (panel["pre_q"] == q).astype(int)
        q_terms.append(col)
    r_terms = []
    for c in sorted(panel["reason_5way"].unique()):
        if c != "Honest Error/Unreliable":
            col = "pt_r_" + c.split("/")[0].replace(" ", "_")
            panel[col] = panel["post_treated"] * (panel["reason_5way"] == c).astype(int)
            r_terms.append(col)
    s_terms = []
    for c in sorted(panel["subject_4way"].unique()):
        if c != "Biomedical/Life Sci":
            col = "pt_s_" + c.split("/")[0].replace(" ", "_")
            panel[col] = panel["post_treated"] * (panel["subject_4way"] == c).astype(int)
            s_terms.append(col)

    panel["pt_exact_lag_yrs"] = panel["post_treated"] * (panel["exact_lag_months"] / 12.0)
    panel["pt_exact_slow24"] = panel["post_treated"] * (panel["exact_lag_months"] > 24.0).astype(int)
    panel["pub_ret_cell"] = panel["pub_year"].astype(str) + "_" + panel["ret_year"].astype(str)
    cell_terms = []
    for cv in sorted(panel["pub_ret_cell"].unique())[1:]:
        col = f"pt_c_{cv}"
        panel[col] = panel["post_treated"] * (panel["pub_ret_cell"] == cv).astype(int)
        cell_terms.append(col)

    # Compute within-cell exact lag SD and identifying pairs for 6a and 6b
    cell_sd = pairs.groupby(["pub_year", "ret_year"])["exact_lag_months"].transform(lambda s: s - s.mean()).std()
    n_lag2_pairs = int((pairs["ret_lag"] == 2).sum())
    print(f"Within-cell exact lag SD = {cell_sd:.2f} months; Model 6a pairs = {len(pairs)}, Model 6b (lag=2 only) pairs = {n_lag2_pairs}")

    active_post = panel[panel["post_treated"] == 1]
    t5_specs = [
        ("1. Baseline (Post x Retracted + Slow)", "pt_slow", ["pt_slow"]),
        ("2. + PubYear FE", "pt_slow", ["pt_slow"] + py_terms),
        ("2a. + Pre-Citation Quartiles alone", "pt_slow", ["pt_slow"] + q_terms),
        ("2b. + PubYear FE + Quartiles (no RetYear)", "pt_slow", ["pt_slow"] + py_terms + q_terms),
        ("3. + RetYear FE", "pt_slow", ["pt_slow"] + ry_terms),
        ("4. + PubYear FE + RetYear FE", "pt_slow", ["pt_slow"] + py_terms + ry_terms),
        ("5. Saturated (+ Quartiles + Reason + Subject)", "pt_slow", ["pt_slow"] + py_terms + ry_terms + q_terms + r_terms + s_terms),
        ("6a. Within-(PubYear x RetYear): Exact lag (yrs)", "pt_exact_lag_yrs", ["pt_exact_lag_yrs"] + cell_terms),
        ("6b. Within-(PubYear x RetYear): Exact lag > 24 mo", "pt_exact_slow24", ["pt_exact_slow24"] + cell_terms),
    ]
    t5_rows = []
    for lbl, tgt, extra in t5_specs:
        fit = pf.fepois(f"citations ~ {' + '.join(['post_treated'] + extra)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
        r_t = fit.tidy().loc[tgt]
        vif = np.nan
        if tgt == "pt_slow":
            X_sub = active_post[extra].to_numpy(dtype=float)
            if X_sub.shape[1] == 1:
                vif = 1.0
            else:
                y_s = X_sub[:, 0]
                X_o = np.column_stack([np.ones(len(y_s)), X_sub[:, 1:]])
                b_a, *_ = np.linalg.lstsq(X_o, y_s, rcond=None)
                r2_a = 1.0 - np.sum((y_s - X_o @ b_a) ** 2) / np.sum((y_s - y_s.mean()) ** 2)
                vif = 1.0 / max(1e-9, 1.0 - r2_a)
        t5_rows.append({
            "Specification": lbl,
            "Beta": float(r_t["Estimate"]),
            "SE": float(r_t["Std. Error"]),
            "p_value": float(r_t["Pr(>|t|)"]),
            "VIF": vif,
            "N_Obs": int(fit._N),
        })
    t5_df = pd.DataFrame(t5_rows)
    t5_df.to_csv(out_dir / "table5_lag_2995.csv", index=False)
    print("\n=== TABLE 5 (PRIMARY 2,995) ===\n", t5_df.to_string(index=False))

    # 6. Table 6 & Fig. 3 (Placebo Sign-Flip Diagnosis on Primary 2,995)
    sub_p = panel[(panel["ret_lag"] >= 3) & (panel["rel_time"] <= -1)].copy()
    sub_p["fake_post_m2"] = (sub_p["rel_time"] >= -2).astype(int) * sub_p["treated"]
    sub_p["ret_year_year"] = sub_p["ret_year"].astype(str) + "_" + sub_p["year"].astype(str)
    sub_p["pub_year_year"] = sub_p["pub_year"].astype(str) + "_" + sub_p["year"].astype(str)
    sub_p["cohort_year"] = sub_p["pub_year"].astype(str) + "_" + sub_p["ret_year"].astype(str) + "_" + sub_p["year"].astype(str)
    m3_rows = []
    for lbl, fe in (
        ("TWFE (paper + calendar year FE)", "paper_id + year"),
        ("TWFE + RetYear x Year FE", "paper_id + ret_year_year"),
        ("TWFE + PubYear x Year FE", "paper_id + pub_year_year"),
        ("TWFE + Cohort(PubxRet) x Year FE", "paper_id + cohort_year"),
        ("Pair x Year FE", "paper_id + pair_year"),
    ):
        fit = pf.fepois(f"citations ~ fake_post_m2 | {fe}", data=sub_p, vcov={"CRV1": "pair_id"})
        r = fit.tidy().loc["fake_post_m2"]
        m3_rows.append({
            "Specification": lbl,
            "Beta": float(r["Estimate"]),
            "SE": float(r["Std. Error"]),
            "p_value": float(r["Pr(>|t|)"]),
            "Pct_Change": float((np.exp(r["Estimate"]) - 1.0) * 100.0),
            "N_Obs": int(fit._N),
        })
    m3_2995 = pd.DataFrame(m3_rows)
    m3_2995.to_csv(out_dir / "table6_placebo_2995.csv", index=False)
    plot_placebo_diagnosis(m3_2995, out_dir / "figure3_placebo_2995.png")
    print("\n=== TABLE 6 (PRIMARY 2,995) ===\n", m3_2995.to_string(index=False))

    # Save combined 3,174 versions of Table 2 & Fine Het on Primary 2,995 for Supplementary
    t2_comb = compute_summary_stats(panel_all)
    t2_comb.to_csv(out_dir / "table_s4_summary_3174.csv", index=False)
    fit_r5 = pf.fepois(f"citations ~ post_treated + {' + '.join(r_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    fit_s4 = pf.fepois(f"citations ~ post_treated + {' + '.join(s_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    het_2995 = [_row(fit_r5, "post_treated", "Reason Base: Honest Error/Unreliable")] + [_row(fit_r5, c, f"Reason Int: {c}") for c in r_terms]
    het_2995 += [_row(fit_s4, "post_treated", "Subject Base: Biomedical/Life Sci")] + [_row(fit_s4, c, f"Subject Int: {c}") for c in s_terms]
    pd.DataFrame(het_2995).to_csv(out_dir / "table_s1_het_2995.csv", index=False)


if __name__ == "__main__":
    main()
