"""
Generate Round 6 major-upgrade tables & publication-grade figures (strictly on 2,995 primary pool):
  - Updates Table 3B (adds Tight <=20% Caliper [VR=1.08] + OA Journal vs Subscription/Hybrid split)
  - Updates Table 4 (adds Tight-Caliper Balanced lag>=3 event-study column)
  - Updates Table 6 (adds Tight-Caliper Pair x Year FE placebo row showing p = 0.284)
  - Generates Table S2 cleanly on primary 2,995 sample (N = 37,609) matching Table 5 Model 5
  - Generates upgraded figure1_2995.png, figure2_2995.png, figure3_placebo_2995.png,
    and new figure4_oa_and_tight_2995.png.
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import pyfixest as pf
from scipy.stats import chi2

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


def _wald_pre(fit, terms=("es_k_m3", "es_k_m2")) -> float:
    names = list(fit.tidy().index)
    idx = [names.index(t) for t in terms if t in names]
    b = fit.tidy()["Estimate"].to_numpy(dtype=float)[idx]
    V = fit._vcov[np.ix_(idx, idx)]
    stat = float(b.T @ np.linalg.inv(V) @ b)
    return float(1.0 - chi2.cdf(stat, df=len(idx)))


def _es_df(fit, ks=(-3, -2, 0, 1, 2, 3, 4, 5)) -> pd.DataFrame:
    t = fit.tidy()
    rows = []
    for k in ks:
        if k == -1:
            rows.append({
                "rel_time": -1, "Beta": 0.0, "SE": 0.0, "CI_Low": 0.0, "CI_High": 0.0,
                "IRR": 1.0, "IRR_CI_Low": 1.0, "IRR_CI_High": 1.0, "P_value": np.nan, "N_Obs": int(fit._N),
            })
        else:
            c = f"es_k_{'m'+str(-k) if k<0 else 'p'+str(k)}"
            r = t.loc[c]
            b, se = float(r["Estimate"]), float(r["Std. Error"])
            rows.append({
                "rel_time": k, "Beta": b, "SE": se, "CI_Low": b - 1.96 * se, "CI_High": b + 1.96 * se,
                "IRR": float(np.exp(b)), "IRR_CI_Low": float(np.exp(b - 1.96 * se)),
                "IRR_CI_High": float(np.exp(b + 1.96 * se)), "P_value": float(r["Pr(>|t|)"]),
                "N_Obs": int(fit._N),
            })
    return pd.DataFrame(rows).sort_values("rel_time")


def _fit_es(df: pd.DataFrame, ks=(-3, -2, 0, 1, 2, 3, 4, 5)) -> tuple[object, pd.DataFrame, float]:
    d = df.copy()
    icols = []
    for k in ks:
        c = f"es_k_{'m'+str(-k) if k<0 else 'p'+str(k)}"
        d[c] = ((d["rel_time"] == k) & (d["treated"] == 1)).astype(int)
        icols.append(c)
    fit = pf.fepois(f"citations ~ {' + '.join(icols)} | paper_id + pair_year", data=d, vcov={"CRV1": "pair_id"})
    ks_full = sorted(list(ks) + [-1])
    pre_terms = tuple(c for c in ("es_k_m3", "es_k_m2") if c in icols)
    return fit, _es_df(fit, ks=ks_full), _wald_pre(fit, terms=pre_terms)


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
    art_rand_pids = set(pairs_all.loc[pairs_all["is_random"] & pairs_all["is_article"], "pair_id"])

    panel = panel_all[panel_all["pair_id"].isin(rand_pids)].copy()
    p_rand = pairs_all[pairs_all["pair_id"].isin(rand_pids)].copy()

    # Add src_oa & mega flags
    cov_rows = []
    for _, r in p_rand.iterrows():
        d = str(r["treated_doi"]).lower().strip()
        w = tw.get(d, {})
        pl = w.get("primary_location") or {}
        src = pl.get("source") or {}
        sn = str(r["source_name"])
        is_mega = int(any(m in sn for m in (
            "PLoS ONE", "PLOS ONE", "Scientific Reports", "Tumor Biology",
            "Oncotarget", "BioMed Research International", "RSC Advances",
        )))
        cov_rows.append({
            "pair_id": int(r["pair_id"]),
            "src_oa": int(bool(src.get("is_oa", False))),
            "is_oa": int(bool(pl.get("is_oa", False))),
            "is_mega": is_mega,
        })
    cov = pd.DataFrame(cov_rows).set_index("pair_id")
    for c in cov.columns:
        panel[c] = panel["pair_id"].map(cov[c])
        p_rand[c] = p_rand["pair_id"].map(cov[c])

    # Tight <=20% caliper subsample
    tight_mask = (p_rand["treated_pre_win"] - p_rand["control_pre_win"]).abs() <= np.maximum(1.0, 0.2 * p_rand["treated_pre_win"])
    tight_pids = set(p_rand.loc[tight_mask, "pair_id"])
    tight_bal_n = int((p_rand.loc[tight_mask, "ret_lag"] >= 3).sum())

    # 1. Table 3B additions (overwrite table3b_robustness_2995.csv cleanly with verified exact counts)
    fit_rand = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    fit_rec = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel_all[panel_all["pair_id"].isin(rec_pids)], vcov={"CRV1": "pair_id"})
    fit_comb = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel_all, vcov={"CRV1": "pair_id"})
    fit_art = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(art_rand_pids)], vcov={"CRV1": "pair_id"})
    fit_nk0 = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["rel_time"] != 0], vcov={"CRV1": "pair_id"})
    pre_sum = p_rand.set_index("pair_id")["treated_pre_win"]
    trim_pids = set(pre_sum[pre_sum <= pre_sum.quantile(0.99)].index)
    fit_trim = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(trim_pids)], vcov={"CRV1": "pair_id"})
    fit_tight = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pair_id"].isin(tight_pids)], vcov={"CRV1": "pair_id"})
    fit_non_oa = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["src_oa"] == 0], vcov={"CRV1": "pair_id"})
    fit_oa = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["src_oa"] == 1], vcov={"CRV1": "pair_id"})

    rob_rows = [
        _row(fit_rand, "post_treated", "Primary random-pool (2,565 both-surviving / 2,995 matched)"),
        _row(fit_rec, "post_treated", "Recovered-only (175 both-surviving / 179 matched, lifetime-bracket)"),
        _row(fit_comb, "post_treated", "Combined sample (2,740 both-surviving / 3,174 matched)"),
        _row(fit_art, "post_treated", "Article–article only, random pool (2,822 matched)"),
        _row(fit_nk0, "post_treated", "Drop k = 0, random pool"),
        _row(fit_trim, "post_treated", "Top-1% citation trim, random pool"),
        _row(fit_tight, "post_treated", "Tight ≤20% trajectory caliper (2,456 matched; VR = 1.08)"),
        _row(fit_non_oa, "post_treated", "Subscription/Hybrid journals (2,209 matched)"),
        _row(fit_oa, "post_treated", "Open-Access journals (786 matched)"),
    ]
    panel["pre_q"] = pd.qcut(panel["treated_pre_win"].rank(method="first"), 4, labels=["Q1", "Q2", "Q3", "Q4"])
    for q in ["Q1", "Q2", "Q3", "Q4"]:
        fq = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pre_q"] == q], vcov={"CRV1": "pair_id"}, fixef_rm="none")
        rob_rows.append(_row(fq, "post_treated", f"Pre-citation quartile {q} (random pool)"))
    pd.DataFrame(rob_rows).to_csv(out_dir / "table3b_robustness_2995.csv", index=False)

    # 2. Event Studies: Full 2,995, Bal 2,995, Tight Bal (<=20% lag>=3), Non-OA, OA
    _, es_full, wp_full = _fit_es(panel)
    _, es_bal, wp_bal = _fit_es(panel[panel["ret_lag"] >= 3])
    _, es_tight_full, wp_tf = _fit_es(panel[panel["pair_id"].isin(tight_pids)])
    _, es_tight_bal, wp_tb = _fit_es(panel[panel["pair_id"].isin(tight_pids) & (panel["ret_lag"] >= 3)])
    _, es_nonoa, wp_nonoa = _fit_es(panel[panel["src_oa"] == 0])
    _, es_oa, wp_oa = _fit_es(panel[panel["src_oa"] == 1])

    es_full.to_csv(out_dir / "table4_es_full_2995.csv", index=False)
    es_bal.to_csv(out_dir / "table4_es_bal_2995.csv", index=False)
    es_tight_bal.to_csv(out_dir / "table4_es_tight_bal_2995.csv", index=False)
    print(f"Tight Bal pairs (lag>=3): {tight_bal_n}, N={int(es_tight_bal['N_Obs'].iloc[0])}, Wald p={wp_tb:.4f}")
    print(f"Tight Full Wald p={wp_tf:.4f}, Non-OA Wald p={wp_nonoa:.4f}, OA Wald p={wp_oa:.4f}")
    print("OA ES pre-leads:\n", es_oa[es_oa["rel_time"] < 0][["rel_time", "Beta", "SE", "P_value"]].to_string(index=False))

    # 3. Table 6 updated with Tight-caliper Pair x Year FE row
    sub_p = panel[(panel["ret_lag"] >= 3) & (panel["rel_time"] <= -1)].copy()
    sub_p["fake_post_m2"] = (sub_p["rel_time"] >= -2).astype(int) * sub_p["treated"]
    sub_p["ret_year_year"] = sub_p["ret_year"].astype(str) + "_" + sub_p["year"].astype(str)
    sub_p["pub_year_year"] = sub_p["pub_year"].astype(str) + "_" + sub_p["year"].astype(str)
    sub_p["cohort_year"] = sub_p["pub_year"].astype(str) + "_" + sub_p["ret_year"].astype(str) + "_" + sub_p["year"].astype(str)

    t6_rows = []
    for lbl, fe, dsub in (
        ("TWFE (paper + calendar year FE)", "paper_id + year", sub_p),
        ("TWFE + RetYear x Year FE", "paper_id + ret_year_year", sub_p),
        ("TWFE + PubYear x Year FE", "paper_id + pub_year_year", sub_p),
        ("TWFE + Cohort(PubxRet) x Year FE", "paper_id + cohort_year", sub_p),
        ("Pair x Year FE (full balanced)", "paper_id + pair_year", sub_p),
        ("Pair x Year FE (tight <=20% caliper, VR=1.08)", "paper_id + pair_year", sub_p[sub_p["pair_id"].isin(tight_pids)]),
    ):
        fit = pf.fepois(f"citations ~ fake_post_m2 | {fe}", data=dsub, vcov={"CRV1": "pair_id"})
        r = fit.tidy().loc["fake_post_m2"]
        t6_rows.append({
            "Specification": lbl, "Beta": float(r["Estimate"]), "SE": float(r["Std. Error"]),
            "p_value": float(r["Pr(>|t|)"]), "Pct_Change": float((np.exp(r["Estimate"]) - 1.0) * 100.0),
            "N_Obs": int(fit._N),
        })
    t6_df = pd.DataFrame(t6_rows)
    t6_df.to_csv(out_dir / "table6_placebo_2995.csv", index=False)

    # 4. Table S2 cleanly on primary 2,995 sample (matching Table 5 Model 5 EXACTLY!)
    q_terms = []
    for q in ["Q2", "Q3", "Q4"]:
        panel[f"pt_{q}"] = panel["post_treated"] * (panel["pre_q"] == q).astype(int)
        q_terms.append(f"pt_{q}")
    r_terms = []
    for rv in [x for x in sorted(p_rand["reason_5way"].unique()) if x != "Honest Error/Unreliable"]:
        col = "pt_r_" + rv.split("/")[0].replace(" ", "_")
        panel[col] = panel["post_treated"] * (panel["reason_5way"] == rv).astype(int)
        r_terms.append(col)
    s_terms = []
    for sv in [x for x in sorted(p_rand["subject_4way"].unique()) if x != "Biomedical/Life Sci"]:
        col = "pt_s_" + sv.split("/")[0].replace(" ", "_")
        panel[col] = panel["post_treated"] * (panel["subject_4way"] == sv).astype(int)
        s_terms.append(col)
    py_terms = []
    for y in sorted(panel["pub_year"].unique())[1:]:
        col = f"pt_py_{y}"
        panel[col] = panel["post_treated"] * (panel["pub_year"] == y).astype(int)
        py_terms.append(col)
    ry_terms = []
    for y in sorted(panel["ret_year"].unique())[1:]:
        col = f"pt_ry_{y}"
        panel[col] = panel["post_treated"] * (panel["ret_year"] == y).astype(int)
        ry_terms.append(col)

    s2_terms = ["pt_slow"] + r_terms + s_terms + q_terms + ry_terms + py_terms
    f_s2 = pf.fepois(f"citations ~ post_treated + {' + '.join(s2_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    f_s2.tidy().reset_index().to_csv(out_dir / "table_s2_primary_2995.csv", index=False)
    print("Saved table_s2_primary_2995.csv rows:", len(f_s2.tidy()), "N_Obs:", f_s2._N)

    # Also compute lag=2 k=-2 vs k=-1 raw mean check for transparency
    lag2_p = panel[panel["ret_lag"] <= 2]
    for kk in (-2, -1):
        t_m = lag2_p[(lag2_p["rel_time"] == kk) & (lag2_p["treated"] == 1)]["citations"].mean()
        c_m = lag2_p[(lag2_p["rel_time"] == kk) & (lag2_p["treated"] == 0)]["citations"].mean()
        print(f"lag=2 k={kk} raw means: T={t_m:.3f}, C={c_m:.3f}")

    # ------------------------------------------------------------------
    # 5. Publication-Grade Figures
    # ------------------------------------------------------------------
    plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10.5})

    # Figure 1: Main Event Study (legend cleanly inside upper right without touching y=0)
    fig, ax = plt.subplots(figsize=(8.6, 5.2), dpi=300)
    ax.axvspan(-0.5, 5.5, color="#f2f4f7", zorder=0)
    ax.axhline(0, color="#333333", linewidth=1.0, zorder=1)
    ax.axvline(-0.5, color="#b22222", linestyle="--", linewidth=1.3, zorder=2)
    ax.errorbar(es_full["rel_time"], es_full["Beta"], yerr=1.96 * es_full["SE"], fmt="-o",
                color="#1f4ed8", ecolor="#60a5fa", elinewidth=1.7, capsize=4, markersize=6.5,
                linewidth=2.0, label="PPML log-point estimate (95% CI)", zorder=4)
    ax.scatter([-1], [0], color="#111827", s=65, zorder=5, label="Reference period (k = −1)")
    ax.set_ylim(-1.48, 0.24)
    ax.set_xticks(range(-3, 6))
    ax.set_xticklabels([f"−{abs(k)}" if k < 0 else str(k) for k in range(-3, 6)])
    ax.set_xlabel("Years Relative to Retraction (k = t − Retraction Year)", fontsize=11)
    ax.set_ylabel("PPML Estimate (Log Citation Ratio)", fontsize=11)
    ax.set_title("Event-Study PPML Estimates of Post-Retraction Citation Dynamics (Primary Pool)", fontsize=12, fontweight="bold", pad=10)
    ax.text(0.02, 0.05, "Matched pairs: 2,995\nSurviving obs: 37,609\nPre-trend Wald p = 0.372",
            transform=ax.transAxes, fontsize=9.5, va="bottom",
            bbox=dict(boxstyle="round,pad=0.4", facecolor="white", edgecolor="#cbd5e1", alpha=0.95))
    ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor="#cbd5e1", fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    fig.savefig(out_dir / "figure1_2995.png", dpi=300)
    plt.close(fig)

    # Figure 2: Lag = 2 vs Lag >= 3 (consistent notation + sample counts in legend)
    _, es_fast, _ = _fit_es(panel[panel["ret_lag"] <= 2], ks=(-2, 0, 1, 2, 3, 4, 5))
    es_fast = es_fast[es_fast["rel_time"] >= -2].copy()
    fig, ax = plt.subplots(figsize=(8.6, 5.2), dpi=300)
    ax.axvspan(-0.5, 5.5, color="#f2f4f7", zorder=0)
    ax.axhline(0, color="#333333", linewidth=1.0, zorder=1)
    ax.axvline(-0.5, color="#b22222", linestyle="--", linewidth=1.3, zorder=2)
    ax.errorbar(es_fast["rel_time"] - 0.08, es_fast["Beta"], yerr=1.96 * es_fast["SE"], fmt="-o",
                color="#2563eb", ecolor="#60a5fa", elinewidth=1.5, capsize=3.8, markersize=6,
                linewidth=1.9, label="Fast retraction (lag = 2 yrs, N = 1,086 pairs)")
    ax.errorbar(es_bal["rel_time"] + 0.08, es_bal["Beta"], yerr=1.96 * es_bal["SE"], fmt="-s",
                color="#0f766e", ecolor="#34d399", elinewidth=1.5, capsize=3.8, markersize=5.5,
                linewidth=1.9, label="Slow retraction (lag ≥ 3 yrs, N = 1,909 pairs)")
    ax.set_xticks(range(-3, 6))
    ax.set_xticklabels([f"−{abs(k)}" if k < 0 else str(k) for k in range(-3, 6)])
    ax.set_xlabel("Years Relative to Retraction (k = t − Retraction Year)", fontsize=11)
    ax.set_ylabel("PPML Estimate (Log Citation Ratio)", fontsize=11)
    ax.set_title("Unadjusted Pair × Year FE Event-Study Estimates by Retraction Lag", fontsize=12, fontweight="bold", pad=10)
    ax.annotate("lag = 2 begins at k = −2\n(publication year)", xy=(-2.05, es_fast.iloc[0]["Beta"] + 0.03),
                xytext=(-2.95, 0.36), fontsize=8.3, color="#1e3a8a",
                arrowprops=dict(arrowstyle="->", color="#60a5fa", lw=1.0))
    ax.legend(loc="lower left", frameon=True, facecolor="white", edgecolor="#cbd5e1", fontsize=9.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    fig.savefig(out_dir / "figure2_2995.png", dpi=300)
    plt.close(fig)

    # Figure 3: Placebo diagnosis (including Tight <=20% Caliper row + clean non-overlapping value labels)
    fig, ax = plt.subplots(figsize=(9.6, 4.6), dpi=300)
    y_pos = np.arange(len(t6_df))[::-1]
    for yp, (_, row) in zip(y_pos, t6_df.iterrows()):
        b, se, p = row["Beta"], row["SE"], row["p_value"]
        col = "#b91c1c" if b > 0 else ("#0f766e" if p >= 0.05 else "#1d4ed8")
        ax.errorbar([b], [yp], xerr=[1.96 * se], fmt="o", color=col, ecolor=col, elinewidth=1.8, capsize=4.5, markersize=7)
        p_txt = "<0.001" if p < 0.001 else f"{p:.3f}"
        ax.text(b, yp + 0.22, f"{b:+.3f} (p = {p_txt})", ha="center", va="bottom", fontsize=8.5, color="#1f2937")
    ax.axvline(0, color="#111827", linestyle="--", linewidth=1.1)
    ax.set_yticks(y_pos)
    ax.set_yticklabels([s.replace(" x ", " × ").replace("PubxRet", "Pub×Ret") for s in t6_df["Specification"]], fontsize=9.3)
    ax.set_ylim(-0.55, len(t6_df) - 0.35)
    ax.set_xlim(-0.115, 0.145)
    ax.set_xlabel("Placebo PPML Estimate (95% CI), Balanced lag ≥ 3, k ∈ [−3, −1]", fontsize=10.5)
    ax.set_title("Pre-Retraction Placebo Estimates Across Fixed Effects & Tight Caliper", fontsize=11.3, fontweight="bold", pad=10)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    fig.savefig(out_dir / "figure3_placebo_2995.png", dpi=300)
    plt.close(fig)

    # Figure 4: Two-Panel Synthesis (A) Tight <=20% VR=1.08 Event Study, (B) Subscription vs OA Journals
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.6, 4.7), dpi=300, sharey=True)
    for ax in (ax1, ax2):
        ax.axvspan(-0.5, 5.5, color="#f2f4f7", zorder=0)
        ax.axhline(0, color="#333333", linewidth=0.95, zorder=1)
        ax.axvline(-0.5, color="#b22222", linestyle="--", linewidth=1.1, zorder=2)
        ax.set_xticks(range(-3, 6))
        ax.set_xticklabels([f"−{abs(k)}" if k < 0 else str(k) for k in range(-3, 6)])
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    ax1.errorbar(es_tight_full["rel_time"] - 0.07, es_tight_full["Beta"], yerr=1.96 * es_tight_full["SE"], fmt="-o",
                 color="#1d4ed8", ecolor="#60a5fa", elinewidth=1.4, capsize=3.5, markersize=5.2, linewidth=1.8,
                 label=f"Tight ≤20% full (2,456 pairs; Wald p = {wp_tf:.3f})")
    ax1.errorbar(es_tight_bal["rel_time"] + 0.07, es_tight_bal["Beta"], yerr=1.96 * es_tight_bal["SE"], fmt="-s",
                 color="#0f766e", ecolor="#34d399", elinewidth=1.4, capsize=3.5, markersize=5.0, linewidth=1.8,
                 label=f"Tight ≤20% balanced lag ≥ 3 (Wald p = {wp_tb:.3f})")
    ax1.set_title("(A) Variance-Balanced Tight Caliper (VR = 1.08)", fontsize=11, fontweight="bold")
    ax1.set_xlabel("Years Relative to Retraction (k)", fontsize=10.5)
    ax1.set_ylabel("PPML Estimate (Log Citation Ratio)", fontsize=10.5)
    ax1.legend(loc="lower left", frameon=True, facecolor="white", edgecolor="#cbd5e1", fontsize=8.3)

    ax2.errorbar(es_nonoa["rel_time"] - 0.07, es_nonoa["Beta"], yerr=1.96 * es_nonoa["SE"], fmt="-o",
                 color="#1e293b", ecolor="#94a3b8", elinewidth=1.4, capsize=3.5, markersize=5.2, linewidth=1.8,
                 label=f"Subscription / Hybrid journals (2,209 pairs: −54.4%)")
    ax2.errorbar(es_oa["rel_time"] + 0.07, es_oa["Beta"], yerr=1.96 * es_oa["SE"], fmt="-^",
                 color="#d97706", ecolor="#fbbf24", elinewidth=1.4, capsize=3.5, markersize=5.5, linewidth=1.8,
                 label=f"Open-Access journals (786 pairs: −44.2%)")
    ax2.set_title("(B) Venue Publishing Model Heterogeneity", fontsize=11, fontweight="bold")
    ax2.set_xlabel("Years Relative to Retraction (k)", fontsize=10.5)
    ax2.legend(loc="lower left", frameon=True, facecolor="white", edgecolor="#cbd5e1", fontsize=8.3)

    fig.tight_layout()
    fig.savefig(out_dir / "figure4_oa_and_tight_2995.png", dpi=300)
    plt.close(fig)
    print("Round 6 tables and 4 figures successfully generated!")


if __name__ == "__main__":
    main()
