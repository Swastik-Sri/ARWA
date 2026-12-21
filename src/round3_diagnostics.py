"""
Round 3 JOI Referee Diagnostics on outputs_v4/:
  - M3: Diagnose TWFE placebo sign-flip (+0.088 vs -0.046 Pair x Year FE)
  - M4: Sequential collinearity test + VIF + condition number for Retraction Lag
  - M5: Compare Naturally Matched vs. Targeted-Bracket Recovered controls
  - Minor 4: Wilson 95% CIs on the 765-work citing audit
"""

from __future__ import annotations

import json
import math
from pathlib import Path

import numpy as np
import pandas as pd
import pyfixest as pf

from src.comprehensive_analysis import build_v4_panel


def wilson_ci(k: int, n: int, z: float = 1.96) -> tuple[float, float]:
    p = k / n
    denom = 1.0 + z * z / n
    center = (p + z * z / (2.0 * n)) / denom
    half = (z * math.sqrt((p * (1.0 - p) + z * z / (4.0 * n)) / n)) / denom
    return center - half, center + half


def run_round3_diagnostics() -> None:
    panel, pairs, _ = build_v4_panel(Path("outputs_v4"))
    panel["post_treated"] = panel["post"] * panel["treated"]
    panel["pt_slow"] = panel["post_treated"] * panel["is_slow_lag"]

    # -------------------------------------------------------------------------
    # M3: Diagnose TWFE Placebo Sign-Flip (+0.088 vs -0.046 Pair x Year FE)
    # -------------------------------------------------------------------------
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
        m3_rows.append(
            {
                "Specification": lbl,
                "Beta": float(r["Estimate"]),
                "SE": float(r["Std. Error"]),
                "p_value": float(r["Pr(>|t|)"]),
                "Pct_Change": float((np.exp(r["Estimate"]) - 1.0) * 100.0),
                "N_Obs": int(fit._N),
            }
        )
    m3_df = pd.DataFrame(m3_rows)
    m3_df.to_csv("outputs_v4/table_m3_twfe_diagnosis.csv", index=False)
    print("\n=== M3: TWFE PLACEBO SIGN-FLIP DIAGNOSIS ===\n", m3_df.to_string(index=False))

    # -------------------------------------------------------------------------
    # M4: Sequential Lag Attenuation + VIF + Condition Number
    # -------------------------------------------------------------------------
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

    # Filter to active treated post observations (where regressors vary) for VIF & cond number
    active_post = panel[(panel["post_treated"] == 1)]
    m4_specs = [
        ("1. Baseline (Post x Retracted + Slow)", ["pt_slow"]),
        ("2. + PubYear FE", ["pt_slow"] + py_terms),
        ("3. + RetYear FE", ["pt_slow"] + ry_terms),
        ("4. + PubYear FE + RetYear FE", ["pt_slow"] + py_terms + ry_terms),
        ("5. Saturated (+ Quartiles + Reason + Subject)", ["pt_slow"] + py_terms + ry_terms + q_terms + r_terms + s_terms),
    ]
    m4_rows = []
    for lbl, extra_cols in m4_specs:
        rhs = " + ".join(["post_treated"] + extra_cols)
        fit = pf.fepois(f"citations ~ {rhs} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
        tidy = fit.tidy()
        r_base = tidy.loc["post_treated"]
        r_slow = tidy.loc["pt_slow"]

        # VIF of pt_slow within treated-post cells and condition number of standardized extra_cols
        X_sub = active_post[extra_cols].to_numpy(dtype=float)
        if X_sub.shape[1] == 1:
            vif_slow = 1.0
            cond_num = 1.0
        else:
            y_slow = X_sub[:, 0]
            X_oth = np.column_stack([np.ones(len(y_slow)), X_sub[:, 1:]])
            beta_aux, *_ = np.linalg.lstsq(X_oth, y_slow, rcond=None)
            y_hat = X_oth @ beta_aux
            ss_res = np.sum((y_slow - y_hat) ** 2)
            ss_tot = np.sum((y_slow - y_slow.mean()) ** 2)
            r2_aux = 1.0 - ss_res / ss_tot if ss_tot > 0 else 0.0
            vif_slow = 1.0 / max(1e-9, 1.0 - r2_aux)
            X_std = (X_sub - X_sub.mean(axis=0)) / np.where(X_sub.std(axis=0) > 0, X_sub.std(axis=0), 1.0)
            cond_num = float(np.linalg.cond(X_std))

        m4_rows.append(
            {
                "Specification": lbl,
                "Base_Beta": float(r_base["Estimate"]),
                "Base_SE": float(r_base["Std. Error"]),
                "Slow_Beta": float(r_slow["Estimate"]),
                "Slow_SE": float(r_slow["Std. Error"]),
                "Slow_p": float(r_slow["Pr(>|t|)"]),
                "VIF_Slow": vif_slow,
                "Cond_Num": cond_num,
                "N_Obs": int(fit._N),
            }
        )
    m4_df = pd.DataFrame(m4_rows)
    m4_df.to_csv("outputs_v4/table_m4_sequential_vif.csv", index=False)
    print("\n=== M4: SEQUENTIAL COLLINEARITY & VIF ===\n", m4_df.to_string(index=False))

    # -------------------------------------------------------------------------
    # M5: Recovered vs. Naturally Matched Comparison
    # -------------------------------------------------------------------------
    v3_pairs = pd.read_csv("outputs_v3/matched_pairs_metadata.csv")
    v3_dois = set(v3_pairs["treated_doi"])
    pairs["match_source"] = np.where(pairs["treated_doi"].isin(v3_dois), "Naturally matched (25-sample)", "Targeted-bracket recovered")

    tw = json.loads(Path("outputs_v4/cache_treated_works.json").read_text(encoding="utf-8"))
    pairs["treated_is_article"] = pairs["treated_doi"].map(lambda d: int((tw.get(d, {}).get("type") == "article")))
    pairs["is_clinical_or_bio"] = pairs["subject_4way"].isin(["Clinical/Health", "Biomedical/Life Sci"]).astype(int)

    m5_rows = []
    for grp, sub in pairs.groupby("match_source"):
        vr = sub["treated_pre_win"].var(ddof=1) / sub["control_pre_win"].var(ddof=1)
        m5_rows.append(
            {
                "Group": grp,
                "N_Pairs": len(sub),
                "Treated_Win_Mean": sub["treated_pre_win"].mean(),
                "Treated_Win_Med": sub["treated_pre_win"].median(),
                "Control_Win_Mean": sub["control_pre_win"].mean(),
                "Control_Win_Med": sub["control_pre_win"].median(),
                "Window_VR": vr,
                "Share_Article_Pct": sub["treated_is_article"].mean() * 100.0,
                "Share_BioClinical_Pct": sub["is_clinical_or_bio"].mean() * 100.0,
                "Share_Slow_Lag_Pct": (sub["ret_lag"] > 2).mean() * 100.0,
            }
        )
    m5_df = pd.DataFrame(m5_rows)
    m5_df.to_csv("outputs_v4/table_m5_recovered_vs_natural.csv", index=False)
    print("\n=== M5: RECOVERED VS NATURALLY MATCHED ===\n", m5_df.to_string(index=False))

    # -------------------------------------------------------------------------
    # Minor 4: Wilson 95% CIs on Citing Audit
    # -------------------------------------------------------------------------
    audit = json.loads(Path("outputs_v4/citing_audit.json").read_text(encoding="utf-8"))
    n_tot = audit["total_citing_works_k0_k1"]
    n_not = audit["retraction_notice_cites"]
    n_self = audit["self_cites"]
    ci_not = wilson_ci(n_not, n_tot)
    ci_self = wilson_ci(n_self, n_tot)
    print(f"\n=== AUDIT WILSON 95% CIs (N={n_tot}) ===")
    print(f"Notice cites: {n_not}/{n_tot} = {n_not/n_tot*100:.1f}% (95% CI [{ci_not[0]*100:.1f}%, {ci_not[1]*100:.1f}%])")
    print(f"Self-cites:   {n_self}/{n_tot} = {n_self/n_tot*100:.1f}% (95% CI [{ci_self[0]*100:.1f}%, {ci_self[1]*100:.1f}%])")


if __name__ == "__main__":
    run_round3_diagnostics()
