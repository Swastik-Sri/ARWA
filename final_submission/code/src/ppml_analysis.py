"""
PPML Difference-in-Differences and Event-Study estimation using pyfixest.
"""

from __future__ import annotations

import re
from typing import Any, Dict, List, Tuple

import numpy as np
import pandas as pd
import pyfixest as pf
from scipy import stats


def compute_summary_stats(panel_df: pd.DataFrame) -> pd.DataFrame:
    """Compute pre/post summary statistics for treated vs. control papers."""
    rows: List[Dict[str, Any]] = []
    for treated_val, group_label in ((1, "Retracted (Treated)"), (0, "Matched Control")):
        sub = panel_df[panel_df["treated"] == treated_val]
        for period_label, mask in (
            ("All Years", pd.Series(True, index=sub.index)),
            ("Pre-Retraction (k < 0)", sub["post"] == 0),
            ("Post-Retraction (k >= 0)", sub["post"] == 1),
        ):
            s = sub.loc[mask, "citations"]
            rows.append(
                {
                    "Group": group_label,
                    "Period": period_label,
                    "N_Papers": int(sub.loc[mask, "paper_id"].nunique()),
                    "N_Paper_Years": int(len(s)),
                    "Mean_Citations": float(s.mean()) if len(s) else np.nan,
                    "SD_Citations": float(s.std(ddof=1)) if len(s) > 1 else np.nan,
                    "Median_Citations": float(s.median()) if len(s) else np.nan,
                    "Zero_Share": float((s == 0).mean()) if len(s) else np.nan,
                }
            )
    return pd.DataFrame(rows)


def _extract_model_row(
    fit: Any, term: str, model_name: str
) -> Dict[str, Any]:
    """Extract coefficient, SE, p-value, IRR, and 95% CI from a pyfixest model."""
    tidy = fit.tidy()
    if term not in tidy.index:
        raise KeyError(f"Term '{term}' not found in model '{model_name}': {list(tidy.index)}")
    row = tidy.loc[term]
    beta = float(row["Estimate"])
    se = float(row["Std. Error"])
    z_val = float(row["t value"])
    p_val = float(row["Pr(>|t|)"])
    ci_low = beta - 1.96 * se
    ci_high = beta + 1.96 * se
    return {
        "Model": model_name,
        "Term": term,
        "Beta": beta,
        "SE": se,
        "Z_stat": z_val,
        "P_value": p_val,
        "IRR": float(np.exp(beta)),
        "IRR_CI_Low": float(np.exp(ci_low)),
        "IRR_CI_High": float(np.exp(ci_high)),
        "Pct_Change": float((np.exp(beta) - 1.0) * 100.0),
        "N_Obs": int(fit._N),
    }


def run_static_ppml(panel_df: pd.DataFrame) -> pd.DataFrame:
    """
    Estimate static PPML DiD models:
      1. Baseline TWFE (paper_id + year FE, clustered by pair_id)
      2. Pair x Year FE (paper_id + pair_year FE, clustered by pair_id)
      3. Reason Heterogeneity (Misconduct/Fraud vs. Error/Other)
    """
    df = panel_df.copy()
    df["post_treated"] = df["post"] * df["treated"]
    df["post_treated_misconduct"] = df["post_treated"] * df["is_misconduct"]

    results: List[Dict[str, Any]] = []

    fit_twfe = pf.fepois(
        "citations ~ post_treated | paper_id + year",
        data=df,
        vcov={"CRV1": "pair_id"},
    )
    results.append(_extract_model_row(fit_twfe, "post_treated", "1. Baseline TWFE PPML"))

    fit_pair_yr = pf.fepois(
        "citations ~ post_treated | paper_id + pair_year",
        data=df,
        vcov={"CRV1": "pair_id"},
    )
    results.append(
        _extract_model_row(fit_pair_yr, "post_treated", "2. Pair x Year FE PPML")
    )

    fit_het = pf.fepois(
        "citations ~ post_treated + post_treated_misconduct | paper_id + pair_year",
        data=df,
        vcov={"CRV1": "pair_id"},
    )
    results.append(
        _extract_model_row(fit_het, "post_treated", "3. Heterogeneity (Base: Error/Other)")
    )
    results.append(
        _extract_model_row(
            fit_het,
            "post_treated_misconduct",
            "3. Heterogeneity (Interaction: Misconduct/Fraud)",
        )
    )

    if "is_biomed" in df.columns:
        df["post_treated_biomed"] = df["post_treated"] * df["is_biomed"]
        fit_bio = pf.fepois(
            "citations ~ post_treated + post_treated_biomed | paper_id + pair_year",
            data=df,
            vcov={"CRV1": "pair_id"},
        )
        results.append(
            _extract_model_row(fit_bio, "post_treated", "4. Discipline (Base: Other Sciences)")
        )
        results.append(
            _extract_model_row(fit_bio, "post_treated_biomed", "4. Discipline (Interaction: Biomedical/Health)")
        )

    if "is_slow_lag" in df.columns:
        df["post_treated_slow"] = df["post_treated"] * df["is_slow_lag"]
        fit_lag = pf.fepois(
            "citations ~ post_treated + post_treated_slow | paper_id + pair_year",
            data=df,
            vcov={"CRV1": "pair_id"},
        )
        results.append(
            _extract_model_row(fit_lag, "post_treated", "5. Retraction Lag (Base: Fast, lag = 2 yrs)")
        )
        results.append(
            _extract_model_row(fit_lag, "post_treated_slow", "5. Retraction Lag (Interaction: Slow, lag > 2 yrs)")
        )

        # Cohort-overlap robustness: 2013-2017 pub cohorts + ret_year trend control
        df_ov = df[df["pub_year"].between(2013, 2017)].copy()
        df_ov["post_treated_retyr"] = df_ov["post_treated"] * (df_ov["ret_year"] - 2015)
        fit_lag_ov = pf.fepois(
            "citations ~ post_treated + post_treated_slow + post_treated_retyr | paper_id + pair_year",
            data=df_ov,
            vcov={"CRV1": "pair_id"},
        )
        results.append(
            _extract_model_row(fit_lag_ov, "post_treated_slow", "5b. Lag Check (2013-2017 + RetYear Trend)")
        )

        # Pre-period k = -1 only (exclude partial publication year k = -2 and k = -3)
        df_km1 = df[df["rel_time"] >= -1].copy()
        df_km1["post_treated_slow"] = df_km1["post_treated"] * df_km1["is_slow_lag"]
        fit_lag_km1 = pf.fepois(
            "citations ~ post_treated + post_treated_slow | paper_id + pair_year",
            data=df_km1,
            vcov={"CRV1": "pair_id"},
        )
        results.append(
            _extract_model_row(fit_lag_km1, "post_treated_slow", "5c. Lag Check (Pre-period k = -1 only)")
        )

    # Sensitivity: drop k = 0 (partial-year retraction exposure)
    df_nok0 = df[df["rel_time"] != 0].copy()
    fit_nok0 = pf.fepois(
        "citations ~ post_treated | paper_id + pair_year",
        data=df_nok0,
        vcov={"CRV1": "pair_id"},
    )
    results.append(
        _extract_model_row(fit_nok0, "post_treated", "6. Sensitivity: Pair x Year FE (Drop k=0)")
    )

    return pd.DataFrame(results)


def run_event_study_ppml(
    panel_df: pd.DataFrame,
    ref_period: int = -1,
    fe_spec: str = "paper_id + pair_year",
) -> Tuple[pd.DataFrame, Dict[str, float]]:
    """
    Estimate dynamic PPML event study with paper and year fixed effects,
    clustered at pair_id, plus joint Wald test on pre-retraction coefficients.
    """
    df = panel_df.copy()
    rel_times = sorted(df["rel_time"].unique())
    est_times = [k for k in rel_times if k != ref_period]

    interaction_cols: List[str] = []
    col_to_k: Dict[str, int] = {}
    for k in est_times:
        col_name = f"D_k_{'m' + str(abs(k)) if k < 0 else 'p' + str(k)}"
        df[col_name] = ((df["rel_time"] == k) & (df["treated"] == 1)).astype(int)
        interaction_cols.append(col_name)
        col_to_k[col_name] = k

    rhs = " + ".join(interaction_cols)
    fit = pf.fepois(
        f"citations ~ {rhs} | {fe_spec}",
        data=df,
        vcov={"CRV1": "pair_id"},
    )

    tidy = fit.tidy()
    coef_rows: List[Dict[str, Any]] = [
        {
            "rel_time": ref_period,
            "Beta": 0.0,
            "SE": 0.0,
            "CI_Low": 0.0,
            "CI_High": 0.0,
            "IRR": 1.0,
            "IRR_CI_Low": 1.0,
            "IRR_CI_High": 1.0,
            "P_value": np.nan,
            "N_Obs": int(fit._N),
        }
    ]

    for col in interaction_cols:
        k = col_to_k[col]
        if col in tidy.index:
            beta = float(tidy.loc[col, "Estimate"])
            se = float(tidy.loc[col, "Std. Error"])
            p_val = float(tidy.loc[col, "Pr(>|t|)"])
        else:
            beta, se, p_val = np.nan, np.nan, np.nan
        ci_low = beta - 1.96 * se
        ci_high = beta + 1.96 * se
        coef_rows.append(
            {
                "rel_time": k,
                "Beta": beta,
                "SE": se,
                "CI_Low": ci_low,
                "CI_High": ci_high,
                "IRR": float(np.exp(beta)) if np.isfinite(beta) else np.nan,
                "IRR_CI_Low": float(np.exp(ci_low)) if np.isfinite(ci_low) else np.nan,
                "IRR_CI_High": float(np.exp(ci_high)) if np.isfinite(ci_high) else np.nan,
                "P_value": p_val,
                "N_Obs": int(fit._N),
            }
        )

    es_df = pd.DataFrame(coef_rows).sort_values("rel_time").reset_index(drop=True)

    # Joint Wald chi-squared test on pre-retraction leads (k < -1)
    pre_cols = [c for c, k in col_to_k.items() if k < ref_period and c in tidy.index]
    wald_stats = {"pretrend_chi2": np.nan, "pretrend_df": 0, "pretrend_p": np.nan}
    if pre_cols:
        try:
            vcov_mat = fit._vcov
            coef_names = list(tidy.index)
            idxs = [coef_names.index(c) for c in pre_cols]
            b_pre = tidy.loc[pre_cols, "Estimate"].to_numpy(dtype=float)
            v_pre = np.asarray(vcov_mat, dtype=float)[np.ix_(idxs, idxs)]
            chi2_stat = float(b_pre.T @ np.linalg.pinv(v_pre) @ b_pre)
            df_pre = len(pre_cols)
            p_pre = float(1.0 - stats.chi2.cdf(chi2_stat, df_pre))
            wald_stats = {
                "pretrend_chi2": chi2_stat,
                "pretrend_df": df_pre,
                "pretrend_p": p_pre,
            }
        except Exception:
            pass

    return es_df, wald_stats
