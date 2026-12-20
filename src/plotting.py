"""
Publication-grade event-study plotting for Scientometrics.
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd


def plot_event_study(
    es_df: pd.DataFrame,
    wald_stats: Dict[str, float],
    out_path: str | Path,
    n_pairs: int,
) -> Path:
    """Plot PPML event-study coefficients with 95% CIs and save at 300 DPI."""
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    plt.rcParams.update(
        {
            "font.family": "sans-serif",
            "font.size": 10,
            "axes.spines.top": False,
            "axes.spines.right": False,
        }
    )

    fig, ax = plt.subplots(figsize=(7.5, 4.6), dpi=300)

    x = es_df["rel_time"].to_numpy()
    y = es_df["Beta"].to_numpy()
    yerr_low = y - es_df["CI_Low"].to_numpy()
    yerr_high = es_df["CI_High"].to_numpy() - y

    ax.axvspan(-0.5, x.max() + 0.4, color="#f3f4f6", alpha=0.85, zorder=0)
    ax.axhline(0.0, color="#374151", linestyle="-", linewidth=0.9, zorder=1)
    ax.axvline(-0.5, color="#b91c1c", linestyle="--", linewidth=1.2, zorder=2)

    ax.errorbar(
        x,
        y,
        yerr=[yerr_low, yerr_high],
        fmt="o-",
        color="#1d4ed8",
        ecolor="#60a5fa",
        elinewidth=1.8,
        capsize=4,
        markersize=6,
        linewidth=1.6,
        zorder=3,
        label="PPML log-point estimate (95% CI)",
    )

    # Highlight reference period k = -1
    ref_row = es_df[es_df["rel_time"] == -1]
    if not ref_row.empty:
        ax.scatter([-1], [0], color="#111827", s=45, zorder=4, label="Reference (k = -1)")

    ax.set_xticks(x)
    ax.set_xlabel("Years Relative to Retraction (k = t − Retraction Year)", fontsize=10.5)
    ax.set_ylabel("PPML Estimate (Log Citation Ratio)", fontsize=10.5)
    ax.set_title(
        "Event-Study PPML Estimates of Post-Retraction Citation Dynamics",
        fontsize=11.5,
        fontweight="bold",
        pad=10,
    )

    p_pre = wald_stats.get("pretrend_p", np.nan)
    pre_text = (
        f"Pre-trend Wald p = {p_pre:.3f}"
        if np.isfinite(p_pre)
        else "Pre-trend Wald p = N/A"
    )
    info_text = f"Matched pairs: {n_pairs:,}\nN (obs): {int(es_df['N_Obs'].iloc[0]):,}\n{pre_text}"
    ax.text(
        0.02,
        0.05,
        info_text,
        transform=ax.transAxes,
        fontsize=8.5,
        verticalalignment="bottom",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="white", edgecolor="#d1d5db"),
    )

    ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor="#e5e7eb", fontsize=8.5)
    fig.tight_layout()
    fig.savefig(out, dpi=300, bbox_inches="tight")
    plt.close(fig)
    return out


def plot_lag_comparison(
    es_fast: pd.DataFrame,
    es_slow: pd.DataFrame,
    out_path: str | Path,
) -> Path:
    """Plot side-by-side Fast (lag = 2 yrs) vs. Slow (lag > 2 yrs) event-study curves."""
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    plt.rcParams.update(
        {
            "font.family": "sans-serif",
            "font.size": 10,
            "axes.spines.top": False,
            "axes.spines.right": False,
        }
    )

    fig, ax = plt.subplots(figsize=(7.5, 4.6), dpi=300)
    x_ticks = np.array(sorted(set(es_fast["rel_time"]).union(set(es_slow["rel_time"]))))
    ax.axvspan(-0.5, x_ticks.max() + 0.4, color="#f3f4f6", alpha=0.85, zorder=0)
    ax.axhline(0.0, color="#374151", linestyle="-", linewidth=0.9, zorder=1)
    ax.axvline(-0.5, color="#b91c1c", linestyle="--", linewidth=1.2, zorder=2)

    for df_sub, label, color, marker, offset in (
        (es_fast, "Fast retraction (lag = 2 yrs)", "#1d4ed8", "o", -0.08),
        (es_slow, "Slow retraction (lag > 2 yrs)", "#047857", "s", 0.08),
    ):
        xi = df_sub["rel_time"].to_numpy() + offset
        yi = df_sub["Beta"].to_numpy()
        yerr_l = yi - df_sub["CI_Low"].to_numpy()
        yerr_h = df_sub["CI_High"].to_numpy() - yi
        ax.errorbar(
            xi,
            yi,
            yerr=[yerr_l, yerr_h],
            fmt=f"{marker}-",
            color=color,
            ecolor=color,
            alpha=0.85,
            elinewidth=1.5,
            capsize=3.5,
            markersize=5.5,
            linewidth=1.5,
            zorder=3,
            label=label,
        )

    ax.set_xticks(x_ticks)
    ax.set_xlabel("Years Relative to Retraction (k = t − Retraction Year)", fontsize=10.5)
    ax.set_ylabel("PPML Estimate (Log Citation Ratio)", fontsize=10.5)
    ax.set_title(
        "Pair × Year FE Event-Study Estimates by Retraction Lag",
        fontsize=11.5,
        fontweight="bold",
        pad=10,
    )
    ax.legend(loc="lower left", frameon=True, facecolor="white", edgecolor="#e5e7eb", fontsize=8.5)
    fig.tight_layout()
    fig.savefig(out, dpi=300, bbox_inches="tight")
    plt.close(fig)
    return out
