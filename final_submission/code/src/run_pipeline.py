"""
End-to-end CLI / library runner for the Retraction Watch + OpenAlex PPML pipeline.
"""

from __future__ import annotations

import argparse
import os
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple

import pandas as pd

from src.data_pipeline import (
    OpenAlexClient,
    build_matched_panel,
    download_retraction_watch,
    load_and_filter_retraction_watch,
)
from src.plotting import plot_event_study
from src.ppml_analysis import (
    compute_summary_stats,
    run_event_study_ppml,
    run_static_ppml,
)


def run_analysis_from_panel(
    panel_df: pd.DataFrame,
    matched_pairs_df: pd.DataFrame,
    out_dir: str | Path,
) -> Dict[str, Path]:
    """Run all PPML regressions, generate Figure 1, write CSVs, and zip outputs."""
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)

    summary_df = compute_summary_stats(panel_df)
    static_df = run_static_ppml(panel_df)
    es_df, wald_stats = run_event_study_ppml(panel_df, ref_period=-1, fe_spec="paper_id + pair_year")
    es_twfe_df, wald_twfe = run_event_study_ppml(panel_df, ref_period=-1, fe_spec="paper_id + year")

    summary_csv = out / "table1_summary_stats.csv"
    static_csv = out / "table2_ppml_did.csv"
    es_csv = out / "table3_event_study_coefs.csv"
    es_twfe_csv = out / "table3_event_study_twfe.csv"
    pairs_csv = out / "matched_pairs_metadata.csv"
    fig_path = out / "figure1_event_study.png"
    summary_txt = out / "console_summary.txt"
    zip_path = out / "retraction_ppml_outputs.zip"

    summary_df.to_csv(summary_csv, index=False)
    static_df.to_csv(static_csv, index=False)
    es_df.to_csv(es_csv, index=False)
    es_twfe_df.to_csv(es_twfe_csv, index=False)
    matched_pairs_df.to_csv(pairs_csv, index=False)

    n_pairs = int(matched_pairs_df["pair_id"].nunique())
    plot_event_study(es_df, wald_stats, fig_path, n_pairs=n_pairs)

    lines = [
        "=== RETRACTION WATCH + OPENALEX PPML SUMMARY ===",
        f"Matched pairs: {n_pairs:,}",
        f"Total panel observations: {len(panel_df):,}",
        f"Pre-trend Wald chi2({wald_stats['pretrend_df']}): "
        f"{wald_stats['pretrend_chi2']:.4f} (p = {wald_stats['pretrend_p']:.4f})",
        "",
        "--- Table 1: Summary Statistics ---",
        summary_df.to_string(index=False),
        "",
        "--- Table 2: Static PPML DiD & Heterogeneity ---",
        static_df.to_string(index=False),
        "",
        "--- Table 3: Event-Study PPML Coefficients ---",
        es_df.to_string(index=False),
        "",
    ]
    summary_txt.write_text("\n".join(lines), encoding="utf-8")

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for p in (summary_csv, static_csv, es_csv, pairs_csv, fig_path, summary_txt):
            zf.write(p, arcname=p.name)

    return {
        "table1": summary_csv,
        "table2": static_csv,
        "table3": es_csv,
        "pairs": pairs_csv,
        "figure1": fig_path,
        "summary_txt": summary_txt,
        "zip": zip_path,
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Run Retraction Watch + OpenAlex PPML analysis."
    )
    parser.add_argument(
        "--api-key",
        default=os.environ.get("OPENALEX_API_KEY", ""),
        help="OpenAlex API key (or set OPENALEX_API_KEY env var).",
    )
    parser.add_argument("--mailto", default="", help="Optional contact email for OpenAlex.")
    parser.add_argument("--max-papers", type=int, default=0, help="0 = full eligible universe")
    parser.add_argument("--work-dir", default="outputs")
    args = parser.parse_args()

    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)

    print("[1/5] Downloading Crossref Retraction Watch CSV...")
    rw_csv = download_retraction_watch(work_dir / "retraction_watch.csv")

    print("[2/5] Filtering Retraction Watch cohort (pub 2012-2018, ret 2015-2020)...")
    cohort_df, all_retracted_dois = load_and_filter_retraction_watch(
        rw_csv, max_papers=(None if args.max_papers <= 0 else args.max_papers)
    )
    print(f"      Cohort size: {len(cohort_df):,} retracted papers.")

    client = OpenAlexClient(api_key=args.api_key, mailto=args.mailto)
    print("[3/5] Fetching retracted works from OpenAlex...")
    treated_works = client.fetch_works_by_dois(
        cohort_df["doi_norm"].tolist(),
        cache_path=work_dir / "cache_treated_works.json",
    )

    source_year_pairs: List[Tuple[str, int]] = []
    for _, row in cohort_df.iterrows():
        w = treated_works.get(row["doi_norm"])
        if not w:
            continue
        src = ((w.get("primary_location") or {}).get("source") or {}).get("id")
        if src:
            source_year_pairs.append((src, int(row["pub_year"])))

    print(
        f"[4/5] Fetching non-retracted control candidates across "
        f"{len(set(source_year_pairs)):,} (journal, year) cells..."
    )
    control_pool = client.fetch_control_candidates(
        source_year_pairs,
        cache_path=work_dir / "cache_control_pool.json",
    )

    panel_df, matched_pairs_df = build_matched_panel(
        cohort_df, treated_works, control_pool, all_retracted_dois
    )
    print(
        f"      Constructed panel: {len(matched_pairs_df):,} matched pairs, "
        f"{len(panel_df):,} paper-years."
    )

    print("[5/5] Running PPML regressions & generating outputs...")
    artifacts = run_analysis_from_panel(panel_df, matched_pairs_df, work_dir)
    print(artifacts["summary_txt"].read_text(encoding="utf-8"))
    print(f"Done! Zip saved to: {artifacts['zip']}")


if __name__ == "__main__":
    main()
