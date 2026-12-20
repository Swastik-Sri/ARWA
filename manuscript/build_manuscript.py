"""
Populate manuscript_template.tex from empirical CSV outputs produced by Colab/pipeline.
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd


def df_to_latex_table(df: pd.DataFrame, caption: str, label: str) -> str:
    latex_body = df.to_latex(index=False, float_format=lambda x: f"{x:.3f}")
    return (
        "\\begin{table}[htbp]\n"
        "\\centering\n"
        f"\\caption{{{caption}}}\n"
        f"\\label{{{label}}}\n"
        "\\small\n"
        f"{latex_body}\n"
        "\\end{table}"
    )


def build_manuscript(outputs_dir: str | Path, template_path: str | Path, out_tex: str | Path) -> Path:
    out_dir = Path(outputs_dir)
    t1 = pd.read_csv(out_dir / "table1_summary_stats.csv")
    t2 = pd.read_csv(out_dir / "table2_ppml_did.csv")
    t3 = pd.read_csv(out_dir / "table3_event_study_coefs.csv")
    pairs = pd.read_csv(out_dir / "matched_pairs_metadata.csv")
    summary_txt = (out_dir / "console_summary.txt").read_text(encoding="utf-8")

    # Parse Wald test stats from console_summary.txt
    m_wald = re.search(
        r"Pre-trend Wald chi2\((\d+)\):\s*([0-9.eE+-]+)\s*\(p\s*=\s*([0-9.eE+-]+)\)",
        summary_txt,
    )
    pre_df = m_wald.group(1) if m_wald else "N/A"
    pre_chi2 = f"{float(m_wald.group(2)):.2f}" if m_wald else "N/A"
    pre_p = f"{float(m_wald.group(3)):.3f}" if m_wald else "N/A"

    main_row = t2.iloc[0]
    replacements = {
        "{{N_PAIRS}}": f"{pairs['pair_id'].nunique():,}",
        "{{N_OBS}}": f"{int(main_row['N_Obs']):,}",
        "{{MAIN_BETA}}": f"{main_row['Beta']:.3f}",
        "{{MAIN_SE}}": f"{main_row['SE']:.3f}",
        "{{MAIN_P}}": f"{main_row['P_value']:.4f}",
        "{{MAIN_IRR}}": f"{main_row['IRR']:.3f}",
        "{{MAIN_PCT_CHANGE}}": f"{main_row['Pct_Change']:.1f}",
        "{{PRE_DF}}": pre_df,
        "{{PRE_CHI2}}": pre_chi2,
        "{{PRE_P}}": pre_p,
        "{{TABLE1_LATEX}}": df_to_latex_table(
            t1, "Summary Statistics: Retracted vs. Matched Control Papers", "tab:summary"
        ),
        "{{TABLE2_LATEX}}": df_to_latex_table(
            t2, "PPML Difference-in-Differences and Heterogeneity Estimates", "tab:ppml"
        ),
    }

    tex = Path(template_path).read_text(encoding="utf-8")
    for k, v in replacements.items():
        tex = tex.replace(k, v)

    out_path = Path(out_tex)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(tex, encoding="utf-8")
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Build LaTeX manuscript from pipeline outputs.")
    parser.add_argument("--outputs-dir", default="outputs")
    parser.add_argument("--template", default="manuscript/manuscript_template.tex")
    parser.add_argument("--out-tex", default="manuscript/manuscript.tex")
    args = parser.parse_args()
    out = build_manuscript(args.outputs_dir, args.template, args.out_tex)
    print(f"Generated manuscript: {out}")


if __name__ == "__main__":
    main()
