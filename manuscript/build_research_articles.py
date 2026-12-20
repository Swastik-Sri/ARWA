"""
Build full Research Article Word (.docx) manuscripts from outputs_v3/:
  1. output/manuscript_JOI.docx (Primary: Journal of Informetrics, Elsevier - Numbered [1..15] strictly by first-appearance order)
  2. output/manuscript_QSS.docx (Fallback: Quantitative Science Studies, MIT Press - APA 7th Author-Date)
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, List, Tuple

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

REFS_DB: Dict[str, Dict[str, str]] = {
    "lu2013": {
        "apa": "Lu, S. F., Jin, G. Z., Uzzi, B., & Jones, B. (2013). The retraction penalty: Evidence from the Web of Science. Scientific Reports, 3(1), 3146. https://doi.org/10.1038/srep03146",
        "in_paren": "Lu et al., 2013",
        "narr": "Lu et al. (2013)",
        "narr_author": "Lu et al.",
    },
    "azoulay2017": {
        "apa": "Azoulay, P., Bonatti, A., & Krieger, J. L. (2017). Retractions. Review of Economics and Statistics, 99(5), 889–901.",
        "in_paren": "Azoulay et al., 2017",
        "narr": "Azoulay et al. (2017)",
        "narr_author": "Azoulay et al.",
    },
    "barilan2019": {
        "apa": "Bar-Ilan, J., & Halevi, G. (2019). Post-retraction citations among manuscripts published in Retraction Watch. Scientometrics, 118, 1–15.",
        "in_paren": "Bar-Ilan & Halevi, 2019",
        "narr": "Bar-Ilan and Halevi (2019)",
        "narr_author": "Bar-Ilan and Halevi",
    },
    "silva2006": {
        "apa": "Santos Silva, J. M. C., & Tenreyro, S. (2006). The log of gravity. The Review of Economics and Statistics, 88(4), 641–658. https://doi.org/10.1162/rest.88.4.641",
        "in_paren": "Santos Silva & Tenreyro, 2006",
        "narr": "Santos Silva and Tenreyro (2006)",
        "narr_author": "Santos Silva and Tenreyro",
    },
    "furman2012": {
        "apa": "Furman, J. L., Jensen, K., & Murray, F. (2012). Governing knowledge in the scientific community: Exploring the role of retractions in biomedicine. Research Policy, 41(2), 276–290. https://doi.org/10.1016/j.respol.2011.11.001",
        "in_paren": "Furman et al., 2012",
        "narr": "Furman et al. (2012)",
        "narr_author": "Furman et al.",
    },
    "roth2023": {
        "apa": "Roth, J., Sant’Anna, P. H. C., Bilinski, A., & Poe, J. (2023). What’s trending in difference-in-differences? A synthesis of the recent econometrics literature. Journal of Econometrics, 235(2), 2218–2244. https://doi.org/10.1016/j.jeconom.2023.03.008",
        "in_paren": "Roth et al., 2023",
        "narr": "Roth et al. (2023)",
        "narr_author": "Roth et al.",
    },
    "wing2024": {
        "apa": "Wing, C., Yozwiak, M., Hollingsworth, A. J., & Freedman, S. M. (2024). Designing difference-in-difference studies with staggered treatment adoption: Key concepts and practical guidelines. Annual Review of Public Health, 45(1), 485–505. https://doi.org/10.1146/annurev-publhealth-061022-050825",
        "in_paren": "Wing et al., 2024",
        "narr": "Wing et al. (2024)",
        "narr_author": "Wing et al.",
    },
    "priem2022": {
        "apa": "Priem, J., Piwowar, H., & Orr, R. (2022). OpenAlex: A fully-open index of scholarly works, authors, venues, institutions, and concepts. arXiv preprint. https://doi.org/10.48550/arxiv.2205.01833",
        "in_paren": "Priem et al., 2022",
        "narr": "Priem et al. (2022)",
        "narr_author": "Priem et al.",
    },
    "hamilton2019": {
        "apa": "Hamilton, D. G. (2019). Continued citation of retracted radiation oncology literature—do we have a problem? International Journal of Radiation Oncology, Biology, Physics, 103(5), 1036–1042. https://doi.org/10.1016/j.ijrobp.2018.11.014",
        "in_paren": "Hamilton, 2019",
        "narr": "Hamilton (2019)",
        "narr_author": "Hamilton",
    },
    "hsiao2021": {
        "apa": "Hsiao, T.-K., & Schneider, J. (2021). Continued use of retracted papers: Temporal trends in citations and (lack of) awareness of retractions shown in citation contexts in biomedicine. Quantitative Science Studies, 2(4), 1144–1169. https://doi.org/10.1162/qss_a_00155",
        "in_paren": "Hsiao & Schneider, 2021",
        "narr": "Hsiao and Schneider (2021)",
        "narr_author": "Hsiao and Schneider",
    },
    "fang2012": {
        "apa": "Fang, F. C., Steen, R. G., & Casadevall, A. (2012). Misconduct accounts for the majority of retracted scientific publications. Proceedings of the National Academy of Sciences, 109(42), 17028–17033. https://doi.org/10.1073/pnas.1212247109",
        "in_paren": "Fang et al., 2012",
        "narr": "Fang et al. (2012)",
        "narr_author": "Fang et al.",
    },
    "steen2011": {
        "apa": "Steen, R. G. (2011). Retractions in the scientific literature: Is the incidence of research fraud increasing? Journal of Medical Ethics, 37(4), 249–253. https://doi.org/10.1136/jme.2010.040923",
        "in_paren": "Steen, 2011",
        "narr": "Steen (2011)",
        "narr_author": "Steen",
    },
    "ortega2024": {
        "apa": "Ortega, J. L., & Delgado-Quirós, L. (2024). The indexation of retracted literature in seven principal scholarly databases: A coverage comparison of Dimensions, OpenAlex, PubMed, Scilit, Scopus, The Lens and Web of Science. Scientometrics, 129(7), 3769–3785. https://doi.org/10.1007/s11192-024-05034-y",
        "in_paren": "Ortega & Delgado-Quirós, 2024",
        "narr": "Ortega and Delgado-Quirós (2024)",
        "narr_author": "Ortega and Delgado-Quirós",
    },
    "culbert2025": {
        "apa": "Culbert, J. H., Hobert, A., Jahn, N., Haupka, N., Schmidt, M., Donner, P., & Mayr, P. (2025). Reference coverage analysis of OpenAlex compared to Web of Science and Scopus. Scientometrics, 130(4), 2475–2492. https://doi.org/10.1007/s11192-025-05293-3",
        "in_paren": "Culbert et al., 2025",
        "narr": "Culbert et al. (2025)",
        "narr_author": "Culbert et al.",
    },
    "correia2020": {
        "apa": "Correia, S., Guimarães, P., & Zylkin, T. (2020). Fast Poisson estimation with high-dimensional fixed effects. The Stata Journal, 20(1), 95–115. https://doi.org/10.1177/1536867x20909691",
        "in_paren": "Correia et al., 2020",
        "narr": "Correia et al. (2020)",
        "narr_author": "Correia et al.",
    },
}


def _format_num_list(nums: List[int]) -> str:
    """Format sorted list of citation numbers using ranges for >=3 consecutive."""
    nums = sorted(set(nums))
    parts: List[str] = []
    start = prev = nums[0]
    for n in nums[1:] + [None]:
        if n == prev + 1:
            prev = n
            continue
        if prev - start >= 2:
            parts.append(f"{start}–{prev}")
        elif prev == start + 1:
            parts.append(f"{start}, {prev}")
        else:
            parts.append(str(start))
        if n is not None:
            start = prev = n
    return "[" + ", ".join(parts) + "]"


class CitationTracker:
    """Track first-appearance citation order top-to-bottom and render JOI vs QSS."""

    def __init__(self, numbered: bool) -> None:
        self.numbered = numbered
        self.order: List[str] = []
        self.key_to_num: Dict[str, int] = {}

    def _register(self, key: str) -> int:
        if key not in self.key_to_num:
            self.order.append(key)
            self.key_to_num[key] = len(self.order)
        return self.key_to_num[key]

    def paren(self, *keys: str) -> str:
        nums = [self._register(k) for k in keys]
        if self.numbered:
            return _format_num_list(nums)
        return "(" + "; ".join(REFS_DB[k]["in_paren"] for k in keys) + ")"

    def narr(self, key: str) -> str:
        num = self._register(key)
        if self.numbered:
            return f"{REFS_DB[key]['narr_author']} [{num}]"
        return REFS_DB[key]["narr"]

    def semi_ref(self, key: str) -> str:
        """For inside a parenthetical note like (Crossref ...; Priem et al., 2022) or [8]."""
        num = self._register(key)
        if self.numbered:
            return f"[{num}]"
        return REFS_DB[key]["in_paren"]

    def render_references(self) -> List[str]:
        if self.numbered:
            return [f"[{i + 1}] {REFS_DB[k]['apa']}" for i, k in enumerate(self.order)]
        # Alphabetical APA 7th for QSS
        keys_alpha = sorted(REFS_DB.keys(), key=lambda k: REFS_DB[k]["apa"])
        return [REFS_DB[k]["apa"] for k in keys_alpha]


def _set_cell_border(cell, **kwargs) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for edge in ("top", "left", "bottom", "right"):
        edge_data = kwargs.get(edge)
        if edge_data:
            tag = f"w:{edge}"
            element = tcBorders.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                tcBorders.append(element)
            for key in ("val", "sz", "space", "color"):
                if key in edge_data:
                    element.set(qn(f"w:{key}"), str(edge_data[key]))


def _format_table(df: pd.DataFrame, kind: str) -> pd.DataFrame:
    if kind == "t1":
        out = df.rename(
            columns={
                "Group": "Group",
                "Period": "Period",
                "N_Papers": "N papers",
                "N_Paper_Years": "N paper-years",
                "Mean_Citations": "Mean",
                "SD_Citations": "SD",
                "Median_Citations": "Median",
                "Zero_Share": "Zero share",
            }
        ).copy()
        out["Median"] = out["Median"].apply(
            lambda v: f"{v:.0f}" if pd.notna(v) and float(v).is_integer() else f"{v:.1f}"
        )
        return out
    if kind == "t2":
        term_labels = {
            "post_treated": "Post × Retracted",
            "post_treated_misconduct": "Post × Retracted × Misconduct",
            "post_treated_biomed": "Post × Retracted × Biomedical",
            "post_treated_slow": "Post × Retracted × Slow lag",
        }
        rows = []
        for _, r in df.iterrows():
            term_code = r["Term"]
            is_interaction = term_code != "post_treated"
            rows.append(
                {
                    "Model": str(r["Model"]).replace(" x ", " × ").replace("<=", "≤"),
                    "Term": term_labels.get(term_code, term_code),
                    "Beta (SE)": f"{r['Beta']:.3f} ({r['SE']:.3f})",
                    "p-value": "<0.001" if r["P_value"] < 0.001 else f"{r['P_value']:.3f}",
                    "IRR [95% CI]": f"{r['IRR']:.3f} [{r['IRR_CI_Low']:.3f}, {r['IRR_CI_High']:.3f}]",
                    "% change": "—" if is_interaction else f"{r['Pct_Change']:.1f}%",
                    "N obs": int(r["N_Obs"]),
                }
            )
        return pd.DataFrame(rows)
    if kind == "t3":
        rows = []
        for _, r in df.iterrows():
            k = int(r["rel_time"])
            if k == -1:
                rows.append(
                    {
                        "k": k,
                        "Beta (SE)": "0.000 (—)",
                        "p-value": "—",
                        "IRR [95% CI]": "1.000 [—]",
                        "N obs": int(r["N_Obs"]),
                    }
                )
            else:
                p_str = "<0.001" if r["P_value"] < 0.001 else f"{r['P_value']:.3f}"
                rows.append(
                    {
                        "k": k,
                        "Beta (SE)": f"{r['Beta']:.3f} ({r['SE']:.3f})",
                        "p-value": p_str,
                        "IRR [95% CI]": f"{r['IRR']:.3f} [{r['IRR_CI_Low']:.3f}, {r['IRR_CI_High']:.3f}]",
                        "N obs": int(r["N_Obs"]),
                    }
                )
        return pd.DataFrame(rows)
    return df.copy()


def add_manuscript_table(doc: Document, df: pd.DataFrame, caption: str) -> None:
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(12)
    p_cap.paragraph_format.space_after = Pt(4)
    p_cap.paragraph_format.line_spacing = 1.15
    run_cap = p_cap.add_run(caption)
    run_cap.bold = True
    run_cap.font.name = "Times New Roman"
    run_cap.font.size = Pt(10.5)

    table = doc.add_table(rows=1 + len(df), cols=len(df.columns))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    no_border = {"val": "none", "sz": "0", "space": "0", "color": "auto"}
    top_rule = {"val": "single", "sz": "12", "space": "0", "color": "000000"}
    mid_rule = {"val": "single", "sz": "6", "space": "0", "color": "000000"}
    bot_rule = {"val": "single", "sz": "12", "space": "0", "color": "000000"}

    hdr_cells = table.rows[0].cells
    for j, col in enumerate(df.columns):
        cell = hdr_cells[j]
        _set_cell_border(cell, top=top_rule, bottom=mid_rule, left=no_border, right=no_border)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(str(col))
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(9.0)

    n_rows = len(df)
    for i, row in df.iterrows():
        cells = table.rows[i + 1].cells
        is_last = i == n_rows - 1
        for j, val in enumerate(row):
            cell = cells[j]
            _set_cell_border(
                cell,
                top=no_border,
                bottom=bot_rule if is_last else no_border,
                left=no_border,
                right=no_border,
            )
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.0
            if isinstance(val, float):
                txt = f"{val:.3f}" if pd.notna(val) else "—"
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif isinstance(val, int):
                txt = f"{val:,}"
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                txt = str(val)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(txt)
            r.font.name = "Times New Roman"
            r.font.size = Pt(9.0)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(6)


def add_heading_black(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.color.rgb = RGBColor(0, 0, 0)


def build_research_article(target: str, outputs_dir: Path, out_path: Path) -> Path:
    t1 = pd.read_csv(outputs_dir / "table1_summary_stats.csv")
    t2 = pd.read_csv(outputs_dir / "table2_ppml_did.csv")
    t3 = pd.read_csv(outputs_dir / "table3_event_study_coefs.csv")
    t4 = pd.read_csv(Path("output") / "table4_placebo_robustness.csv")
    pairs = pd.read_csv(outputs_dir / "matched_pairs_metadata.csv")
    summary_txt = (outputs_dir / "console_summary.txt").read_text(encoding="utf-8")

    m_wald = re.search(
        r"Pre-trend Wald chi2\((\d+)\):\s*([0-9.eE+-]+)\s*\(p\s*=\s*([0-9.eE+-]+)\)",
        summary_txt,
    )
    pre_df = m_wald.group(1) if m_wald else "2"
    pre_chi2 = f"{float(m_wald.group(2)):.2f}" if m_wald else "N/A"
    pre_p = f"{float(m_wald.group(3)):.3f}" if m_wald else "N/A"

    t_pre = pairs["treated_pre_cites"].to_numpy(dtype=float)
    c_pre = pairs["control_pre_cites"].to_numpy(dtype=float)
    pooled_sd = np.sqrt(0.5 * (np.var(t_pre, ddof=1) + np.var(c_pre, ddof=1)))
    smd_pre = (np.mean(t_pre) - np.mean(c_pre)) / pooled_sd if pooled_sd > 0 else 0.0
    misconduct_pct = (pairs["reason_group"] == "Misconduct/Fraud").mean() * 100.0
    biomed_pct = (pairs["subject_group"] == "Biomedical/Health").mean() * 100.0
    slow_pct = (pairs["ret_lag"] > 2).mean() * 100.0

    n_pairs = f"{pairs['pair_id'].nunique():,}"
    n_obs_total = int(t1["N_Paper_Years"].iloc[0]) + int(t1["N_Paper_Years"].iloc[3])

    twfe_row = t2.iloc[0]
    py_row = t2.iloc[1]
    het_int = t2.iloc[3]
    bio_int = t2.iloc[5]
    lag_base = t2.iloc[6]
    lag_int = t2.iloc[7]
    lag_ov = t2.iloc[8]
    lag_km1 = t2.iloc[9]
    nok0_row = t2.iloc[10]
    slow_combined_pct = (1.0 - float(np.exp(lag_base["Beta"] + lag_int["Beta"]))) * 100.0

    p_twfe = t4.iloc[0]
    p_py = t4.iloc[1]

    pct_k0 = (1.0 - float(t3.loc[t3["rel_time"] == 0, "IRR"].values[0])) * 100.0
    pct_k5 = (1.0 - float(t3.loc[t3["rel_time"] == 5, "IRR"].values[0])) * 100.0

    is_numbered = target == "JOI"
    ct = CitationTracker(numbered=is_numbered)

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(1.0)
        sec.bottom_margin = Inches(1.0)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)

    # Title
    title_p = doc.add_paragraph()
    title_p.paragraph_format.line_spacing = 1.5
    t_run = title_p.add_run(
        "Post-retraction citation dynamics and retraction-lag heterogeneity in OpenAlex: "
        "A Poisson pseudo-maximum likelihood event-study analysis"
    )
    t_run.bold = True
    t_run.font.name = "Times New Roman"
    t_run.font.size = Pt(14)

    auth_p = doc.add_paragraph()
    auth_p.paragraph_format.line_spacing = 1.5
    auth_p.add_run(
        "Swastik Srivastava\n"
        "Department of Electrical Engineering, Dayalbagh Educational Institute, Agra, India\n"
        "Corresponding author: srivastavaswastik90@gmail.com | ORCID: https://orcid.org/0009-0005-8832-0280"
    )

    # Abstract
    add_heading_black(doc, "Abstract", level=1)
    abstract_text = (
        f"Retracted articles continue to accumulate citations after formal retraction, yet estimating the "
        f"retraction penalty is complicated by zero-inflated citation counts, selection into retraction, and "
        f"staggered retraction timing. Linking Crossref Retraction Watch records (December 8, 2026 snapshot) "
        f"to longitudinal citation histories in OpenAlex across the full eligible 2012–2018 publication universe "
        f"(retracted 2015–2020), we construct a trajectory- and caliper-matched panel of {n_pairs} retracted "
        f"articles and {n_pairs} randomly sampled non-retracted controls within the same journal and publication "
        f"year (SMD = {smd_pre:.3f}). Using pair-by-year fixed effects Poisson Pseudo-Maximum Likelihood (PPML) "
        f"models with pair-clustered standard errors, we estimate an overall post-retraction citation reduction of "
        f"{abs(py_row['Pct_Change']):.1f}% (β = {py_row['Beta']:.3f}, SE = {py_row['SE']:.3f}, p < 0.001; "
        f"IRR = {py_row['IRR']:.3f}; TWFE: {abs(twfe_row['Pct_Change']):.1f}%). Pre-retraction trends are flat "
        f"(Wald χ²({pre_df}) = {pre_chi2}, p = {pre_p}), and a two-year-shifted placebo test is null at the 5% "
        f"level (p = {p_py['p-value']:.3f}). Citations decline monotonically from {pct_k0:.1f}% in the retraction "
        f"year to {pct_k5:.1f}% five years post-retraction. Crucially, fast retractions (lag = 2 years) incur a "
        f"{abs(lag_base['Pct_Change']):.1f}% penalty, whereas slow retractions (> 2 years) experience a "
        f"significantly smaller {slow_combined_pct:.1f}% decline (interaction β = +{lag_int['Beta']:.3f}, p < 0.001), "
        f"a gap robust to restricting to overlapping 2013–2017 cohorts with a retraction-year trend (p = {lag_ov['P_value']:.3f}) "
        f"and to anchoring the pre-period at k = −1 (p = {lag_km1['P_value']:.3f})."
    )
    assert len(abstract_text.split()) <= 250
    doc.add_paragraph(abstract_text)

    kw = doc.add_paragraph()
    kw_r = kw.add_run("Keywords:")
    kw_r.bold = True
    kw.add_run(" Retractions; Retraction lag; Citation analysis; PPML; Event study; OpenAlex")

    # 1. Introduction (citations registered strictly in reading order!)
    add_heading_black(doc, "1. Introduction", level=1)
    doc.add_paragraph(
        f"Formal retraction is the primary mechanism for correcting the scientific record when published "
        f"findings are invalidated by honest error or research misconduct "
        f"{ct.paren('lu2013', 'azoulay2017', 'barilan2019')}. However, empirical assessment of the "
        f"post-retraction citation penalty faces three methodological challenges: annual citation counts are "
        f"non-negative integers with substantial zero mass, which biases log-linear OLS regressions under "
        f"heteroskedasticity {ct.paren('silva2006')}; retracted articles differ systematically from typical "
        f"publications in venue prestige and pre-retraction visibility {ct.paren('azoulay2017', 'furman2012')}; "
        f"and staggered retraction dates require specifications that avoid cohort-confounding "
        f"{ct.paren('roth2023', 'wing2024')}."
    )
    doc.add_paragraph(
        f"Unlike prior studies relying on proprietary Web of Science or Microsoft Academic Graph data "
        f"{ct.paren('lu2013', 'azoulay2017')}, this analysis is fully reproducible using open data (Crossref "
        f"Retraction Watch and OpenAlex; {ct.semi_ref('priem2022')}) and open code across the full eligible "
        f"universe rather than a convenience subsample, while revealing how retraction lag shapes post-retraction "
        f"citation persistence."
    )

    add_heading_black(doc, "1.1 Contribution", level=2)
    doc.add_paragraph(
        f"Relative to foundational studies by {ct.narr('lu2013')}, {ct.narr('azoulay2017')}, and "
        f"{ct.narr('barilan2019')}, this article makes two distinct contributions. First, unlike prior work "
        f"relying on proprietary Web of Science or Microsoft Academic Graph licenses, we provide a fully "
        f"reproducible, open-data benchmark linking Crossref Retraction Watch to OpenAlex "
        f"{ct.paren('priem2022')} across the entire eligible 2012–2018 publication universe, paired with "
        f"trajectory-matched high-dimensional fixed-effects PPML estimation. Second, while prior studies track "
        f"retraction lag primarily to explain pre-retraction or unflagged citations "
        f"{ct.paren('hamilton2019', 'hsiao2021')}, to our knowledge none of the cited studies has isolated causal "
        f"heterogeneity in the post-retraction citation penalty between fast (lag = 2 years) and slow (> 2 years) "
        f"retractions."
    )

    # 2. Related work
    add_heading_black(doc, "2. Related work", level=1)
    doc.add_paragraph(
        f"Early empirical studies documented sharp citation declines following retraction, though post-retraction "
        f"citations persist for years {ct.paren('lu2013', 'azoulay2017', 'barilan2019')}. {ct.narr('lu2013')} showed "
        f"that retractions reduce citations by roughly 60–70% in Web of Science, while {ct.narr('azoulay2017')} "
        f"demonstrated spillover penalties to collaborators and prior works, with milder penalties when authors "
        f"self-report errors. Subsequent work using Retraction Watch highlighted variation by retraction reason "
        f"and discipline {ct.paren('barilan2019', 'fang2012', 'steen2011')}, as well as unflagged post-retraction "
        f"citations {ct.paren('hamilton2019', 'hsiao2021')}. Recent bibliometric evaluations have benchmarked "
        f"OpenAlex's coverage of retracted literature and reference links against Web of Science and Scopus "
        f"{ct.paren('ortega2024', 'culbert2025')}. Methodologically, {ct.narr('silva2006')} established that PPML "
        f"avoids log-transformation bias in count data, {ct.narr('correia2020')} enabled fast high-dimensional "
        f"fixed-effects PPML estimation, and recent econometrics literature has highlighted pitfalls in staggered "
        f"two-way fixed effects designs {ct.paren('roth2023', 'wing2024')}."
    )

    # 3. Data and methods
    add_heading_black(doc, "3. Data and methods", level=1)
    doc.add_paragraph(
        f"We use the Crossref Retraction Watch snapshot downloaded on December 8, 2026, linked to longitudinal "
        f"annual citation counts (counts_by_year) from OpenAlex {ct.paren('priem2022')}. To ensure at least two "
        f"pre-retraction years and up to five post-retraction years through 2025, we include the full eligible "
        f"universe of research articles published between 2012 and 2018 and retracted between 2015 and 2020 "
        f"(with retraction year > publication year + 1; N = 3,346 eligible retracted articles). From each "
        f"(journal, publication year) cell (2,076 cells), we randomly sample up to 25 non-retracted articles in "
        f"OpenAlex (taking all available candidates when a cell contains fewer than 25; excluding all DOIs present "
        f"in Retraction Watch) and match each retracted article 1:1 without replacement by minimizing the "
        f"year-by-year L1 trajectory distance across pre-retraction years within a cumulative caliper of "
        f"max(3, 0.5 × pre-retraction citations). This yields {n_pairs} matched pairs ({n_obs_total:,} paper-year "
        f"observations). Of the 351 excluded articles, 42 lack an OpenAlex record, 1 lacks a journal source ID, "
        f"and 308 lack a within-caliper control among the sampled pool; excluded articles with OpenAlex data have "
        f"higher pre-retraction citations (mean 24.36, median 7) than matched articles (mean 9.35, median 4), "
        f"reflecting high-citation outliers."
    )
    doc.add_paragraph(
        f"Cumulative pre-retraction citations at matching are closely balanced: treated mean = {np.mean(t_pre):.2f} "
        f"(SD = {np.std(t_pre, ddof=1):.2f}) vs. control mean = {np.mean(c_pre):.2f} (SD = {np.std(c_pre, ddof=1):.2f}), "
        f"with a standardized mean difference of {smd_pre:.3f}. We restrict the panel strictly to event years "
        f"k ∈ [−3, +5] (dropping observations outside this window rather than binning endpoints). Because OpenAlex "
        f"counts_by_year reports aggregate annual citations, counts include author self-citations and any citations "
        f"from retraction notices; we test sensitivity to partial-year exposure by re-estimating models after "
        f"dropping k = 0. We classify Retraction Watch Reason strings into Misconduct/Fraud ({misconduct_pct:.1f}% "
        f"of pairs; falsification, fabrication, plagiarism, duplication, manipulation, compromised peer review, "
        f"or ethical violations) versus Error/Other ({100.0 - misconduct_pct:.1f}%), Subject strings into "
        f"Biomedical/Health ({biomed_pct:.1f}%) versus Other Sciences ({100.0 - biomed_pct:.1f}%), and retraction "
        f"lag into Fast (lag = 2 years, as lags of 0–1 are excluded by design; {100.0 - slow_pct:.1f}%) versus "
        f"Slow (> 2 years; {slow_pct:.1f}%)."
    )
    doc.add_paragraph(
        f"We estimate high-dimensional fixed effects PPML models in Python 3.11 using pyfixest (fepois), "
        f"which implements iteratively reweighted least squares with alternating projections "
        f"{ct.paren('silva2006', 'correia2020')} and drops separated all-zero fixed-effect groups (14,043 rows "
        f"in Pair × Year FE; 5,099 in TWFE). Our primary specification absorbs paper fixed effects (α_i) and "
        f"matched-pair-by-year fixed effects (δ_{{p(i),t}}):"
    )
    eq = doc.add_paragraph()
    eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
    eq.add_run("E[Y_it | α_i, δ_{p(i),t}, D_i] = exp( α_i + δ_{p(i),t} + Σ_{k ≠ -1} β_k · 1[t − R_i = k] · D_i )")
    doc.add_paragraph(
        "where Y_it is the citation count of paper i in year t, R_i is the retraction year of the matched pair, "
        "and D_i ∈ {0, 1} indicates retraction status. Standard errors are clustered at the matched-pair level (CRV1)."
    )

    # 4. Results
    add_heading_black(doc, "4. Results", level=1)
    doc.add_paragraph(
        f"Table 1 summarizes annual citation distributions for retracted and matched control papers. Pre-retraction "
        f"annual citation means are closely aligned (3.542 vs. 3.128; median 1 in both groups); post-retraction, "
        f"treated citations fall to 2.197 while controls rise to 4.140. Fig. 1 plots the Pair × Year FE event-study "
        f"estimates β_k relative to k = −1. With year-by-year trajectory matching, pre-retraction leads are "
        f"virtually zero (k = −3: β = 0.017, p = 0.657; k = −2: β = 0.019, p = 0.447; joint Wald χ²({pre_df}) = "
        f"{pre_chi2}, p = {pre_p}), followed by an immediate, monotonic decline after retraction."
    )

    add_manuscript_table(doc, _format_table(t1, "t1"), "Table 1  Summary statistics: retracted vs. matched control papers")

    fig_path = outputs_dir / "figure1_event_study.png"
    if fig_path.exists():
        p_fig = doc.add_paragraph()
        p_fig.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_fig.add_run().add_picture(str(fig_path), width=Inches(5.8))
        p_fcap = doc.add_paragraph()
        p_fcap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_fcap = p_fcap.add_run("Fig. 1  Pair × Year FE event-study PPML estimates of post-retraction citation dynamics (95% CI)")
        r_fcap.italic = True
        r_fcap.font.size = Pt(10.5)

    doc.add_paragraph(
        f"Table 2 reports static PPML estimates. Baseline TWFE yields a {abs(twfe_row['Pct_Change']):.1f}% "
        f"reduction (β = {twfe_row['Beta']:.3f}, SE = {twfe_row['SE']:.3f}), whereas Pair × Year FE yields a "
        f"{abs(py_row['Pct_Change']):.1f}% reduction (β = {py_row['Beta']:.3f}, SE = {py_row['SE']:.3f}). This "
        f"11.3-percentage-point difference arises because TWFE pools calendar-year shocks across staggered "
        f"cohorts and retains pairs where one member has zero citations in a given year, whereas Pair × Year FE "
        f"compares each retracted paper strictly to its matched control in the same year and drops separated "
        f"all-zero pair-years (N = {int(py_row['N_Obs']):,} vs. {int(twfe_row['N_Obs']):,}). Dropping the "
        f"partial-year retraction period (k = 0) sharpens the Pair × Year FE penalty to "
        f"{abs(nok0_row['Pct_Change']):.1f}% (β = {nok0_row['Beta']:.3f}, SE = {nok0_row['SE']:.3f})."
    )
    doc.add_paragraph(
        f"In heterogeneity analyses across the full universe under Pair × Year FE (Table 2, Models 3–5), neither "
        f"Misconduct/Fraud vs. Error/Other (β = {het_int['Beta']:.3f}, p = {het_int['P_value']:.3f}) nor "
        f"Biomedical/Health vs. Other Sciences (β = {bio_int['Beta']:.3f}, p = {bio_int['P_value']:.3f}) differs "
        f"significantly, confirming that these null differences are not underpowered sample artifacts. By contrast, "
        f"retraction lag strongly moderates the penalty: fast retractions (lag = 2 years) suffer a "
        f"{abs(lag_base['Pct_Change']):.1f}% decline (β = {lag_base['Beta']:.3f}, p < 0.001), whereas slow retractions "
        f"(> 2 years) incur a {slow_combined_pct:.1f}% reduction (interaction β = +{lag_int['Beta']:.3f}, "
        f"SE = {lag_int['SE']:.3f}, p < 0.001). Because boundary cohorts (2012, 2018) mechanically correlate with "
        f"lag, Model 5b restricts the sample to overlapping 2013–2017 publication cohorts and adds a linear "
        f"Post × Retracted × (Retraction Year − 2015) trend; the slow-lag attenuation remains positive and "
        f"significant (β = +{lag_ov['Beta']:.3f}, SE = {lag_ov['SE']:.3f}, p = {lag_ov['P_value']:.3f}). Fig. 2 "
        f"plots the dynamic event-study curves separately by lag. While the slow-lag group exhibits flat "
        f"pre-trends (Wald p = 0.105), the fast-lag group (lag = 2 years) lacks k = −3 by construction and "
        f"shows a positive estimate at k = −2, reflecting partial publication-year exposure with small baseline "
        f"counts; crucially, the fast-lag curve sits 0.30–0.43 log points below the slow-lag curve across all "
        f"post-retraction years k ∈ [+1, +5]. Re-estimating the lag interaction with the pre-period restricted "
        f"strictly to k = −1 (Model 5c) confirms that the slow-lag attenuation is robust "
        f"(β = +{lag_km1['Beta']:.3f}, SE = {lag_km1['SE']:.3f}, p = {lag_km1['P_value']:.3f}). Full "
        f"event-study coefficients are reported in Table 3, declining monotonically from {pct_k0:.1f}% at k = 0 "
        f"to {pct_k5:.1f}% at k = +5."
    )

    add_manuscript_table(doc, _format_table(t2, "t2"), "Table 2  Static PPML difference-in-differences, heterogeneity, and sensitivity estimates")
    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_before = Pt(0)
    p_note.paragraph_format.space_after = Pt(6)
    r_note = p_note.add_run(
        f"Note: Interaction rows report marginal log-point differences (— in % change); the combined effect "
        f"for slow retractions (> 2 years) is β = {lag_base['Beta'] + lag_int['Beta']:.3f} "
        f"(IRR = {np.exp(lag_base['Beta'] + lag_int['Beta']):.3f}, −{slow_combined_pct:.1f}%)."
    )
    r_note.italic = True
    r_note.font.size = Pt(9.5)

    fig2_path = outputs_dir / "figure2_lag_event_study.png"
    if fig2_path.exists():
        p_fig2 = doc.add_paragraph()
        p_fig2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_fig2.add_run().add_picture(str(fig2_path), width=Inches(5.8))
        p_f2cap = doc.add_paragraph()
        p_f2cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f2cap = p_f2cap.add_run("Fig. 2  Pair × Year FE event-study estimates by retraction lag (Fast = 2 yrs vs. Slow > 2 yrs)")
        r_f2cap.italic = True
        r_f2cap.font.size = Pt(10.5)

    add_manuscript_table(doc, _format_table(t3, "t3"), "Table 3  Dynamic Pair × Year FE event-study PPML coefficients (reference: k = −1)")

    # 4.1 Robustness
    add_heading_black(doc, "4.1 Robustness: Placebo falsification test", level=2)
    doc.add_paragraph(
        f"As a falsification check, we assign each matched pair a placebo retraction year shifted two years "
        f"earlier (R_i^placebo = R_i − 2) and restrict the sample strictly to pre-actual-retraction years "
        f"(t < R_i). Table 4 reports the resulting PPML estimates: both TWFE (β = {p_twfe['Beta']:.3f}, "
        f"SE = {p_twfe['SE']:.3f}, p = {p_twfe['p-value']:.3f}, N = {int(p_twfe['N obs']):,}) and Pair × Year FE "
        f"(β = {p_py['Beta']:.3f}, SE = {p_py['SE']:.3f}, p = {p_py['p-value']:.3f}, N = {int(p_py['N obs']):,}) "
        f"are statistically indistinguishable from zero at the 5% level, and the Pair × Year placebo coefficient "
        f"is more than 11 times smaller in magnitude than the actual post-retraction estimate."
    )
    add_manuscript_table(doc, t4, "Table 4  Placebo falsification test (fake retraction year = R_i − 2, t < R_i)")

    # 5. Discussion
    add_heading_black(doc, "5. Discussion", level=1)
    doc.add_paragraph(
        f"Our full-universe PPML estimates confirm that retraction triggers a large, progressively deepening "
        f"citation penalty (−{abs(py_row['Pct_Change']):.1f}% overall; −{pct_k5:.1f}% by year +5), aligning "
        f"broadly with earlier proprietary-database findings {ct.paren('lu2013', 'azoulay2017')}. Importantly, "
        f"expanding from a subsample to the full eligible universe establishes that the null differences by "
        f"retraction reason (Misconduct/Fraud vs. Error/Other, p = {het_int['P_value']:.3f}) and broad discipline "
        f"(Biomedical/Health vs. Other Sciences, p = {bio_int['P_value']:.3f}) are not artifacts of low "
        f"statistical power. Once an article is matched within its journal-year cell and compared dynamically "
        f"against a trajectory-matched peer, formal retraction sends a relatively uniform negative signal across "
        f"broad scientific domains."
    )
    doc.add_paragraph(
        f"The central substantive finding of this study is the pronounced asymmetry by retraction lag: articles "
        f"retracted within two years of publication suffer a {abs(lag_base['Pct_Change']):.1f}% citation drop, "
        f"compared with a {slow_combined_pct:.1f}% drop for articles retracted after more than two years. Three "
        f"mechanisms may explain why faster editorial action produces a sharper citation penalty. First, "
        f"high-profile or egregious errors detected shortly after publication often attract rapid post-publication "
        f"peer review and clearer editorial notices, generating stronger field awareness before the paper's claims "
        f"diffuse. Second, when a flawed paper remains unflagged for three or more years, its findings become "
        f"entrenched in downstream citation networks and secondary literature, sustaining routine or unaware "
        f"citations even after retraction {ct.paren('hamilton2019', 'hsiao2021')}. Third, fast retractions "
        f"intercept papers closer to their initial citation ramp-up, preventing cumulative advantage from taking hold."
    )
    add_heading_black(doc, "5.1 Alternative explanations and limitations", level=2)
    doc.add_paragraph(
        f"Several alternative explanations and limitations warrant explicit consideration. First, retraction lag "
        f"is not randomly assigned: papers retracted quickly may differ systematically from slow retractions in "
        f"ways that persist beyond our 2013–2017 cohort-overlap and retraction-year trend controls (Model 5b)—for "
        f"example, if rapid retractions involve more obvious methodological flaws, active whistleblower scrutiny, "
        f"or author-initiated self-retractions {ct.paren('azoulay2017')}. Second, our caliper-matching design excludes "
        f"351 articles (mostly high-citation outliers with mean pre-retraction citations of 24.36 vs. 9.35 matched), "
        f"so estimates apply to the matched majority rather than extreme citation superstars. Third, OpenAlex "
        f"counts_by_year aggregates all citing works—including author self-citations and citations from retraction "
        f"notices—and exhibits coverage differences relative to Web of Science and Scopus "
        f"{ct.paren('ortega2024', 'culbert2025')}."
    )

    # 6. Conclusions
    add_heading_black(doc, "6. Conclusions", level=1)
    doc.add_paragraph(
        f"Linking Crossref Retraction Watch to OpenAlex across the full eligible 2012–2018 universe, we show "
        f"that trajectory-matched Pair × Year FE PPML models eliminate pre-trend imbalances (Wald p = {pre_p}) "
        f"and pass placebo falsification checks (p = {p_py['p-value']:.3f}). Retraction reduces annual citations "
        f"by {abs(py_row['Pct_Change']):.1f}% overall ({abs(nok0_row['Pct_Change']):.1f}% excluding the partial "
        f"retraction year) and {pct_k5:.1f}% five years post-retraction, with significantly steeper penalties for "
        f"fast retractions ({abs(lag_base['Pct_Change']):.1f}%) than slow retractions ({slow_combined_pct:.1f}%). "
        f"Timely editorial intervention is therefore critical not only to correct the scholarly record, but also "
        f"to prevent unreliable findings from becoming entrenched in citation networks."
    )

    # Acknowledgments & Declarations
    add_heading_black(doc, "Acknowledgments", level=1)
    doc.add_paragraph("None.")

    if target == "JOI":
        add_heading_black(doc, "CRediT authorship contribution statement", level=1)
        doc.add_paragraph(
            "Swastik Srivastava: Conceptualization, Methodology, Software, Formal analysis, Data curation, "
            "Writing – original draft, Writing – review & editing."
        )
        add_heading_black(doc, "Declaration of competing interest", level=1)
        doc.add_paragraph(
            "The author declares that they have no known competing financial interests or personal "
            "relationships that could have appeared to influence the work reported in this paper."
        )
        add_heading_black(doc, "Ethics approval", level=1)
        doc.add_paragraph(
            "Not applicable; this study uses publicly available, observational bibliometric metadata."
        )
        add_heading_black(doc, "Data availability", level=1)
        doc.add_paragraph(
            "Retraction Watch data are publicly available via Crossref GitLab, citation histories are "
            "retrieved from the OpenAlex API, and all analysis code is archived at https://github.com/Swastik-Sri/ARWA. "
            "Submission highlights are provided in the accompanying file highlights_JOI.txt."
        )
    else:
        add_heading_black(doc, "Declarations", level=1)
        doc.add_paragraph("Funding: The author did not receive support from any organization for the submitted work.")
        doc.add_paragraph("Competing interests: The author has no competing interests to declare.")
        doc.add_paragraph("Ethics approval: Not applicable; this study uses publicly available, observational bibliometric metadata.")
        doc.add_paragraph("Author contributions: Swastik Srivastava conceived the study, performed the data analysis, and wrote the manuscript.")
        doc.add_paragraph(
            "Data and code availability: Retraction Watch data are publicly available via Crossref GitLab, "
            "citation histories are retrieved from the OpenAlex API, and all analysis code is publicly archived at "
            "https://github.com/Swastik-Sri/ARWA."
        )

    # References (strictly matching first-appearance order for JOI, alphabetical for QSS)
    add_heading_black(doc, "References", level=1)
    for r in ct.render_references():
        p = doc.add_paragraph(r)
        p.paragraph_format.space_after = Pt(3)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return out_path


def main() -> None:
    outputs_dir = Path("outputs_v3")
    for target, fname in (
        ("JOI", "output/manuscript_JOI.docx"),
        ("QSS", "output/manuscript_QSS.docx"),
    ):
        p = build_research_article(target, outputs_dir, Path(fname))
        print(f"Generated: {p}")


if __name__ == "__main__":
    main()
