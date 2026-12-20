"""
Build full, referee-proof Research Article Word (.docx) manuscripts from outputs_v4/:
  1. output/manuscript_JOI.docx (Primary: Journal of Informetrics, Elsevier - Numbered [1..20] strictly by first-appearance order)
  2. output/manuscript_QSS.docx (Fallback: Quantitative Science Studies, MIT Press - APA 7th Author-Date)
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Dict, List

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
    "azoulay2015": {
        "apa": "Azoulay, P., Furman, J. L., Krieger, J. L., & Murray, F. E. (2015). Retractions. The Review of Economics and Statistics, 97(5), 1118–1136. https://doi.org/10.1162/REST_a_00469",
        "in_paren": "Azoulay et al., 2015",
        "narr": "Azoulay et al. (2015)",
        "narr_author": "Azoulay et al.",
    },
    "azoulay2017": {
        "apa": "Azoulay, P., Bonatti, A., & Krieger, J. L. (2017). The career effects of scandal: Evidence from scientific retractions. Research Policy, 46(9), 1552–1569. https://doi.org/10.1016/j.respol.2017.07.003",
        "in_paren": "Azoulay et al., 2017",
        "narr": "Azoulay et al. (2017)",
        "narr_author": "Azoulay et al.",
    },
    "barilan2017": {
        "apa": "Bar-Ilan, J., & Halevi, G. (2017). Post retraction citations in context: A case study. Scientometrics, 113(1), 547–565. https://doi.org/10.1007/s11192-017-2242-0",
        "in_paren": "Bar-Ilan & Halevi, 2017",
        "narr": "Bar-Ilan and Halevi (2017)",
        "narr_author": "Bar-Ilan and Halevi",
    },
    "barilan2018": {
        "apa": "Bar-Ilan, J., & Halevi, G. (2018). Temporal characteristics of retracted articles. Scientometrics, 116(3), 1771–1783. https://doi.org/10.1007/s11192-018-2802-y",
        "in_paren": "Bar-Ilan & Halevi, 2018",
        "narr": "Bar-Ilan and Halevi (2018)",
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
    "cabanac2021": {
        "apa": "Cabanac, G., & Labbé, C. (2021). Prevalence of nonsensical algorithmically generated papers in the scientific literature. Journal of the Association for Information Science and Technology, 72(12), 1461–1476. https://doi.org/10.1002/asi.24495",
        "in_paren": "Cabanac & Labbé, 2021",
        "narr": "Cabanac and Labbé (2021)",
        "narr_author": "Cabanac and Labbé",
    },
    "else2021": {
        "apa": "Else, H., & Van Noorden, R. (2021). The fight against fake-paper factories that churn out sham science. Nature, 591(7851), 516–519. https://doi.org/10.1038/d41586-021-00733-5",
        "in_paren": "Else & Van Noorden, 2021",
        "narr": "Else and Van Noorden (2021)",
        "narr_author": "Else and Van Noorden",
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
    "abadie2022": {
        "apa": "Abadie, A., & Spiess, J. (2022). Robust post-matching inference. Journal of the American Statistical Association, 117(538), 983–995. https://doi.org/10.1080/01621459.2020.1840383",
        "in_paren": "Abadie & Spiess, 2022",
        "narr": "Abadie and Spiess (2022)",
        "narr_author": "Abadie and Spiess",
    },
}


def _format_num_list(nums: List[int]) -> str:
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
        num = self._register(key)
        if self.numbered:
            return f"[{num}]"
        return REFS_DB[key]["in_paren"]

    def render_references(self) -> List[str]:
        if self.numbered:
            return [f"[{i + 1}] {REFS_DB[k]['apa']}" for i, k in enumerate(self.order)]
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


def _format_reg_df(df: pd.DataFrame) -> pd.DataFrame:
    prose_map = {
        "Reason Int: pt_r_Fabrication": "Reason Int: Fabrication / Manipulation",
        "Reason Int: pt_r_Other": "Reason Int: Other / Unspecified",
        "Reason Int: pt_r_Paper_Mill": "Reason Int: Paper Mill / Peer Review",
        "Reason Int: pt_r_Plagiarism": "Reason Int: Plagiarism / Duplication",
        "Subject Int: pt_s_Clinical": "Subject Int: Clinical / Health",
        "Subject Int: pt_s_Physical": "Subject Int: Physical / Eng / CS",
        "Subject Int: pt_s_Social": "Subject Int: Social / Humanities",
        "Discrete Lag Int: pt_lag_3": "Discrete Lag Int: lag = 3 yrs",
        "Discrete Lag Int: pt_lag_4": "Discrete Lag Int: lag = 4 yrs",
        "Discrete Lag Int: pt_lag_5": "Discrete Lag Int: lag = 5 yrs",
        "Discrete Lag Int: pt_lag_6": "Discrete Lag Int: lag ≥ 6 yrs",
        "1b. TWFE (Identical Pair x Year sample)": "1b. TWFE (Identical Pair × Year sample)",
        "1c. Journal x Year FE": "1c. Journal × Year FE",
        "1d. Pair x Year FE": "1d. Pair × Year FE",
    }
    rows = []
    for _, r in df.iterrows():
        raw_m = str(r["Model"])
        is_int = "Int:" in raw_m or "(Slow)" in raw_m
        rows.append(
            {
                "Model / Specification": prose_map.get(raw_m, raw_m.replace(" x ", " × ")),
                "Beta (SE)": f"{r['Beta']:.3f} ({r['SE']:.3f})",
                "p-value": "<0.001" if r["p_value"] < 0.001 else f"{r['p_value']:.3f}",
                "IRR [95% CI]": f"{r['IRR']:.3f} [{r['IRR_CI_Low']:.3f}, {r['IRR_CI_High']:.3f}]",
                "% change": "—" if is_int else f"{r['Pct_Change']:.1f}%",
                "N obs": int(r["N_Obs"]),
            }
        )
    return pd.DataFrame(rows)


def build_research_article(target: str, data_dir: Path, out_path: Path) -> Path:
    t1_raw = pd.read_csv(data_dir / "table1_v4.csv")
    decomp = pd.read_csv(data_dir / "table_decomp_v4.csv")
    het_fine = pd.read_csv(data_dir / "table_het_fine_v4.csv")
    lag_rob = pd.read_csv(data_dir / "table_lag_robust_v4.csv")
    outliers = pd.read_csv(data_dir / "table_outlier_v4.csv")
    es_full = pd.read_csv(data_dir / "table3_full_v4.csv")
    es_bal = pd.read_csv(data_dir / "table3_balanced_v4.csv")
    placebo = pd.read_csv(data_dir / "table4_placebo_v4.csv")
    flex_all = pd.read_csv(data_dir / "table_flex_full_coefs_v4.csv")
    pairs = pd.read_csv(data_dir / "matched_pairs_v4.csv")
    audit = json.loads((data_dir / "citing_audit.json").read_text(encoding="utf-8"))

    t1 = t1_raw.rename(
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
    t1["Median"] = t1["Median"].apply(lambda v: f"{v:.0f}")

    # Combined Event Study table (Full vs Balanced lag>=3)
    es_rows = []
    for rf, rb in zip(es_full.itertuples(), es_bal.itertuples()):
        k = int(rf.rel_time)
        if k == -1:
            es_rows.append({"k": k, "Full Beta (SE)": "0.000 (—)", "Full IRR": "1.000", "Bal. Beta (SE)": "0.000 (—)", "Bal. IRR": "1.000"})
        else:
            es_rows.append(
                {
                    "k": k,
                    "Full Beta (SE)": f"{rf.Beta:.3f} ({rf.SE:.3f})",
                    "Full IRR": f"{rf.IRR:.3f}",
                    "Bal. Beta (SE)": f"{rb.Beta:.3f} ({rb.SE:.3f})",
                    "Bal. IRR": f"{rb.IRR:.3f}",
                }
            )
    t3_combined = pd.DataFrame(es_rows)

    py_row = decomp.iloc[3]
    twfe_row = decomp.iloc[0]
    trim_row = outliers.iloc[0]
    pct_k5 = (1.0 - float(es_full.loc[es_full["rel_time"] == 5, "IRR"].values[0])) * 100.0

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
        "Post-retraction citation dynamics and cohort-age confounding in OpenAlex: "
        "A high-dimensional PPML event-study benchmark"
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

    # Abstract (<= 250 words)
    add_heading_black(doc, "Abstract", level=1)
    abstract_text = (
        f"Estimating the causal citation penalty of scientific retractions is complicated by zero-inflated "
        f"citation counts, high-citation outliers, and staggered retraction timing. Linking Crossref Retraction "
        f"Watch records (December 8, 2026 snapshot) to OpenAlex across the 2012–2018 publication universe "
        f"(retracted 2015–2020; N = 3,346 eligible with lag ≥ 2 years), we combine random within-cell sampling "
        f"with targeted cited-by-count range recovery to match 3,174 retracted articles (94.9% coverage) 1:1 "
        f"on pre-retraction citation trajectories (window SMD = 0.045; 54,892 paper-years). Using Pair × Year "
        f"fixed effects Poisson Pseudo-Maximum Likelihood (PPML) models, we estimate a 51.6% overall "
        f"post-retraction citation drop (β = −0.725, SE = 0.033, p < 0.001; IRR = 0.484), deepening to 70.9% "
        f"five years post-retraction and remaining stable after trimming top-1% cited pairs (−51.1%). "
        f"Decomposing the 10.5-point gap relative to TWFE (−41.1%) shows journal-by-year shocks and within-pair "
        f"heterogeneity—not separation—drive the divergence. Pre-trends are flat (full Wald p = 0.350; balanced "
        f"lag ≥ 3 p = 0.068). While unadjusted models suggest steeper penalties for fast retractions (lag = 2: "
        f"−61.5% vs. lag ≥ 6: −40.5%; ≤24 months: −67.0% vs. >36 months: −48.8%), this lag gap attenuates to "
        f"non-significance (β = +0.120, p = 0.139) once publication-year, retraction-year, and citation-quartile "
        f"controls are included. An audit of 765 post-retraction citing works finds 4.6% retraction-notice and "
        f"9.5% self-citations."
    )
    assert len(abstract_text.split()) <= 250, f"Abstract too long: {len(abstract_text.split())}"
    doc.add_paragraph(abstract_text)

    kw = doc.add_paragraph()
    kw_r = kw.add_run("Keywords:")
    kw_r.bold = True
    kw.add_run(" Retractions; Citation analysis; PPML; Event study; Retraction lag; OpenAlex")

    # 1. Introduction
    add_heading_black(doc, "1. Introduction", level=1)
    doc.add_paragraph(
        f"Formal retraction is the primary mechanism for correcting the scientific record when published "
        f"findings are invalidated by honest error or research misconduct "
        f"{ct.paren('lu2013', 'azoulay2015', 'barilan2017')}. Empirical assessment of the post-retraction "
        f"citation penalty faces four methodological challenges: annual citation counts are non-negative integers "
        f"with substantial zero mass, biasing log-linear OLS under heteroskedasticity {ct.paren('silva2006')}; "
        f"retracted articles differ systematically from typical publications in venue prestige and pre-retraction "
        f"visibility {ct.paren('azoulay2015', 'furman2012')}; skewed citation tails cause random control pools "
        f"to miss high-impact matches; and staggered retraction timing creates cohort and article-age confounding "
        f"in two-way fixed effects designs {ct.paren('roth2023', 'wing2024')}."
    )
    add_heading_black(doc, "1.1 Contribution", level=2)
    doc.add_paragraph(
        f"Relative to foundational studies by {ct.narr('lu2013')}, {ct.narr('azoulay2015')}, "
        f"{ct.narr('azoulay2017')}, and {ct.narr('barilan2017')}, this article makes three contributions. First, "
        f"unlike studies relying on proprietary Web of Science or Microsoft Academic Graph licenses, we provide a "
        f"fully reproducible, open-data benchmark linking Crossref Retraction Watch to OpenAlex "
        f"{ct.paren('priem2022')} covering 94.9% of the eligible universe via targeted range recovery. Second, "
        f"we decompose the specification divergence between TWFE and Pair × Year FE PPML and evaluate balanced "
        f"versus full event-study windows alongside a 765-work citing audit. Third, we test whether retraction-lag "
        f"heterogeneity survives simultaneous controls for article age, retraction-year shocks, fine-grained "
        f"retraction reasons, and pre-citation quartiles—demonstrating that apparent lag penalties are largely "
        f"explained by cohort-age and citation-tier confounding rather than editorial speed alone."
    )

    # 2. Related work
    add_heading_black(doc, "2. Related work", level=1)
    doc.add_paragraph(
        f"Empirical studies consistently document sharp citation declines after retraction alongside persistent "
        f"post-retraction citations {ct.paren('lu2013', 'azoulay2015', 'barilan2017', 'barilan2018')}. "
        f"{ct.narr('lu2013')} found 60–70% citation drops in Web of Science, while {ct.narr('azoulay2015')} "
        f"and {ct.narr('azoulay2017')} documented spillover penalties onto collaborators and authors' prior works "
        f"except when errors were self-reported. Content-analysis work by {ct.narr('barilan2017')}, "
        f"{ct.narr('hamilton2019')}, and {ct.narr('hsiao2021')} showed that most post-retraction citations remain "
        f"positive or unaware of retraction notices. Subsequent Retraction Watch studies documented rising "
        f"misconduct shares {ct.paren('steen2011', 'fang2012')} and automated paper-mill / tortured-phrase "
        f"retractions {ct.paren('cabanac2021', 'else2021')}. Recent bibliometric audits benchmarked OpenAlex's "
        f"coverage of retracted works and references against Web of Science and Scopus "
        f"{ct.paren('ortega2024', 'culbert2025')}. Methodologically, {ct.narr('silva2006')} and "
        f"{ct.narr('correia2020')} established high-dimensional fixed-effects PPML estimation, while "
        f"{ct.narr('abadie2022')} formalized pair-clustered inference after matching without replacement and "
        f"{ct.paren('roth2023', 'wing2024')} synthesized staggered-adoption pitfalls."
    )

    # 3. Data and methods
    add_heading_black(doc, "3. Data and methods", level=1)
    doc.add_paragraph(
        f"We use the Crossref Retraction Watch snapshot downloaded on December 8, 2026, linked to OpenAlex "
        f"counts_by_year histories {ct.paren('priem2022')}. Restricting to research retractions published in "
        f"2012–2018 and retracted in 2015–2020 yields 7,214 unique DOIs: 2,018 have calendar lag ≤ 0 years, "
        f"1,850 have calendar lag = 1 year, and 3,346 have lag ≥ 2 years (ensuring at least two pre-retraction "
        f"years and up to five post-retraction years through 2025). Verification of 2012–2015 works confirms zero "
        f"left-truncation in OpenAlex counts_by_year (2012 histories begin in 2012). From each (journal, "
        f"publication year) cell, we sample up to 25 non-retracted articles (type:article) and execute 314 "
        f"targeted OpenAlex cited_by_count bracket queries ([0.4×C, 1.6×C + 5]) for papers initially unmatched "
        f"due to high-citation skew. Matching 1:1 without replacement by minimizing year-by-year L1 trajectory "
        f"distance within caliper max(3, 0.5 × pre-retraction citations in k ∈ [−3, −1]) yields 3,174 matched "
        f"pairs (94.9% of eligible; 42 lack OpenAlex records, 1 lacks source ID, and 129 lack a within-caliper "
        f"control; 54,892 paper-years)."
    )
    doc.add_paragraph(
        f"Pre-retraction citation balance in the matching window (k ∈ [−3, −1]) is close in central tendency "
        f"(treated mean = 10.35, SD = 36.84, median = 4, IQR = 10 vs. control mean = 8.95, SD = 24.47, "
        f"median = 4, IQR = 9; SMD = 0.045; cumulative [pub_year, ret_year − 1] mean = 13.33 vs. 11.33, "
        f"SMD = 0.044), though variance ratios (2.27 window; 2.20 cumulative) exceed 2.0 due to right-tail skew, "
        f"motivating our top-1% trimming and quartile checks. In OpenAlex work-type metadata, 100% of controls "
        f"are tagged article, whereas treated records are 93.8% article (2,978), 2.2% review (71), 2.0% "
        f"retraction (64), and 1.9% other (61). We also compute exact day/month-level lag from OriginalPaperDate "
        f"and RetractionDate: 448 of 1,120 calendar lag = 2 papers exceed 24 months, and 123 of 806 lag = 3 "
        f"papers are ≤ 30 months, confirming boundary misclassification in calendar-year cutoffs."
    )
    doc.add_paragraph(
        f"We disaggregate Retraction Watch Reason strings into five mutually exclusive categories: "
        f"Plagiarism/Duplication (40.1%), Honest Error/Unreliable (21.7%), Paper Mill/Peer Review (20.5%), "
        f"Fabrication/Manipulation (10.2%), and Other/Unspecified (7.5%); and Subject strings into Clinical/Health "
        f"(42.9%), Physical/Eng/CS (24.2%), Biomedical/Life Sci (23.3%), and Social/Humanities (9.6%). To audit "
        f"OpenAlex counts_by_year contamination, we inspect 765 citing works in k ∈ {{0, +1}} across 100 "
        f"stratified retracted papers: 4.6% (35/765) are retraction/erratum notices and 9.5% (73/765) are author "
        f"self-citations. We estimate PPML models in Python 3.11 (pyfixest fepois; {ct.semi_ref('correia2020')}) "
        f"clustering SEs at the matched-pair level {ct.paren('abadie2022')}:"
    )
    eq = doc.add_paragraph()
    eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
    eq.add_run("E[Y_it | α_i, δ_{p(i),t}, D_i] = exp( α_i + δ_{p(i),t} + Σ_{k ∈ {−3,−2,0,1,2,3,4,5}} β_k · 1[t − R_{p(i)} = k] · D_i )")
    doc.add_paragraph(
        "where R_{p(i)} is the retraction year of pair p(i) and k = −1 is omitted. Static and heterogeneity models "
        "replace the event-study indicators with Post_it × D_i and interaction terms."
    )

    # 4. Results
    add_heading_black(doc, "4. Results", level=1)
    doc.add_paragraph(
        f"Table 1 summarizes annual citation counts across the 3,174 matched pairs. Pre-retraction annual means "
        f"are 3.911 (treated) vs. 3.381 (control; median 1 in both groups), diverging post-retraction to 2.403 vs. "
        f"4.400. Table 2 decomposes the divergence between TWFE (−41.1%, N = 49,757) and Pair × Year FE "
        f"(−51.6%, N = 40,282 across 2,740 surviving non-singleton pairs; 147 singleton paper observations are "
        f"dropped so both 1b and 1d share the exact same N = 40,282). Per {ct.narr('correia2020')}, "
        f"Pair × Year FE drops only both-zero pair-years without biasing the Poisson likelihood while retaining "
        f"single-zero pair-years. Estimating TWFE on the identical non-separated subset (Model 1b) yields "
        f"−41.7% (N = 40,282), proving separation accounts for just 0.6 percentage points; Journal × Year FE "
        f"explains 5.7 points (−47.4%), and within-pair trajectory shocks explain the remaining 4.2 points. "
        f"Trimming top-1% cited pairs yields an almost identical −51.1% penalty (N = 39,855; Table 2), while "
        f"quartile stratification shows smaller proportional drops in Q1 (−23.6%) and stable −46.6% to −52.8% "
        f"penalties across Q2–Q4."
    )

    add_manuscript_table(doc, t1, "Table 1  Summary statistics: retracted vs. matched control papers (N = 3,174 pairs)")
    add_manuscript_table(doc, _format_reg_df(pd.concat([decomp, outliers], ignore_index=True)), "Table 2  PPML specification decomposition, outlier trimming, and citation-quartile stratification")

    doc.add_paragraph(
        f"Fig. 1 and Table 3 present the Pair × Year FE event-study estimates for both the full sample "
        f"(N = 40,429; pre-trend Wald p = 0.350) and the balanced lag ≥ 3 subsample where k ∈ [−3, +5] is observed "
        f"for 100% of pairs (N = 27,709; k = −2 p = 0.150, Wald p = 0.068). In both samples, citations drop "
        f"sharply after retraction, reaching −70.9% (full) and −68.0% (balanced) at k = +5."
    )
    fig1_path = data_dir / "figure1_v4.png"
    if fig1_path.exists():
        p_f1 = doc.add_paragraph()
        p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_f1.add_run().add_picture(str(fig1_path), width=Inches(5.6))
        p_f1c = doc.add_paragraph()
        p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1c = p_f1c.add_run("Fig. 1  Pair × Year FE event-study PPML estimates (full sample, N = 40,429)")
        r_f1c.italic = True
        r_f1c.font.size = Pt(10.5)

    add_manuscript_table(doc, t3_combined, "Table 3  Dynamic Pair × Year FE event-study coefficients: full vs. balanced (lag ≥ 3) panel")

    # 4.1 Fine Heterogeneity & Lag Sensitivity
    add_heading_black(doc, "4.1 Fine-grained heterogeneity, retraction lag, and placebo checks", level=2)
    doc.add_paragraph(
        f"Table 4 reports 5-way retraction reason and 4-way discipline heterogeneity under Pair × Year FE. "
        f"None of the disaggregated misconduct categories or four scientific domains differs significantly from "
        f"the baseline at the 5% level (Plagiarism/Duplication p = 0.141; Paper Mill/Peer Review p = 0.500; "
        f"Fabrication p = 0.987; disciplines p = 0.238–0.427). Table 5 examines retraction lag: in unadjusted "
        f"discrete bins (lag = 2 base β = −0.955 vs. lag 3: +0.265, p = 0.008; lag 6+: +0.436, p < 0.001) and "
        f"exact-month bins (≤ 24 mo base β = −1.109 vs. > 36 mo: +0.439, p = 0.010; Fig. 2), shorter lags show "
        f"steeper drops. However, when we simultaneously control for publication-year FE (article age), "
        f"retraction-year FE (2019–2020 screening shocks), 5-way reason, 4-way discipline, and pre-citation "
        f"quartiles (Table 5, bottom rows; full coefficients in Table A1), the Slow-lag interaction attenuates "
        f"to non-significance (β = +0.120, SE = 0.081, p = 0.139; simultaneous 2013–2017 & k ≥ −1: β = +0.112, "
        f"p = 0.174). Finally, Table 6 reports a clean placebo test restricted to the balanced lag ≥ 3 sample "
        f"within k ∈ [−3, −1] (fake treatment at k ≥ −2): Pair × Year FE yields β = −0.046 (SE = 0.023, p = 0.042, "
        f"15.8× smaller than the −0.725 main effect), while TWFE yields an opposite-signed +0.088 (p < 0.001)."
    )

    add_manuscript_table(doc, _format_reg_df(het_fine), "Table 4  Fine-grained 5-way retraction reason and 4-way discipline heterogeneity (Pair × Year FE)")
    add_manuscript_table(doc, _format_reg_df(lag_rob), "Table 5  Retraction-lag specifications: discrete years, exact months, and saturated cohort-age controls")

    fig2_path = data_dir / "figure2_v4.png"
    if fig2_path.exists():
        p_f2 = doc.add_paragraph()
        p_f2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_f2.add_run().add_picture(str(fig2_path), width=Inches(5.6))
        p_f2c = doc.add_paragraph()
        p_f2c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f2c = p_f2c.add_run("Fig. 2  Unadjusted Pair × Year FE event-study curves by calendar lag (lag = 2 vs. lag ≥ 3)")
        r_f2c.italic = True
        r_f2c.font.size = Pt(10.5)

    add_manuscript_table(doc, _format_reg_df(placebo), "Table 6  Placebo falsification test on balanced lag ≥ 3 sample (k ∈ [−3, −1], fake treatment at k ≥ −2)")

    # Full saturated model coefficients table (prose labels, no raw variable names)
    cov_prose = {
        "post_treated": "Post × Retracted (Base: Honest Error, Bio, Q1, 2012, 2015, Fast)",
        "pt_slow": "Post × Retracted × Slow lag (> 2 yrs)",
        "pt_r_Fabrication": "Post × Retracted × Fabrication / Manipulation",
        "pt_r_Other": "Post × Retracted × Other / Unspecified",
        "pt_r_Paper_Mill": "Post × Retracted × Paper Mill / Peer Review",
        "pt_r_Plagiarism": "Post × Retracted × Plagiarism / Duplication",
        "pt_s_Clinical": "Post × Retracted × Clinical / Health",
        "pt_s_Physical": "Post × Retracted × Physical / Eng / CS",
        "pt_s_Social": "Post × Retracted × Social / Humanities",
        "pt_Q2": "Post × Retracted × Pre-Citation Quartile Q2",
        "pt_Q3": "Post × Retracted × Pre-Citation Quartile Q3",
        "pt_Q4": "Post × Retracted × Pre-Citation Quartile Q4",
        "pt_ry_2016": "Post × Retracted × Retraction Year 2016",
        "pt_ry_2017": "Post × Retracted × Retraction Year 2017",
        "pt_ry_2018": "Post × Retracted × Retraction Year 2018",
        "pt_ry_2019": "Post × Retracted × Retraction Year 2019",
        "pt_ry_2020": "Post × Retracted × Retraction Year 2020",
        "pt_py_2013": "Post × Retracted × Publication Year 2013",
        "pt_py_2014": "Post × Retracted × Publication Year 2014",
        "pt_py_2015": "Post × Retracted × Publication Year 2015",
        "pt_py_2016": "Post × Retracted × Publication Year 2016",
        "pt_py_2017": "Post × Retracted × Publication Year 2017",
        "pt_py_2018": "Post × Retracted × Publication Year 2018",
    }
    flex_clean = flex_all.rename(columns={"Coefficient": "Covariate", "Estimate": "Beta", "Std. Error": "SE", "Pr(>|t|)": "p-value"})[["Covariate", "Beta", "SE", "p-value"]].copy()
    flex_clean["Covariate"] = flex_clean["Covariate"].map(lambda c: cov_prose.get(c, c))
    flex_clean["p-value"] = flex_clean["p-value"].apply(lambda p: "<0.001" if p < 0.001 else f"{p:.3f}")
    add_manuscript_table(doc, flex_clean, "Table A1  Full coefficient estimates from the saturated mechanism & cohort-age model (N = 40,429)")

    # 5. Discussion
    add_heading_black(doc, "5. Discussion", level=1)
    doc.add_paragraph(
        f"Our full-universe PPML benchmark establishes a robust −51.6% overall post-retraction citation drop "
        f"(−70.9% by year +5) that is insensitive to top-1% outlier trimming (−51.1%) and consistent across "
        f"citation quartiles Q2–Q4 (−46.6% to −52.8%). Decomposing the 10.5-point TWFE–Pair × Year FE gap resolves "
        f"methodological ambiguity: separation accounts for only 0.6 percentage points, whereas journal-year and "
        f"within-pair trajectory heterogeneity drive 9.9 points. Furthermore, our OpenAlex audit demonstrates that "
        f"retraction-notice citations (4.6%) and author self-citations (9.5%) represent non-trivial but bounded "
        f"fractions of immediate post-retraction citation counts."
    )
    doc.add_paragraph(
        f"Equally important is a methodological cautionary lesson regarding retraction lag. In unadjusted "
        f"comparisons—and in Fig. 2—papers retracted within two years appear to suffer steeper drops than slower "
        f"retractions, which could reflect stronger field awareness before citation-network entrenchment "
        f"{ct.paren('hamilton2019', 'hsiao2021')}. However, fast-lag papers also display a pre-retraction spike "
        f"at k = −2 (Fig. 2) and correlate mechanically with 2018 publication cohorts and 2020 screening surges. "
        f"Once article age (publication-year FE), retraction-year FE, and citation quartiles are jointly controlled "
        f"(Table A1), the slow-lag attenuation loses statistical significance (p = 0.139–0.174), while pre-citation "
        f"quartiles (Q2–Q4: β = −0.422 to −0.602, p ≤ 0.005) and cohort effects (2018: β = −0.647, p = 0.021) "
        f"emerge as the primary drivers."
    )
    add_heading_black(doc, "5.1 Limitations", level=2)
    doc.add_paragraph(
        f"Three limitations remain. First, despite recovering 179 high-cited pairs, 129 eligible papers still failed "
        f"the caliper and matching variance ratios remain above 2.0 (2.20–2.27). Second, OpenAlex type metadata "
        f"reclassifies 64 treated papers as retraction notices rather than articles, and OpenAlex reference coverage "
        f"differs modestly from Web of Science and Scopus {ct.paren('ortega2024', 'culbert2025')}. Third, aggregate "
        f"citation counts do not separate critical or unaware post-retraction citations {ct.paren('barilan2017', 'hsiao2021')}."
    )

    # 6. Conclusions
    add_heading_black(doc, "6. Conclusions", level=1)
    doc.add_paragraph(
        f"Using open data from Crossref Retraction Watch and OpenAlex across 3,174 matched pairs, Pair × Year FE "
        f"PPML estimates confirm a persistent 51.6% post-retraction citation penalty (70.9% by year +5) that holds "
        f"across fine-grained retraction reasons, scientific disciplines, and top-1% outlier trimming. Apparent "
        f"differences by retraction lag are substantially confounded by article age, cohort timing, and citation "
        f"tier, underscoring the necessity of saturated cohort-age controls in staggered retraction event studies."
    )

    # Declarations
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
        doc.add_paragraph("Not applicable; this study uses publicly available, observational bibliometric metadata.")
        add_heading_black(doc, "Data availability", level=1)
        doc.add_paragraph(
            "Retraction Watch data are publicly available via Crossref GitLab, citation histories are retrieved "
            "from the OpenAlex API, and all analysis code is archived at https://github.com/Swastik-Sri/ARWA. "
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
            "citation histories are retrieved from the OpenAlex API, and all analysis code is archived at "
            "https://github.com/Swastik-Sri/ARWA."
        )

    add_heading_black(doc, "References", level=1)
    for r in ct.render_references():
        p = doc.add_paragraph(r)
        p.paragraph_format.space_after = Pt(3)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return out_path


def main() -> None:
    data_dir = Path("outputs_v4")
    for target, fname in (("JOI", "output/manuscript_JOI.docx"), ("QSS", "output/manuscript_QSS.docx")):
        p = build_research_article(target, data_dir, Path(fname))
        print(f"Generated: {p}")


if __name__ == "__main__":
    main()
