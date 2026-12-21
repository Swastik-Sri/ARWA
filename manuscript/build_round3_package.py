"""
Build Round 4 referee-proof Research Article deliverables from outputs_v4/:
  1. output/manuscript_JOI.docx (Main text, Elsevier Numbered [1..25])
  2. output/manuscript_QSS.docx (Fallback, APA 7th Author-Date)
  3. output/supplementary_JOI.docx (Online Supplementary Material: Tables S1-S3)
"""

from __future__ import annotations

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
    "goodman2021": {
        "apa": "Goodman-Bacon, A. (2021). Difference-in-differences with variation in treatment timing. Journal of Econometrics, 225(2), 254–277. https://doi.org/10.1016/j.jeconom.2021.03.014",
        "in_paren": "Goodman-Bacon, 2021",
        "narr": "Goodman-Bacon (2021)",
        "narr_author": "Goodman-Bacon",
    },
    "dechaisemartin2020": {
        "apa": "de Chaisemartin, C., & D’Haultfœuille, X. (2020). Two-way fixed effects estimators with heterogeneous treatment effects. American Economic Review, 110(9), 2964–2996. https://doi.org/10.1257/aer.20181169",
        "in_paren": "de Chaisemartin & D’Haultfœuille, 2020",
        "narr": "de Chaisemartin and D’Haultfœuille (2020)",
        "narr_author": "de Chaisemartin and D’Haultfœuille",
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
    "rambachan2023": {
        "apa": "Rambachan, A., & Roth, J. (2023). A more credible approach to parallel trends. The Review of Economic Studies, 90(5), 2555–2591. https://doi.org/10.1093/restud/rdad018",
        "in_paren": "Rambachan & Roth, 2023",
        "narr": "Rambachan and Roth (2023)",
        "narr_author": "Rambachan and Roth",
    },
    "priem2022": {
        "apa": "Priem, J., Piwowar, H., & Orr, R. (2022). OpenAlex: A fully-open index of scholarly works, authors, venues, institutions, and concepts. arXiv preprint. https://doi.org/10.48550/arxiv.2205.01833",
        "in_paren": "Priem et al., 2022",
        "narr": "Priem et al. (2022)",
        "narr_author": "Priem et al.",
    },
    "jiang2018": {
        "apa": "Jiang, L., Zhu, N., Yang, Z., Shen, X., & Jun, M. (2018). The relationships between distance factors and international collaborative research outcomes: A bibliometric examination. Journal of Informetrics, 12(3), 618–630. https://doi.org/10.1016/j.joi.2018.04.004",
        "in_paren": "Jiang et al., 2018",
        "narr": "Jiang et al. (2018)",
        "narr_author": "Jiang et al.",
    },
    "abramo2021": {
        "apa": "Abramo, G., D’Angelo, C. A., & Grilli, L. (2021). The effects of citation-based research evaluation schemes on self-citation behavior. Journal of Informetrics, 15(4), 101204. https://doi.org/10.1016/j.joi.2021.101204",
        "in_paren": "Abramo et al., 2021",
        "narr": "Abramo et al. (2021)",
        "narr_author": "Abramo et al.",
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
    "steen2011": {
        "apa": "Steen, R. G. (2011). Retractions in the scientific literature: Is the incidence of research fraud increasing? Journal of Medical Ethics, 37(4), 249–253. https://doi.org/10.1136/jme.2010.040923",
        "in_paren": "Steen, 2011",
        "narr": "Steen (2011)",
        "narr_author": "Steen",
    },
    "fang2012": {
        "apa": "Fang, F. C., Steen, R. G., & Casadevall, A. (2012). Misconduct accounts for the majority of retracted scientific publications. Proceedings of the National Academy of Sciences, 109(42), 17028–17033. https://doi.org/10.1073/pnas.1212247109",
        "in_paren": "Fang et al., 2012",
        "narr": "Fang et al. (2012)",
        "narr_author": "Fang et al.",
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


def add_manuscript_table(doc: Document, df: pd.DataFrame, caption: str, note: str | None = None) -> None:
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

    if note:
        pn = doc.add_paragraph()
        pn.paragraph_format.space_before = Pt(3)
        pn.paragraph_format.space_after = Pt(6)
        pn.paragraph_format.line_spacing = 1.15
        rn = pn.add_run(note)
        rn.italic = True
        rn.font.name = "Times New Roman"
        rn.font.size = Pt(9.0)
    else:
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


def _setup_doc() -> Document:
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
    return doc


def build_research_article(target: str, data_dir: Path, out_path: Path) -> Path:
    t1_raw = pd.read_csv(data_dir / "table1_v4.csv")
    decomp = pd.read_csv(data_dir / "table_decomp_v4.csv")
    rob_main = pd.read_csv(data_dir / "table_r4_robustness_main.csv")
    m3_df = pd.read_csv(data_dir / "table_m3_twfe_diagnosis.csv")
    m4_df = pd.read_csv(data_dir / "table_m4_sequential_vif.csv")
    t5_extra = pd.read_csv(data_dir / "table_r4_lag_within_cell.csv")
    es_full = pd.read_csv(data_dir / "table3_full_v4.csv")
    es_bal = pd.read_csv(data_dir / "table3_balanced_v4.csv")

    # Table 1: Complete Attrition & Bookkeeping (including Model 1b!)
    attrition_df = pd.DataFrame(
        [
            {"Stage / Specification": "Initial 2012–2018 / 2015–2020 Retraction Watch DOIs", "Pairs / Units": "7,214 DOIs", "Observations": "—", "Exclusion / Drop Reason": "Full cohort before lag filter"},
            {"Stage / Specification": "Eligible universe (calendar lag ≥ 2 yrs)", "Pairs / Units": "3,346 DOIs", "Observations": "—", "Exclusion / Drop Reason": "2,018 lag ≤ 0; 1,850 lag = 1"},
            {"Stage / Specification": "Primary random-pool matched sample", "Pairs / Units": "2,995 pairs", "Observations": "51,738", "Exclusion / Drop Reason": "Outcome-blind 25-draw pool"},
            {"Stage / Specification": "Combined sample (+179 lifetime-bracket recovered)", "Pairs / Units": "3,174 pairs", "Observations": "54,892", "Exclusion / Drop Reason": "42 no OA; 1 no source; 129 caliper"},
            {"Stage / Specification": "Model 1a: TWFE PPML (combined)", "Pairs / Units": "3,012 pairs", "Observations": "49,757", "Exclusion / Drop Reason": "5,135 all-zero paper FE rows"},
            {"Stage / Specification": "Model 1b: TWFE on identical Pair × Year sample", "Pairs / Units": "2,740 pairs", "Observations": "40,429", "Exclusion / Drop Reason": "147 singletons retained (fixef_rm=none)"},
            {"Stage / Specification": "Model 1c: Journal × Year FE PPML", "Pairs / Units": "2,906 pairs", "Observations": "44,786", "Exclusion / Drop Reason": "10,106 all-zero FE rows"},
            {"Stage / Specification": "Model 1d: Pair × Year FE PPML (combined)", "Pairs / Units": "2,740 pairs", "Observations": "40,429", "Exclusion / Drop Reason": "14,463 both-zero pair-year/paper rows"},
            {"Stage / Specification": "Primary Pair × Year FE (2,995 random-pool)", "Pairs / Units": "2,576 pairs", "Observations": "37,609", "Exclusion / Drop Reason": "14,129 both-zero pair-year/paper rows"},
        ]
    )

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
    t4_es = pd.DataFrame(es_rows)

    # Combine Table 5: sequential rows (M4) + Quartiles alone (2a) + PubYear+Quartiles (2b) + Within-cell exact lag (6a, 6b)!
    t5_combined_rows = []
    for _, r in m4_df.iterrows():
        t5_combined_rows.append(
            {
                "Specification": r["Specification"].replace(" x ", " × "),
                "Slow / Lag Coef (SE)": f"{r['Slow_Beta']:.3f} ({r['Slow_SE']:.3f})",
                "p-value": f"{r['Slow_p']:.3f}",
                "VIF": f"{r['VIF_Slow']:.2f}",
                "N obs": int(r["N_Obs"]),
            }
        )
    for _, r in t5_extra.iterrows():
        t5_combined_rows.append(
            {
                "Specification": str(r["Model"]).replace(" x ", " × "),
                "Slow / Lag Coef (SE)": f"{r['Beta']:.3f} ({r['SE']:.3f})",
                "p-value": f"{r['p_value']:.3f}",
                "VIF": "—",
                "N obs": int(r["N_Obs"]),
            }
        )
    t5_clean = pd.DataFrame(t5_combined_rows)

    m3_clean = pd.DataFrame(
        [
            {
                "Placebo Specification (lag ≥ 3, k ∈ [−3, −1])": r["Specification"].replace(" x ", " × ").replace("PubxRet", "Pub×Ret"),
                "Beta (SE)": f"{r['Beta']:.3f} ({r['SE']:.3f})",
                "p-value": "<0.001" if r["p_value"] < 0.001 else f"{r['p_value']:.3f}",
                "% change": f"{r['Pct_Change']:.1f}%",
                "N obs": int(r["N_Obs"]),
            }
            for _, r in m3_df.iterrows()
        ]
    )

    is_numbered = target == "JOI"
    ct = CitationTracker(numbered=is_numbered)
    doc = _setup_doc()

    title_p = doc.add_paragraph()
    title_p.paragraph_format.line_spacing = 1.5
    t_run = title_p.add_run(
        "Citation responses to formal retraction and cohort-age confounding in OpenAlex: "
        "A high-dimensional PPML event-study analysis"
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

    # Abstract (highlights uncontaminated 2,995 primary + sensitivity + exact-month lag + pre-trend bound; <=220 words)
    add_heading_black(doc, "Abstract", level=1)
    abstract_text = (
        "Measuring how citation trajectories respond to formal retraction notices is complicated by "
        "zero-inflated counts, skewed tails, and staggered timing. Linking Crossref Retraction Watch "
        "(December 8, 2026) to OpenAlex across 2012–2018 publications (retracted 2015–2020; N = 3,346 with "
        "lag ≥ 2 years), our primary outcome-blind random-pool match pairs 2,995 retracted articles 1:1 on "
        "pre-retraction trajectories (51,738 paper-years); adding 179 pairs recovered via 2026 lifetime "
        "cited-by-count brackets yields 3,174 pairs (54,892 paper-years). Under Pair × Year fixed effects "
        "PPML, citations fall by 52.6% in the uncontaminated random-pool sample (β = −0.746, p < 0.001), "
        "52.8% when restricted to article–article pairs, 62.1% excluding partial retraction year k = 0, and "
        "51.6% in the combined sample (vs. 45.1% in the 179 lifetime-conditioned pairs). Bottom-quartile Q1 "
        "papers drop 23.6% due to floor compression versus 46.6–52.8% across Q2–Q4. Balanced-panel pre-trends "
        "show minor leakage (placebo β = −0.046, p = 0.042; TWFE +9.2%, p < 0.001 due to staggered cohort "
        "pooling), yet a linear pre-trend extrapolation bound still leaves a −60.3% drop at year +5. Exact-month "
        "lag within (PubYear × RetYear) cells breaks the APC identity and yields statistically inconclusive "
        "lag differences (p = 0.082–0.253). An audit of 765 citing works finds 4.6% retraction-notice and "
        "9.5% self-citations."
    )
    assert len(abstract_text.split()) <= 250, f"Abstract too long: {len(abstract_text.split())}"
    doc.add_paragraph(abstract_text)

    kw = doc.add_paragraph()
    kw_r = kw.add_run("Keywords:")
    kw_r.bold = True
    kw.add_run(" Retractions; Citation analysis; PPML; Event study; Staggered difference-in-differences; OpenAlex")

    # 1. Introduction
    add_heading_black(doc, "1. Introduction", level=1)
    doc.add_paragraph(
        f"Formal retraction is the primary mechanism for flagging unreliable findings in the scientific record "
        f"{ct.paren('lu2013', 'azoulay2015', 'barilan2017')}. Measuring the citation response to retraction "
        f"notices—distinct from the causal effect of underlying misconduct itself—faces four methodological "
        f"challenges: annual citation counts are non-negative integers with heavy zero mass, biasing log-linear "
        f"OLS under heteroskedasticity {ct.paren('silva2006')}; retracted papers differ systematically from "
        f"typical publications in venue prestige and pre-retraction visibility {ct.paren('azoulay2015', 'furman2012')}; "
        f"conditioning control selection on lifetime citations risks post-treatment outcome bias; and "
        f"staggered retraction dates induce cross-cohort timing bias in standard two-way fixed effects (TWFE) "
        f"regressions {ct.paren('goodman2021', 'dechaisemartin2020', 'roth2023', 'wing2024')}."
    )
    add_heading_black(doc, "1.1 Contribution", level=2)
    doc.add_paragraph(
        f"Relative to foundational studies by {ct.narr('lu2013')}, {ct.narr('azoulay2015')}, "
        f"{ct.narr('azoulay2017')}, and {ct.narr('barilan2017')}, this article makes three contributions. First, "
        f"we provide a fully reproducible, open-data benchmark linking Crossref Retraction Watch to OpenAlex "
        f"{ct.paren('priem2022')} comparing an outcome-blind random-pool match (2,995 pairs) against lifetime-bracket "
        f"recovery (179 pairs), alongside article–article, Drop k = 0, and top-1% trim checks. Second, we "
        f"decompose the TWFE–Pair × Year FE divergence, diagnose a +9.2% staggered-timing sign-flip in the "
        f"TWFE placebo, and construct a linear pre-trend sensitivity bound following {ct.narr('rambachan2023')}. "
        f"Third, we resolve the Age–Period–Cohort (APC) identity between publication year, retraction year, "
        f"and calendar lag by testing exact day/month-level lag within (PubYear × RetYear) cells."
    )

    # 2. Related work
    add_heading_black(doc, "2. Related work", level=1)
    doc.add_paragraph(
        f"Prior studies document substantial post-retraction citation drops alongside persistent unaware or "
        f"positive citations {ct.paren('lu2013', 'azoulay2015', 'barilan2017', 'barilan2018')}. "
        f"{ct.narr('lu2013')} reported 60–70% citation declines in Web of Science, while {ct.narr('azoulay2015')} "
        f"and {ct.narr('azoulay2017')} identified reputational spillovers across collaborators and authors' prior "
        f"works. Content-based audits by {ct.narr('barilan2017')}, {ct.narr('hamilton2019')}, and "
        f"{ct.narr('hsiao2021')} showed that citing authors frequently remain unaware of retraction status. "
        f"Subsequent Retraction Watch analyses documented misconduct trends {ct.paren('steen2011', 'fang2012')} "
        f"and paper-mill retractions {ct.paren('cabanac2021', 'else2021')}, while recent audits evaluated "
        f"OpenAlex's coverage of retracted works and references against Web of Science and Scopus "
        f"{ct.paren('ortega2024', 'culbert2025')}. Within the informetrics literature, Poisson and PPML "
        f"count-data regressions have been applied to international collaboration outcomes {ct.paren('jiang2018')} "
        f"and citation-based self-citation incentives {ct.paren('abramo2021')}, building on "
        f"{ct.narr('silva2006')} and {ct.narr('correia2020')}, while {ct.narr('abadie2022')} formalized "
        f"pair-clustered inference after matching without replacement."
    )

    # 3. Data and methods
    add_heading_black(doc, "3. Data and methods", level=1)
    doc.add_paragraph(
        f"We link the Crossref Retraction Watch snapshot (December 8, 2026) to OpenAlex counts_by_year histories "
        f"{ct.paren('priem2022')}. Filtering to 2012–2018 research articles retracted in 2015–2020 yields 7,214 "
        f"unique DOIs: 2,018 with calendar lag ≤ 0 years, 1,850 with lag = 1 year, and 3,346 with lag ≥ 2 years "
        f"(ensuring at least two pre-retraction years and five post-retraction years through 2025). Direct "
        f"inspection of 2012–2015 works confirms zero left-truncation in OpenAlex counts_by_year. Within each "
        f"(journal, publication year) cell, we first draw an outcome-blind random sample of up to 25 non-retracted "
        f"type:article works and match 1:1 without replacement by minimizing year-by-year L1 trajectory distance "
        f"within caliper max(3, 0.5 × pre-retraction citations in k ∈ [−3, −1]), yielding our primary "
        f"uncontaminated sample of 2,995 pairs (51,738 paper-years). For initially unmatched high-cited papers, "
        f"we also ran 314 targeted OpenAlex bracket queries ([0.4×C, 1.6×C + 5]) where C is the paper's 2026 "
        f"lifetime cited_by_count, recovering 179 additional pairs (combined 3,174 pairs, 54,892 paper-years; "
        f"Table 1). Because filtering on 2026 lifetime citations conditions on post-treatment outcomes—risking "
        f"selection of slower-growing controls—we designate the 2,995 random-pool sample as our primary "
        f"benchmark and report the 179 recovered pairs separately."
    )
    doc.add_paragraph(
        f"In the combined 3,174-pair sample, 100% of OpenAlex controls are tagged type:article, whereas treated "
        f"records comprise 2,978 article (93.8%), 71 review (2.2%), 64 retraction (2.0%, reflecting post-retraction "
        f"re-tagging), and 61 other works (1.9%); we therefore test strict article–article restrictions in both "
        f"random-pool (2,822 pairs) and combined (2,978 pairs) samples. Pre-retraction central tendencies are "
        f"closely balanced (k ∈ [−3, −1]: treated mean 10.35, SD 36.84, median 4 vs. control mean 8.95, SD 24.47, "
        f"median 4; SMD = 0.045; cumulative SMD = 0.044), though variance ratios (2.27 window; 2.20 cumulative) "
        f"exceed 2.0 due to right-tail skew (Table S3). To audit OpenAlex counts_by_year contamination, we drew "
        f"a stratified random sample of 100 matched retracted papers (50 fast lag = 2; 50 slow lag > 2) and "
        f"inspected all 765 citing works in k ∈ {{0, +1}}: retraction/erratum notices account for 4.6% (35/765; "
        f"95% Wilson CI [3.3%, 6.3%]) and author self-citations account for 9.5% (73/765; 95% Wilson CI [7.7%, 11.8%])."
    )
    doc.add_paragraph(
        f"Crucially, this design identifies the citation response to the formal retraction event conditional on "
        f"a paper being selected for retraction—not the causal effect of underlying misconduct or error itself, "
        f"since pre-retraction scrutiny and editorial delays are endogenous to paper visibility. We estimate "
        f"PPML regressions in Python 3.11 (pyfixest fepois; {ct.semi_ref('correia2020')}) clustering SEs at the "
        f"matched-pair level {ct.paren('abadie2022')}:"
    )
    eq = doc.add_paragraph()
    eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
    eq.add_run("E[Y_it | α_i, δ_{p(i),t}, D_i] = exp( α_i + δ_{p(i),t} + Σ_{k ∈ {−3,−2,0,1,2,3,4,5}} β_k · 1[t − R_{p(i)} = k] · D_i )")
    doc.add_paragraph(
        "where i indexes individual papers (so α_i is a paper-level fixed effect absorbing time-invariant "
        "differences between the treated and control paper within pair p(i), NOT a pair fixed effect), δ_{p(i),t} "
        "absorbs pair-by-year shocks common to both members of pair p(i), R_{p(i)} is the pair's retraction "
        "year, and k = −1 is omitted. Both α_i and δ_{p(i),t} are therefore non-redundant and jointly identified."
    )

    # 4. Results
    add_heading_black(doc, "4. Results", level=1)
    doc.add_paragraph(
        f"Table 1 traces sample attrition across all specifications, and Table 2 summarizes citation distributions. "
        f"Table 3A decomposes the 10.5-point gap between TWFE (−41.1%, N = 49,757) and Pair × Year FE (−51.6%, "
        f"N = 40,429): re-estimating TWFE on the identical non-separated Pair × Year sample (Model 1b, keeping 147 "
        f"TWFE singletons via fixef_rm='none') yields −41.7% (N = 40,429), proving separation explains just 0.6 "
        f"points, Journal × Year FE explains 5.7 points (−47.4%), and within-pair shocks explain 4.2 points. "
        f"Table 3B reports the core sample-split and robustness checks: in the primary uncontaminated random-pool "
        f"sample (2,995 pairs), citations fall by 52.6% (β = −0.746, p < 0.001), whereas the 179 lifetime-recovered "
        f"pairs show a noticeably smaller 45.1% drop (β = −0.600, p < 0.001)—confirming the downward bias from "
        f"post-treatment lifetime conditioning. Restricting strictly to article–article pairs yields −52.8% "
        f"(random pool) and −52.2% (combined). Dropping the partial retraction year (k = 0), where notice and "
        f"self-citations concentrate, sharpens the penalty to −62.1% (random pool) and −61.1% (combined). "
        f"Top-1% trimming yields −51.1%, while quartile stratification confirms −46.6% to −52.8% declines in "
        f"Q2–Q4 versus −23.6% floor compression in Q1. Disaggregated 5-way reason and 4-way discipline interactions "
        f"are all non-significant (Table S1)."
    )

    add_manuscript_table(
        doc,
        attrition_df,
        "Table 1  Sample attrition and estimation-sample bookkeeping",
        note="Note: Model 1b retains 147 paper_id singletons (fixef_rm='none') so it matches Model 1d's exact N = 40,429; singleton FEs contribute zero score to the Poisson likelihood, leaving Model 1b's estimate (−0.540, SE = 0.033) unchanged to three decimals."
    )
    add_manuscript_table(doc, t1, "Table 2  Summary statistics: retracted vs. matched control papers (combined 3,174 pairs)")
    add_manuscript_table(doc, _format_reg_df(decomp), "Table 3A  PPML specification decomposition across fixed-effects structures")
    add_manuscript_table(doc, _format_reg_df(rob_main), "Table 3B  Sample-split (random-pool vs. recovered), article-only, Drop k = 0, and quartile robustness")

    doc.add_paragraph(
        f"Fig. 1 and Table 4 report Pair × Year FE event-study estimates. In the full sample (N = 40,429), "
        f"pre-retraction leads are modest (k = −3: +0.030, p = 0.398; k = −2: +0.036, p = 0.148; Wald p = 0.350); "
        f"in the balanced lag ≥ 3 panel (N = 27,709), k = −3 is +0.071 (p = 0.021) and k = −2 is +0.034 "
        f"(p = 0.150; Wald p = 0.068). Following {ct.narr('rambachan2023')}, linearly extrapolating the balanced "
        f"pre-trend slope (−0.0356/yr from k = −3 to k = −1) six years forward to k = +5 yields −0.214 of "
        f"counterfactual drift; subtracting this drift from the observed k = +5 estimate (−1.138, SE = 0.045) "
        f"still leaves a net penalty of −0.925 (IRR = 0.397, −60.3%, z = −20.68, p < 0.001)."
    )
    fig1_path = data_dir / "figure1_v4.png"
    if fig1_path.exists():
        p_f1 = doc.add_paragraph()
        p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_f1.add_run().add_picture(str(fig1_path), width=Inches(5.6))
        p_f1c = doc.add_paragraph()
        p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1c = p_f1c.add_run("Fig. 1  Pair × Year FE event-study PPML estimates (combined sample, N = 40,429)")
        r_f1c.italic = True
        r_f1c.font.size = Pt(10.5)

    add_manuscript_table(doc, t4_es, "Table 4  Dynamic Pair × Year FE event-study coefficients: full vs. balanced (lag ≥ 3) panel")

    # 4.1 Corrected APC Interpretation + Within-Cell Exact-Month Lag (Critique #1)
    add_heading_black(doc, "4.1 Retraction lag, APC collinearity, and within-cell exact-month tests", level=2)
    doc.add_paragraph(
        f"Table 5 examines why unadjusted comparisons (Fig. 2) show smaller drops for slow retractions "
        f"(β = +0.283, SE = 0.097, p = 0.003). Adding publication-year FE alone (Model 2) halves the slow-lag "
        f"coefficient to +0.161 (p = 0.014), and controlling for both publication-year FE and pre-citation "
        f"quartiles without retraction-year FE (Model 2b) leaves a statistically significant +0.213 (p = 0.002) "
        f"within-cohort gap. Conversely, retraction-year FE alone (Model 3) leaves Slow unchanged (+0.293, "
        f"p = 0.003). Entering both PubYear FE and RetYear FE simultaneously (Models 4–5) reduces the binary "
        f"Slow indicator to +0.089–0.120 (p = 0.139–0.268); however, because calendar lag satisfies the exact "
        f"Age–Period–Cohort (APC) identity Lag ≡ RetYear − PubYear, unrestricted PubYear FE + RetYear FE "
        f"mathematically absorbs 100% of any linear lag gradient regardless of the binary indicator's modest VIF "
        f"(2.16–2.23). To break the calendar-year APC identity directly, Models 6a–6b exploit exact day/month-level "
        f"variation in OriginalPaperDate and RetractionDate within identical (PubYear × RetYear) cells (up to 22 "
        f"months of within-cell spread). Within cells, continuous exact lag (in years) is small and non-significant "
        f"(β = +0.072, SE = 0.063, p = 0.253), while binary exact lag > 24 months is positive but marginal "
        f"(β = +0.260, SE = 0.150, p = 0.082)."
    )
    add_manuscript_table(doc, t5_clean, "Table 5  Retraction-lag diagnostics: cohort controls, citation quartiles, and within-(PubYear × RetYear) exact-month lag")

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

    # 4.2 Placebo Test & TWFE Sign-Flip Diagnosis
    add_heading_black(doc, "4.2 Placebo falsification and diagnosis of the TWFE sign-flip", level=2)
    doc.add_paragraph(
        f"Table 6 evaluates a placebo reassignment at k ≥ −2 strictly within pre-retraction years k ∈ [−3, −1] "
        f"on the balanced lag ≥ 3 panel. Under Pair × Year FE, the placebo estimate is small but statistically "
        f"significant (β = −0.046, SE = 0.023, p = 0.042, N = 8,619), indicating minor residual pre-trend "
        f"leakage—consistent with the gentle pre-retraction peak between k = −3 (+0.071) and k = −1 (0.000) "
        f"in Table 4. By contrast, calendar-year TWFE yields an opposite-signed, highly significant +9.2% "
        f"placebo (β = +0.088, SE = 0.022, p < 0.001). Adding Retraction Year × Year FE alone (with identical "
        f"N = 10,356) immediately reverses the TWFE estimate from +0.088 to −0.048 (p = 0.019)—matching Pair × "
        f"Year FE (−0.046)—while Cohort (Pub × Ret) × Year FE yields −0.046 (p = 0.035). This provides a direct "
        f"applied demonstration of staggered-timing bias {ct.paren('goodman2021', 'dechaisemartin2020')}: pooling "
        f"calendar-year FE compares earlier-retracted cohorts near k = −1 against later-retracted cohorts at "
        f"k = −3 in the same calendar year, inverting the pre-trend sign."
    )
    add_manuscript_table(doc, m3_clean, "Table 6  Placebo falsification test and staggered-timing diagnosis of the TWFE sign-flip")

    # 5. Discussion
    add_heading_black(doc, "5. Discussion", level=1)
    doc.add_paragraph(
        f"In the outcome-blind random-pool benchmark (2,995 pairs), formal retraction triggers a −52.6% citation "
        f"response (−62.1% excluding k = 0; −52.8% for article–article pairs). By contrast, the 179 pairs recovered "
        f"via 2026 lifetime cited-by-count brackets exhibit a noticeably smaller −45.1% drop, illustrating how "
        f"conditioning control selection on post-treatment citation counts attenuates estimated penalties. Our "
        f"audit of 765 citing works confirms that retraction notices (4.6%, 95% CI [3.3%, 6.3%]) and self-citations "
        f"(9.5%, 95% CI [7.7%, 11.8%]) remain modest relative to the overall decline, while quartile splits reveal "
        f"uniform −46.6% to −52.8% declines in Q2–Q4 versus −23.6% floor compression in Q1."
    )
    doc.add_paragraph(
        f"Comparing Table 5 and Table 6 clarifies how distinct cohort margins govern different biases. In Table 5, "
        f"publication-year FE cuts the raw slow-lag gap nearly in half (+0.283 → +0.161; +0.213 with quartiles) "
        f"because lag correlates with article age along the citation life cycle, whereas retraction-year FE alone "
        f"leaves it unchanged (+0.293). Because entering PubYear FE + RetYear FE simultaneously runs into the "
        f"calendar-year APC identity (absorbing any linear lag gradient), only within-(PubYear × RetYear) exact-month "
        f"variation isolates pure lag: here, continuous exact lag is non-significant (p = 0.253) and >24-month "
        f"lag is marginal (p = 0.082). Conversely, in Table 6, retraction-year × year FE is what eliminates the "
        f"TWFE placebo sign-flip (+0.088 → −0.048), because staggered retraction dates across calendar years "
        f"drive cross-cohort TWFE comparison bias."
    )
    add_heading_black(doc, "5.1 Limitations", level=2)
    doc.add_paragraph(
        f"First, retraction timing is non-random, so our estimates capture the citation response to formal "
        f"retraction rather than the causal effect of underlying misconduct; a modest pre-retraction drift "
        f"(β = −0.046, p = 0.042) remains detectable in the balanced placebo test, though linear extrapolation "
        f"bounds confirm a −60.3% net penalty at k = +5. Second, 129 high-cited papers failed the caliper, "
        f"variance ratios exceed 2.0 (2.20–2.27), and recovered pairs skew toward higher-impact Bio/Clinical "
        f"articles (Table S3). Third, OpenAlex reference coverage differs modestly from Web of Science and Scopus "
        f"{ct.paren('ortega2024', 'culbert2025')} and aggregate counts do not separate critical from unaware "
        f"citations {ct.paren('barilan2017', 'hsiao2021')}."
    )

    # 6. Conclusions
    add_heading_black(doc, "6. Conclusions", level=1)
    doc.add_paragraph(
        f"Across 2,995 outcome-blind matched pairs linking Crossref Retraction Watch to OpenAlex (and 3,174 "
        f"combined pairs), Pair × Year FE PPML models document a 52.6% post-retraction citation decline (62.1% "
        f"excluding k = 0) across citation quartiles Q2–Q4, with −23.6% floor compression in Q1 and a −60.3% net "
        f"effect at year +5 even after linear pre-trend extrapolation. Within-(PubYear × RetYear) exact-month "
        f"tests show residual retraction-lag effects are weak (p = 0.082–0.253) once article age and cohort "
        f"timing are controlled, while calendar-year TWFE exhibits a +9.2% staggered-timing placebo artifact that "
        f"vanishes under Retraction Year × Year FE."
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
            "Online supplementary tables (Tables S1–S3) are provided in supplementary_JOI.docx, and submission "
            "highlights in highlights_JOI.txt."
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


def build_supplementary_joi(data_dir: Path, out_path: Path) -> Path:
    het_fine = pd.read_csv(data_dir / "table_het_fine_v4.csv")
    flex_all = pd.read_csv(data_dir / "table_flex_full_coefs_v4.csv")
    m5_df = pd.read_csv(data_dir / "table_m5_recovered_vs_natural.csv")

    doc = _setup_doc()
    tp = doc.add_paragraph()
    tr = tp.add_run("Online Supplementary Material: Tables S1–S3")
    tr.bold = True
    tr.font.size = Pt(14)

    add_manuscript_table(doc, _format_reg_df(het_fine), "Table S1  Fine-grained 5-way retraction reason and 4-way discipline heterogeneity (Pair × Year FE)")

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
    add_manuscript_table(doc, flex_clean, "Table S2  Full 23-covariate estimates from the saturated mechanism & cohort-age model (N = 40,429)")

    m5_clean = m5_df.rename(
        columns={
            "Group": "Match Source",
            "N_Pairs": "N pairs",
            "Treated_Win_Mean": "Treated mean",
            "Treated_Win_Med": "Treated med",
            "Control_Win_Mean": "Control mean",
            "Control_Win_Med": "Control med",
            "Window_VR": "Var ratio",
            "Share_Article_Pct": "% Article",
            "Share_BioClinical_Pct": "% Bio/Clin",
            "Share_Slow_Lag_Pct": "% Slow lag",
        }
    )
    add_manuscript_table(doc, m5_clean, "Table S3  Comparison of naturally matched (N = 2,995) vs. targeted-bracket recovered (N = 179) pairs")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return out_path


def main() -> None:
    data_dir = Path("outputs_v4")
    for target, fname in (("JOI", "output/manuscript_JOI.docx"), ("QSS", "output/manuscript_QSS.docx")):
        p = build_research_article(target, data_dir, Path(fname))
        print(f"Generated: {p}")
    sp = build_supplementary_joi(data_dir, Path("output/supplementary_JOI.docx"))
    print(f"Generated: {sp}")


if __name__ == "__main__":
    main()
