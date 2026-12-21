"""
Build Round 5 referee-proof Research Article deliverables from primary 2,995-pair outputs_v4/:
  1. output/manuscript_JOI.docx (Main text, Elsevier Numbered [1..25])
  2. output/manuscript_QSS.docx (Fallback, APA 7th Author-Date)
  3. output/supplementary_JOI.docx (Online Supplementary Material: Tables S1-S4)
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
    "wang2015": {
        "apa": "Wang, J., & Hicks, D. (2015). Scientific teams: Self-assembly, fluidness, and interdependence. Journal of Informetrics, 9(1), 197–207. https://doi.org/10.1016/j.joi.2014.12.006",
        "in_paren": "Wang & Hicks, 2015",
        "narr": "Wang and Hicks (2015)",
        "narr_author": "Wang and Hicks",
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
    t1_raw = pd.read_csv(data_dir / "table2_primary_2995.csv")
    decomp = pd.read_csv(data_dir / "table3a_decomp_2995.csv")
    rob_main = pd.read_csv(data_dir / "table3b_robustness_2995.csv")
    m3_df = pd.read_csv(data_dir / "table6_placebo_2995.csv")
    t5_df = pd.read_csv(data_dir / "table5_lag_2995.csv")
    es_full = pd.read_csv(data_dir / "table4_es_full_2995.csv")
    es_bal = pd.read_csv(data_dir / "table4_es_bal_2995.csv")

    rob_label_map = {
        "Primary random-pool (2,576 of 2,995 pairs)": "Primary random-pool (2,565 both-surviving / 2,995 matched)",
        "Recovered-only (164 of 179 pairs, lifetime-bracket)": "Recovered-only (175 both-surviving / 179 matched, lifetime-bracket)",
        "Combined sample (2,740 of 3,174 pairs)": "Combined sample (2,740 both-surviving / 3,174 matched)",
    }
    rob_main = rob_main.copy()
    rob_main["Model"] = rob_main["Model"].replace(rob_label_map)

    # Table 1: Complete Attrition & Bookkeeping (Primary 2,995 benchmark + recovered sensitivity)
    attrition_df = pd.DataFrame(
        [
            {"Stage / Specification": "Initial 2012–2018 / 2015–2020 Retraction Watch DOIs", "Pairs / Units": "7,214 DOIs", "Observations": "—", "Exclusion / Drop Reason": "Full cohort before lag filter"},
            {"Stage / Specification": "Eligible universe (calendar lag ≥ 2 yrs)", "Pairs / Units": "3,346 DOIs", "Observations": "—", "Exclusion / Drop Reason": "2,018 lag ≤ 0; 1,850 lag = 1"},
            {"Stage / Specification": "Primary random-pool matched sample", "Pairs / Units": "2,995 pairs", "Observations": "51,738", "Exclusion / Drop Reason": "Outcome-blind 25-draw pool"},
            {"Stage / Specification": "Model 1a: TWFE PPML (primary)", "Pairs / Units": "2,834 appearing (2,565 both)", "Observations": "46,648", "Exclusion / Drop Reason": "5,090 all-zero paper FE rows"},
            {"Stage / Specification": "Model 1b: TWFE on identical Pair × Year sample", "Pairs / Units": "2,834 appearing (2,565 both)", "Observations": "37,609", "Exclusion / Drop Reason": "Retains same sample via fixef_rm=none"},
            {"Stage / Specification": "Model 1c: Journal × Year FE PPML (primary)", "Pairs / Units": "2,834 appearing (2,565 both)", "Observations": "41,658", "Exclusion / Drop Reason": "10,080 all-zero FE rows"},
            {"Stage / Specification": "Model 1d: Pair × Year FE PPML (primary)", "Pairs / Units": "2,834 appearing (2,565 both)", "Observations": "37,609", "Exclusion / Drop Reason": "14,129 both-zero pair-year/paper rows"},
            {"Stage / Specification": "Recovered sensitivity (+179 lifetime-bracket)", "Pairs / Units": "178 appearing (175 both)", "Observations": "2,820", "Exclusion / Drop Reason": "334 all-zero rows (3,154 raw PYs)"},
            {"Stage / Specification": "Combined sample Pair × Year FE (3,174 pairs)", "Pairs / Units": "3,012 appearing (2,740 both)", "Observations": "40,429", "Exclusion / Drop Reason": "14,463 separated rows (54,892 raw PYs)"},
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

    def _fmt_p(p: float) -> str:
        if pd.isna(p):
            return "—"
        return "<0.001" if p < 0.001 else f"{p:.3f}"

    es_rows = []
    for rf, rb in zip(es_full.itertuples(), es_bal.itertuples()):
        k = int(rf.rel_time)
        if k == -1:
            es_rows.append(
                {
                    "k": k,
                    "Full Beta (SE)": "0.000 (—)",
                    "Full p": "—",
                    "Full IRR": "1.000",
                    "Bal. Beta (SE)": "0.000 (—)",
                    "Bal. p": "—",
                    "Bal. IRR": "1.000",
                }
            )
        else:
            es_rows.append(
                {
                    "k": k,
                    "Full Beta (SE)": f"{rf.Beta:.3f} ({rf.SE:.3f})",
                    "Full p": _fmt_p(rf.P_value),
                    "Full IRR": f"{rf.IRR:.3f}",
                    "Bal. Beta (SE)": f"{rb.Beta:.3f} ({rb.SE:.3f})",
                    "Bal. p": _fmt_p(rb.P_value),
                    "Bal. IRR": f"{rb.IRR:.3f}",
                }
            )
    t4_es = pd.DataFrame(es_rows)

    t5_clean = pd.DataFrame(
        [
            {
                "Specification": str(r["Specification"]).replace(" x ", " × "),
                "Slow / Lag Coef (SE)": f"{r['Beta']:.3f} ({r['SE']:.3f})",
                "p-value": "<0.001" if r["p_value"] < 0.001 else f"{r['p_value']:.3f}",
                "VIF": "—" if pd.isna(r["VIF"]) else f"{r['VIF']:.2f}",
                "N obs": int(r["N_Obs"]),
            }
            for _, r in t5_df.iterrows()
        ]
    )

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

    # Abstract (<=250 words; primary 2,995 benchmark + recovered sensitivity + delta-method bound + weighted audit)
    add_heading_black(doc, "Abstract", level=1)
    abstract_text = (
        "Measuring how citation trajectories respond to formal retraction notices is complicated by "
        "zero-inflated counts, skewed tails, and staggered timing. Linking Crossref Retraction Watch "
        "(December 8, 2026) to OpenAlex across 2012–2018 publications (retracted 2015–2020; N = 3,346 with "
        "lag ≥ 2 years), our primary outcome-blind random-pool match pairs 2,995 retracted articles 1:1 on "
        "pre-retraction trajectories (51,738 paper-years); adding 179 pairs recovered via 2026 lifetime "
        "cited-by-count brackets yields 3,174 pairs (54,892 paper-years) as a sensitivity check. Under Pair "
        "× Year fixed effects PPML on the primary sample, citations fall by 52.6% (β = −0.746, p < 0.001), "
        "52.8% for strict article–article pairs, 62.1% excluding partial retraction year k = 0, and 51.6% in "
        "the combined sample (vs. 45.1% in the 179 lifetime-conditioned pairs; z = 1.58, p = 0.113). Bottom-"
        "quartile Q1 papers show a non-significant −14.4% drop (p = 0.328) due to floor compression versus "
        "−46.8% to −54.0% across Q2–Q4. Balanced-panel pre-trends exhibit minor leakage (placebo β = −0.049, "
        "p = 0.040; TWFE +7.8%, p = 0.001 from cross-cohort calendar-year pooling), yet a covariance-"
        "propagated linear pre-trend extrapolation leaves a −61.3% net drop at year +5 (z = −9.94). Exact-"
        "month lag within (PubYear × RetYear) cells breaks the APC identity with statistically inconclusive "
        "estimates (p = 0.127–0.454). A post-stratified audit of 810 citing works yields 4.7% retraction-"
        "notice and 8.8% self-citations."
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
        f"decompose the TWFE–Pair × Year FE divergence, diagnose a +7.8% cross-cohort calendar-year pooling "
        f"sign-flip in the TWFE placebo, and construct a covariance-propagated linear pre-trend sensitivity "
        f"bound inspired by {ct.narr('rambachan2023')}. Third, we examine the Age–Period–Cohort (APC) identity "
        f"between publication year, retraction year, and calendar lag, showing that calendar-lag differences are "
        f"substantially attenuated by publication-cohort controls and cannot be cleanly separated from cohort-age "
        f"effects, while within-(PubYear × RetYear) exact-month tests remain statistically inconclusive."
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
        f"{ct.paren('ortega2024', 'culbert2025')}. Within the informetrics literature, fixed-effects Poisson "
        f"models have been applied to scientific team dynamics {ct.paren('wang2015')} and panel "
        f"negative-binomial regressions to citation-based self-citation incentives {ct.paren('abramo2021')}, "
        f"building on {ct.narr('silva2006')} and {ct.narr('correia2020')}, while {ct.narr('abadie2022')} "
        f"formalized pair-clustered inference after matching without replacement."
    )

    # 3. Data and methods
    add_heading_black(doc, "3. Data and methods", level=1)
    doc.add_paragraph(
        f"We link the Crossref Retraction Watch snapshot (December 8, 2026; 74,408 rows) to OpenAlex "
        f"counts_by_year histories {ct.paren('priem2022')}. Filtering to 2012–2018 research articles retracted "
        f"in 2015–2020 yields 7,214 unique DOIs: 2,018 with calendar lag ≤ 0 years, 1,850 with lag = 1 year, "
        f"and 3,346 with lag ≥ 2 years (ensuring at least two pre-retraction years and five post-retraction "
        f"years through 2025). Direct inspection of 2012–2015 works confirms zero left-truncation in OpenAlex "
        f"counts_by_year. Within each (journal, publication year) cell, we first draw an outcome-blind random "
        f"sample of up to 25 non-retracted type:article works and match 1:1 without replacement by minimizing "
        f"year-by-year L1 trajectory distance within caliper max(3, 0.5 × pre-retraction citations in k ∈ [−3, −1]), "
        f"yielding our primary uncontaminated sample of 2,995 pairs (51,738 paper-years; 1,086 fast lag = 2 and "
        f"1,909 slow lag ≥ 3 pairs). For initially unmatched high-cited papers, we also ran 314 targeted OpenAlex "
        f"bracket queries ([0.4×C, 1.6×C + 5]) where C is the paper's 2026 lifetime cited_by_count, recovering "
        f"179 additional pairs (combined 3,174 pairs, 54,892 paper-years; Table 1). Because filtering on 2026 "
        f"lifetime citations conditions on post-treatment outcomes—risking selection of slower-growing controls—"
        f"all primary analyses use the 2,995 random-pool sample, with the 179 recovered pairs and combined sample "
        f"evaluated in Table 3B and Table S4."
    )
    doc.add_paragraph(
        f"In the primary 2,995-pair random-pool sample, 100% of OpenAlex controls are tagged type:article, whereas "
        f"treated records comprise 2,822 article (94.2%) and 173 non-article works (5.8%: 64 retraction, 58 review, "
        f"18 book-review, 17 reference-entry, and 16 other types); we therefore report strict article–article "
        f"restrictions in Table 3B (2,822 random-pool pairs). Pre-retraction central tendencies in the 2,995-pair "
        f"benchmark are closely balanced (k ∈ [−3, −1]: treated mean 9.34, SD 36.36, median 4 vs. control mean "
        f"8.20, SD 23.93, median 3; SMD = 0.037; cumulative pre-retraction mean 12.05 vs. 10.36; SMD = 0.038), "
        f"though variance ratios (2.31 window; 2.25 cumulative) exceed 2.0 due to right-tail skew (Table S3). To "
        f"audit OpenAlex counts_by_year contamination, we drew a stratified random sample of 100 matched "
        f"retracted articles (50 fast lag = 2; 50 slow lag ≥ 3; random seed 42) from the 2,995 primary pool "
        f"and retrieved all 810 OpenAlex citing works in k ∈ {{0, +1}} (393 fast, 417 slow). Retraction/erratum "
        f"notices were flagged when citing work.type ∈ {{'erratum', 'retraction'}} or lowercase title contained "
        f"'retract', 'erratum', or 'corrigendum'; manual inspection of all 36 flagged titles confirmed zero false "
        f"positives (31 type:retraction, 4 type:erratum, and 1 editorial retraction notice). Self-citations were "
        f"flagged by non-empty overlap of OpenAlex author.id sets between cited and citing works. Because equal "
        f"50/50 sampling overweights fast retractions relative to their 36.3% population share (1,086/2,995), we "
        f"compute post-stratified population-weighted shares and 1,000-replicate stratified paper-cluster "
        f"bootstrap 95% CIs: retraction/erratum notices account for 4.7% weighted (cluster bootstrap 95% CI "
        f"[2.8%, 7.9%]; unweighted 36/810 = 4.4%, [2.7%, 7.2%]) and author self-citations account for 8.8% "
        f"weighted (cluster bootstrap 95% CI [5.2%, 13.8%]; unweighted 73/810 = 9.0%, [5.3%, 13.9%]). "
        f"Five-way retraction reason and four-way subject classifications are detailed with full heterogeneity "
        f"estimates in Table S1."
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
        f"Table 1 traces sample attrition across all specifications, and Table 2 summarizes citation distributions "
        f"in the primary 2,995-pair random-pool sample (combined 3,174-pair statistics appear in Table S4). "
        f"Table 3A decomposes the 10.9-point gap between TWFE (−41.7%, N = 46,648) and Pair × Year FE (−52.6%, "
        f"N = 37,609; 2,834 appearing pairs, of which 2,565 pairs have both members non-separated and contribute "
        f"18,449 two-member pair-years): re-estimating TWFE on the identical non-separated Pair × Year sample "
        f"(Model 1b via fixef_rm='none') yields −42.4% (N = 37,609), proving separation explains just 0.8 points, "
        f"Journal × Year FE explains 6.3 points (−48.7%, N = 41,658), and within-pair shocks explain 3.8 points. "
        f"Table 3B reports sample-split and robustness checks: in the primary uncontaminated random-pool sample, "
        f"citations fall by 52.6% (β = −0.746, p < 0.001), whereas the 179 lifetime-recovered pairs yield −45.1% "
        f"(β = −0.600, p < 0.001). In a formal pooled interaction test, the recovered-versus-random difference is "
        f"β = +0.146 (SE = 0.092, z = 1.58, p = 0.113)—directionally consistent with post-treatment conditioning "
        f"bias and compositional skew toward higher-impact Bio/Clinical articles (Table S3), rather than proving "
        f"bias in isolation. Restricting strictly to article–article pairs yields −52.8% (2,822 matched pairs, "
        f"N = 35,793); dropping partial retraction year k = 0 sharpens the penalty to −62.1% (N = 32,435); and "
        f"top-1% trimming yields −53.0% (N = 37,071). Quartile stratification confirms uniform −46.8% to −54.0% "
        f"declines across Q2–Q4 versus a non-significant −14.4% drop (p = 0.328) in bottom-quartile Q1 due to "
        f"floor compression. Disaggregated 5-way reason and 4-way discipline interactions are all non-significant "
        f"(p ≥ 0.116; Table S1)."
    )

    add_manuscript_table(
        doc,
        attrition_df,
        "Table 1  Sample attrition and estimation-sample bookkeeping",
        note="Note: Primary Pair × Year FE (N = 37,609) retains 2,834 appearing pairs (2,565 both-surviving pairs = 36,898 rows plus 711 single-member rows). Model 1b retains the exact same 37,609-row sample via fixef_rm='none'; 145 paper singletons contribute zero likelihood score."
    )
    add_manuscript_table(doc, t1, "Table 2  Summary statistics: retracted vs. matched control papers (primary random-pool sample, N = 2,995 pairs)")
    add_manuscript_table(doc, _format_reg_df(decomp), "Table 3A  PPML specification decomposition across fixed-effects structures (primary 2,995 sample)")
    add_manuscript_table(
        doc,
        _format_reg_df(rob_main),
        "Table 3B  Sample-split (random-pool vs. recovered), article-only, Drop k = 0, and quartile robustness",
        note="Note: Primary-sample quartiles Q1–Q4 sum to 37,608 observations rather than 37,609 because one boundary observation is separated under within-quartile singleton partitioning."
    )

    doc.add_paragraph(
        f"Fig. 1 and Table 4 report primary Pair × Year FE event-study estimates (N = 37,609). In the full "
        f"primary sample, pre-retraction leads are non-significant (k = −3: +0.021, p = 0.589; k = −2: +0.029, "
        f"p = 0.184; Wald p = 0.372); in the balanced lag ≥ 3 panel (N = 25,407; 1,909 matched pairs), k = −3 is "
        f"+0.072 (p = 0.031) and k = −2 is +0.036 (p = 0.078; Wald p = 0.082). Inspired by {ct.narr('rambachan2023')} "
        f"(as a linear extrapolation sensitivity check rather than the full Δ^SD(M) breakdown set), projecting "
        f"the balanced pre-trend slope (−0.0359/yr from k = −3 to k = −1) six years forward to k = +5 gives "
        f"−0.216 of counterfactual drift; subtracting this drift from k = +5 (−1.164, SE = 0.048) leaves a net "
        f"penalty of −0.949 (IRR = 0.387, −61.3%; covariance-propagated delta-method SE = 0.095 via gradient "
        f"[+3, +1] with Cov(β_−3, β_+5) = −0.00053, r = −0.33, z = −9.94, p < 0.001)."
    )
    fig1_path = data_dir / "figure1_2995.png"
    if fig1_path.exists():
        p_f1 = doc.add_paragraph()
        p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_f1.add_run().add_picture(str(fig1_path), width=Inches(5.6))
        p_f1c = doc.add_paragraph()
        p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1c = p_f1c.add_run("Fig. 1  Pair × Year FE event-study PPML estimates (primary random-pool sample, N = 37,609)")
        r_f1c.italic = True
        r_f1c.font.size = Pt(10.5)

    add_manuscript_table(doc, t4_es, "Table 4  Dynamic Pair × Year FE event-study coefficients: primary full vs. balanced (lag ≥ 3) panel")

    # 4.1 Corrected APC Interpretation + Within-Cell Exact-Month Lag
    add_heading_black(doc, "4.1 Retraction lag, APC collinearity, and within-cell exact-month tests", level=2)
    doc.add_paragraph(
        f"Table 5 examines why unadjusted comparisons in the primary sample (Fig. 2) show smaller drops for "
        f"slow retractions (β = +0.331, SE = 0.105, p = 0.002; −63.7% fast lag = 2 vs. −49.4% slow lag ≥ 3). "
        f"Adding publication-year FE alone (Model 2) reduces the slow-lag coefficient to +0.205 (p = 0.002), and "
        f"controlling for publication-year FE plus pre-citation quartiles (Model 2b) leaves a significant +0.268 "
        f"(p < 0.001) within-cohort gap. Conversely, retraction-year FE alone (Model 3) leaves Slow unchanged "
        f"(+0.335, p = 0.002). Entering both PubYear FE and RetYear FE simultaneously (Models 4–5; saturated "
        f"mechanism estimates in Table S2) reduces Slow "
        f"to +0.105–0.152 (p = 0.070–0.200); however, because calendar lag satisfies the exact Age–Period–Cohort "
        f"(APC) identity Lag ≡ RetYear − PubYear, unrestricted PubYear FE + RetYear FE absorbs 100% of any "
        f"linear lag gradient regardless of the binary indicator's VIF (2.16–2.24). To break the APC identity, "
        f"Models 6a–6b exploit exact day/month-level variation in OriginalPaperDate and RetractionDate within "
        f"identical (PubYear × RetYear) cells (within-cell exact-lag SD = 4.89 months across all 2,995 pairs). "
        f"Crucially, because every RetYear − PubYear ≥ 3 paper has exact lag ≥ 25 months, Model 6b (Exact lag > 24 "
        f"months) draws identifying variation exclusively from the 1,086 calendar lag = 2 pairs (428 pairs > 24 "
        f"months vs. 658 pairs ≤ 24 months). Within cells, both continuous exact lag (β = +0.047/yr, SE = 0.063, "
        f"95% CI [−0.076, +0.170], p = 0.454) and >24-month lag (β = +0.239, SE = 0.157, 95% CI [−0.068, +0.546], "
        f"p = 0.127) are imprecisely estimated and statistically inconclusive."
    )
    add_manuscript_table(
        doc,
        t5_clean,
        "Table 5  Retraction-lag diagnostics: cohort controls, citation quartiles, and within-(PubYear × RetYear) exact-month lag (primary sample)",
        note="Note: Models 6a–6b include full Post × Retracted × (PubYear × RetYear) cell interaction fixed effects alongside paper and Pair × Year FEs. Model 6a (95% CI [−0.076, +0.170]) uses all 2,995 pairs; Model 6b (95% CI [−0.068, +0.546]) is identified solely inside the 1,086 calendar lag = 2 pairs (428 pairs > 24 months vs. 658 pairs ≤ 24 months)."
    )

    fig2_path = data_dir / "figure2_2995.png"
    if fig2_path.exists():
        p_f2 = doc.add_paragraph()
        p_f2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_f2.add_run().add_picture(str(fig2_path), width=Inches(5.6))
        p_f2c = doc.add_paragraph()
        p_f2c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f2c = p_f2c.add_run("Fig. 2  Unadjusted Pair × Year FE event-study curves by calendar lag (primary sample: lag = 2 vs. lag ≥ 3)")
        r_f2c.italic = True
        r_f2c.font.size = Pt(10.5)

    # 4.2 Placebo Test & TWFE Sign-Flip Diagnosis + Fig. 3
    add_heading_black(doc, "4.2 Placebo falsification and diagnosis of the TWFE sign-flip", level=2)
    doc.add_paragraph(
        f"Table 6 and Fig. 3 evaluate a placebo reassignment at k ≥ −2 strictly within pre-retraction years "
        f"k ∈ [−3, −1] on the primary balanced lag ≥ 3 panel. Under Pair × Year FE, the placebo estimate is small "
        f"but statistically significant (β = −0.049, SE = 0.024, p = 0.040, N = 7,864), indicating minor residual "
        f"pre-trend leakage consistent with the k = −3 lead (+0.072, p = 0.031) in Table 4. By contrast, "
        f"calendar-year TWFE yields an opposite-signed, highly significant +7.8% placebo (β = +0.075, SE = 0.023, "
        f"p = 0.001, N = 9,525). Because every retracted article is paired with a never-treated control, there are "
        f"no 'already-treated as control' forbidden comparisons in the classical Goodman–Bacon sense; instead, the "
        f"+7.8% TWFE artifact stems from cross-cohort calendar-year shock pooling: within k ∈ [−3, −1], earlier "
        f"calendar years disproportionately hold k = −3 observations (fake_post = 0) while later calendar years "
        f"hold k = −1 observations (fake_post = 1), confounding fake_post with calendar-year shifts across cohorts. "
        f"Adding Retraction Year × Year FE alone immediately reverses TWFE to −0.054 (p = 0.011, N = 9,525), "
        f"matching Pair × Year FE (−0.049), while PubYear × Year FE removes the positive jump (−0.031, p = 0.165) "
        f"and Cohort (Pub × Ret) × Year FE yields −0.053 (p = 0.021)."
    )
    add_manuscript_table(
        doc,
        m3_clean,
        "Table 6  Placebo falsification test and staggered-timing diagnosis of the TWFE sign-flip (primary balanced sample)",
        note="Note: Between TWFE + Cohort × Year FE (N = 9,525) and Pair × Year FE (N = 7,864), 1,661 rows are dropped because they correspond to separated both-zero pair-years within k ∈ [−3, −1]."
    )

    fig3_path = data_dir / "figure3_placebo_2995.png"
    if fig3_path.exists():
        p_f3 = doc.add_paragraph()
        p_f3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_f3.add_run().add_picture(str(fig3_path), width=Inches(5.6))
        p_f3c = doc.add_paragraph()
        p_f3c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f3c = p_f3c.add_run("Fig. 3  Pre-retraction placebo PPML estimates across fixed-effects specifications (primary balanced sample)")
        r_f3c.italic = True
        r_f3c.font.size = Pt(10.5)

    # 5. Discussion
    add_heading_black(doc, "5. Discussion", level=1)
    doc.add_paragraph(
        f"In the outcome-blind random-pool benchmark (2,995 pairs), formal retraction triggers a −52.6% overall "
        f"citation response and −62.1% once partial retraction-year exposure (k = 0) is excluded—bringing "
        f"open-data OpenAlex estimates directly in line with the 60–70% proprietary Web of Science declines "
        f"reported by {ct.narr('lu2013')}. By contrast, the 179 pairs recovered via 2026 lifetime cited-by-count "
        f"brackets yield −45.1% (difference p = 0.113), illustrating how post-treatment conditioning plus skewness "
        f"toward higher-impact fields can soften measured penalties. Our post-stratified audit of 810 citing "
        f"works confirms that retraction notices (4.7%, cluster bootstrap 95% CI [2.8%, 7.9%]) and self-citations "
        f"(8.8%, [5.2%, 13.8%]) account for modest shares of immediate k ∈ {{0, +1}} citations. Quartile splits "
        f"reveal uniform −46.8% to −54.0% declines across Q2–Q4 versus a non-significant −14.4% drop in Q1 "
        f"(p = 0.328): because 38.8% of treated pre-retraction observations in the primary sample already equal "
        f"zero citations—and 9,136 of 12,935 raw Q1 paper-years (70.6%) drop due to both-zero separation—low-cited "
        f"articles experience floor compression and minimal identifying headroom for proportional declines."
    )
    doc.add_paragraph(
        f"Comparing Table 5 and Table 6 clarifies how distinct cohort margins govern different biases. In Table 5, "
        f"publication-year FE reduces the raw slow-lag gap (+0.331 → +0.205; +0.268 with quartiles) because lag "
        f"correlates with article age along the citation life cycle, whereas retraction-year FE leaves it unchanged "
        f"(+0.335). Entering PubYear FE + RetYear FE together runs into the calendar-year APC identity; when "
        f"exact-month variation is used inside (PubYear × RetYear) cells, Models 6a–6b yield imprecisely "
        f"estimated, statistically inconclusive differences (p = 0.127–0.454), especially for Model 6b which is "
        f"identified solely inside lag = 2 cells, rather than proving the absence of true lag effects. Conversely, "
        f"in Table 6, PubYear × Year FE removes the positive jump (−0.031, p = 0.165), while Retraction Year × Year "
        f"FE drives the fuller reversal to −0.054 (p = 0.011), confirming that cross-cohort calendar-year pooling "
        f"across retraction cohorts drives the TWFE sign reversal."
    )
    add_heading_black(doc, "5.1 Limitations", level=2)
    doc.add_paragraph(
        f"First, retraction timing is non-random, so our estimates capture the citation response to formal "
        f"retraction conditional on being retracted rather than the causal effect of underlying misconduct; "
        f"a modest pre-retraction drift (β = −0.049, p = 0.040) remains detectable in the balanced placebo test, "
        f"though covariance-propagated linear extrapolation still leaves a −61.3% net penalty at k = +5 (z = −9.94). "
        f"Second, caliper matching excludes highly cited unmatched outliers, variance ratios exceed 2.0 (2.25–2.31), "
        f"and recovered sensitivity pairs skew toward Bio/Clinical articles (Table S3). Third, OpenAlex coverage "
        f"differs modestly from Web of Science and Scopus {ct.paren('ortega2024', 'culbert2025')}, aggregate counts "
        f"do not separate critical from unaware citations {ct.paren('barilan2017', 'hsiao2021')}, and within-cell "
        f"exact-month lag tests lack power to resolve modest lag gradients."
    )

    # 6. Conclusions
    add_heading_black(doc, "6. Conclusions", level=1)
    doc.add_paragraph(
        f"Across 2,995 outcome-blind matched pairs linking Crossref Retraction Watch to OpenAlex (with 179 "
        f"recovered pairs analyzed separately), Pair × Year FE PPML models document a 52.6% post-retraction "
        f"citation decline (62.1% excluding k = 0) across Q2–Q4, floor compression in Q1 (−14.4%, p = 0.328), "
        f"and a −61.3% net penalty at year +5 after covariance-propagated linear pre-trend extrapolation. "
        f"Within-(PubYear × RetYear) exact-month tests yield statistically inconclusive lag differences "
        f"(p = 0.127–0.454) due to reduced identifying variation rather than establishing null lag effects, while "
        f"calendar-year TWFE exhibits a +7.8% cross-cohort placebo bias eliminated by Retraction Year × Year FE."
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
            "Online supplementary tables (Tables S1–S4) are provided in supplementary_JOI.docx."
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
    het_fine = pd.read_csv(data_dir / "table_s1_het_2995.csv")
    flex_all = pd.read_csv(data_dir / "table_flex_full_coefs_v4.csv")
    m5_df = pd.read_csv(data_dir / "table_m5_recovered_vs_natural.csv")
    t2_comb = pd.read_csv(data_dir / "table_s4_summary_3174.csv").rename(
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
    )
    t2_comb["Median"] = t2_comb["Median"].apply(lambda v: f"{v:.0f}")

    doc = _setup_doc()
    tp = doc.add_paragraph()
    tr = tp.add_run("Online Supplementary Material: Tables S1–S4")
    tr.bold = True
    tr.font.size = Pt(14)

    add_manuscript_table(doc, _format_reg_df(het_fine), "Table S1  Fine-grained 5-way retraction reason and 4-way discipline heterogeneity (primary 2,995 sample, Pair × Year FE)")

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
    add_manuscript_table(doc, flex_clean, "Table S2  Full 23-covariate estimates from the saturated mechanism & cohort-age model (combined sample, N = 40,429)")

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
    add_manuscript_table(doc, t2_comb, "Table S4  Combined-sample summary statistics (N = 3,174 pairs, 54,892 paper-years)")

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
