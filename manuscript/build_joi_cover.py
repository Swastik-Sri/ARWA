"""Generate output/cover_letter_JOI.docx addressed to the Journal of Informetrics Editor."""

from __future__ import annotations

from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt


def build_cover_letter_joi(out_path: Path) -> None:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(1.0)
        sec.bottom_margin = Inches(1.0)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(8)

    doc.add_paragraph("December 20, 2026")
    doc.add_paragraph("Editor-in-Chief\nJournal of Informetrics\nElsevier")
    doc.add_paragraph("Dear Editor,")
    doc.add_paragraph(
        "Please find enclosed our Research Article titled \"Citation responses to formal retraction and "
        "cohort-age confounding in OpenAlex: A high-dimensional PPML event-study analysis\" for "
        "consideration in the Journal of Informetrics."
    )
    doc.add_paragraph(
        "Linking Crossref Retraction Watch records to longitudinal OpenAlex citation histories across "
        "the 2012–2018 publication universe (retracted 2015–2020), we combine random within-cell control "
        "sampling with targeted cited-by-count range recovery to match 3,174 retracted articles (94.9% of "
        "eligible) 1:1 on pre-retraction trajectories (54,892 paper-years). Using Pair × Year fixed effects "
        "PPML, we estimate a 51.6% post-retraction citation drop (70.9% five years post-retraction; consistent "
        "across Q2–Q4, with −23.6% floor compression in Q1), diagnose a +9.2% staggered-timing placebo artifact "
        "in calendar-year TWFE that disappears under Retraction Year × Year FE, audit 765 citing works (4.6% "
        "notices, 9.5% self-citations), and show via sequential VIF diagnostics (VIF ≤ 2.23) that apparent "
        "retraction-lag gaps are confounded by article age and retraction cohort."
    )
    doc.add_paragraph(
        "This study fits the Journal of Informetrics' focus on quantitative citation analysis, "
        "econometric modeling of bibliometric count data, and open scholarly infrastructure benchmarks. "
        "All data are publicly available and all analysis code is archived at https://github.com/Swastik-Sri/ARWA. "
        "I confirm that the manuscript is original, has not been published previously, is not under "
        "consideration elsewhere, and has no competing financial or personal interests."
    )
    doc.add_paragraph("Suggested reviewers: TODO — AUTHOR TO FILL (2–3 potential reviewers)")
    doc.add_paragraph(
        "Thank you for your time and consideration.\n\n"
        "Sincerely,\n"
        "Swastik Srivastava\n"
        "Department of Electrical Engineering, Dayalbagh Educational Institute, Agra, India\n"
        "srivastavaswastik90@gmail.com | ORCID: https://orcid.org/0009-0005-8832-0280"
    )

    doc.save(out_path)
    print(f"Generated: {out_path}")


if __name__ == "__main__":
    build_cover_letter_joi(Path("output/cover_letter_JOI.docx"))
