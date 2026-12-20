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
        "Please find enclosed our Research Article titled \"Post-retraction citation dynamics and "
        "retraction-lag heterogeneity in OpenAlex: A Poisson pseudo-maximum likelihood event-study "
        "analysis\" for consideration in the Journal of Informetrics."
    )
    doc.add_paragraph(
        "Linking the full eligible 2012–2018 Crossref Retraction Watch universe to longitudinal "
        "citation histories in OpenAlex (2,995 trajectory- and caliper-matched pairs; 51,738 "
        "paper-years), we estimate a 52.2% overall post-retraction citation reduction (72.0% by year +5) "
        "with flat pre-trends (Wald p = 0.749) and a null placebo test (p = 0.066). Crucially, we "
        "document a substantial asymmetry by retraction lag: fast retractions (lag = 2 years) suffer a "
        "64.2% citation drop compared with 48.9% for slow retractions (> 2 years), a gap that persists "
        "across overlapping cohorts and pre-period restrictions."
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
