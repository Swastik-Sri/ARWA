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

    doc.add_paragraph("December 22, 2026")
    doc.add_paragraph("Editor-in-Chief\nJournal of Informetrics\nElsevier")
    doc.add_paragraph("Dear Editor,")
    doc.add_paragraph(
        "Please find enclosed our Research Article titled \"Post-retraction citation dynamics, venue "
        "publishing models, and cohort-age confounding: High-dimensional PPML event-study evidence from "
        "Crossref Retraction Watch and OpenAlex\" for consideration in the Journal of Informetrics."
    )
    doc.add_paragraph(
        "Linking Crossref Retraction Watch records to longitudinal OpenAlex citation histories across "
        "the 2012–2018 publication universe (retracted 2015–2020), all primary analyses evaluate our "
        "outcome-blind random-pool match of 2,995 retracted articles (51,738 paper-years), alongside a "
        "sensitivity split of 179 pairs recovered via 2026 lifetime cited-by-count brackets and a tight "
        "≤20% variance-balanced caliper (2,456 pairs; VR = 1.08). Under Pair × Year fixed effects PPML on "
        "the primary sample, citations fall by 52.6% (52.8% article–article; 62.1% excluding k = 0; −51.8% "
        "under the tight caliper with null pre-trends Wald p = 0.462 and null placebo p = 0.284), versus "
        "45.1% in the lifetime-conditioned subset (p = 0.113). We further uncover a 10.2-percentage-point "
        "publishing-model divergence—open-access journals incur −44.2% vs. −54.4% in subscription/hybrid "
        "journals (p = 0.003; p = 0.011 under full saturated controls including mega-journal dummies, alongside "
        "21.6% vs. 6.8% immediate self-citations)—diagnose a +7.8% cross-cohort pooling placebo bias in "
        "calendar-year TWFE eliminated by Retraction Year × Year FE, compute a covariance-propagated −61.3% "
        "year +5 linear pre-trend bound (z = −9.94), and break the APC identity via within-cell exact-month lag."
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
