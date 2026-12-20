"""
Generate output/highlights_JOI.docx (Elsevier Highlights: 3-5 bullets, <=85 chars each)
and output/cover_letter_QSS.docx (one-page cover letter for QSS) from outputs_v2/.
"""

from __future__ import annotations

from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt


def build_highlights_joi(out_path: Path) -> None:
    bullets = [
        "Links full 2012–2018 Retraction Watch universe (2,995 pairs) to OpenAlex.",
        "Pair-by-year PPML shows a 52.2% post-retraction citation drop (IRR = 0.478).",
        "Trajectory matching achieves flat pre-trends (Wald p = 0.749, SMD = 0.035).",
        "Slow retractions (>2 yrs) incur a significantly smaller penalty than fast ones.",
        "Fully reproducible open-data pipeline without proprietary license costs.",
    ]
    for b in bullets:
        assert len(b) <= 85, f"Highlight exceeds 85 chars ({len(b)}): {b}"

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)

    h = doc.add_paragraph()
    r = h.add_run("Highlights")
    r.bold = True

    for b in bullets:
        doc.add_paragraph(b, style="List Bullet")

    doc.save(out_path)
    print(f"Generated: {out_path}")


def build_cover_letter_qss(out_path: Path) -> None:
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

    doc.add_paragraph("December 11, 2026")
    doc.add_paragraph("Editorial Board\nQuantitative Science Studies\nMIT Press")
    doc.add_paragraph("Dear Editors,")
    doc.add_paragraph(
        "Please find enclosed our manuscript titled \"Post-retraction citation dynamics in OpenAlex: "
        "A Poisson pseudo-maximum likelihood event-study analysis\" for consideration in Quantitative Science Studies."
    )
    doc.add_paragraph(
        "Prior empirical evaluations of the post-retraction citation penalty have largely relied on proprietary "
        "citation databases such as Web of Science or Microsoft Academic Graph. In this study, we link Crossref "
        "Retraction Watch records to longitudinal annual citation histories in OpenAlex to construct a "
        "caliper-matched panel of 1,384 retracted articles (published 2012–2018, retracted 2015–2020) and 1,384 "
        "randomly sampled non-retracted controls matched within the same journal and publication year (SMD = 0.031). "
        "Using two-way fixed effects Poisson Pseudo-Maximum Likelihood (PPML) event-study regressions with "
        "pair-clustered standard errors, we estimate an overall 40.8% post-retraction citation reduction "
        "(β = −0.524, SE = 0.059, p < 0.001; IRR = 0.592) that deepens monotonically from 5.4% in the retraction "
        "year to 74.3% five years post-retraction, alongside a null pair-by-year placebo falsification test (p = 0.806)."
    )
    doc.add_paragraph(
        "I confirm that this manuscript is original, has not been published previously, and is not under "
        "consideration for publication elsewhere. All data are publicly available, and the full analysis code "
        "will be archived at PUBLIC_REPO_URL_TO_BE_FILLED."
    )
    doc.add_paragraph("Potential reviewers (optional): TO BE FILLED")
    doc.add_paragraph(
        "Thank you for your time and consideration.\n\n"
        "Sincerely,\n"
        "Swastik Srivastava\n"
        "AFFILIATION TO BE FILLED\n"
        "EMAIL TO BE FILLED | ORCID TO BE FILLED"
    )

    doc.save(out_path)
    print(f"Generated: {out_path}")


if __name__ == "__main__":
    build_highlights_joi(Path("output/highlights_JOI.docx"))
    build_cover_letter_qss(Path("output/cover_letter_QSS.docx"))
