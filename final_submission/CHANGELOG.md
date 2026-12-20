# Final Submission Preparation CHANGELOG

## Deliverables Produced
- `output/manuscript_JOI.docx` — **Primary target**: *Journal of Informetrics* (Elsevier), full Research Article format, Elsevier Numbered (`[1]`, `[1, 2]`, `[1–3]`), CRediT authorship contribution statement, Declaration of competing interest, Ethics approval, and Data availability.
- `output/manuscript_QSS.docx` — **Fallback target**: *Quantitative Science Studies* (MIT Press), full Research Article format, APA 7th Edition author–date citations and alphabetical reference list.
- `output/cover_letter_JOI.docx` — One-page cover letter addressed to the *Journal of Informetrics* Editor-in-Chief (with `Suggested reviewers: TODO`).
- `output/highlights_JOI.txt` — 5 Elsevier Highlights bullets (each 74–81 characters, strictly ≤ 85 characters), foregrounding the retraction-lag finding.

---

## Changes Made in This Finalization Pass

1. **Repositioned as a Full Research Article**
   - Added **Section 1.1 (`Contribution`)** explicitly distinguishing this study from Lu et al. (2013), Azoulay et al. (2017), and Bar-Ilan & Halevi (2019) on two fronts: (a) full-universe open-data replication (Crossref Retraction Watch + OpenAlex), and (b) causal heterogeneity in the post-retraction penalty by retraction lag (carefully framed as "to our knowledge, among the cited studies" rather than overclaiming).
   - Expanded **Section 5 (`Discussion`)** and **Section 5.1 (`Alternative explanations and limitations`)** to unpack mechanisms behind the retraction-lag asymmetry (rapid detection of egregious errors/stronger field signal vs. citation-network entrenchment for slow retractions) alongside selection caveats (non-random assignment of retraction lag, exclusion of 351 mostly high-citation outlier papers, and OpenAlex `counts_by_year` inclusion of self-citations/retraction notices).

2. **Fixed Carried-Over Defects & Verified Internal Consistency**
   - **`Keywords:` spacing**: Verified `'Keywords: Retraction...'` in both `manuscript_JOI.docx` and `manuscript_QSS.docx` (no stray space before colon).
   - **Citation-style consistency**: Verified `JOI` uses Elsevier Numbered `[1]`–`[15]` throughout with matching numbered reference list; `QSS` uses APA 7th author–date throughout with matching alphabetical reference list.
   - **Abstract length**: Verified **211 words** (strictly ≤ 250-word Elsevier JOI limit).
   - **Table 1 totals**: `7,899 + 17,970 = 25,869` paper-years per group (`51,738` total across `2,995` pairs).
   - **Hand Spot-Checks of IRR → % Change**:
     - TWFE (`β = −0.526280`): $\exp(-0.526280) = 0.5908 \rightarrow -40.9\%$ (matches Table 2: `-40.9%`).
     - Pair × Year FE (`β = −0.738536`): $\exp(-0.738536) = 0.4778 \rightarrow -52.2\%$ (matches Table 2: `-52.2%`).
     - Fast lag = 2 yrs (`β = −1.027532`): $\exp(-1.027532) = 0.3579 \rightarrow -64.2\%$ (matches Table 2: `-64.2%`).
     - Slow lag > 2 yrs (`β = −1.027532 + 0.357054 = −0.670478`): $\exp(-0.670478) = 0.5115 \rightarrow -48.9\%$ (matches Abstract, Section 4, Table 2 note: `-48.9%`).
     - Event study $k = +5$ (`β = −1.273414`): $\exp(-1.273414) = 0.2799 \rightarrow -72.0\%$ (matches Table 3 / text: `-72.0%`).
   - **Figures**: Verified both `Fig. 1` (Pair × Year FE main event study) and `Fig. 2` (Pair × Year FE by retraction lag) are embedded in both `.docx` files with matching captions.

3. **Public Code Repository Status**
   - Checked local environment: `gh` (GitHub CLI) is not installed and no remote credentials exist on this machine, so a public GitHub repo could not be created autonomously. `PUBLIC_REPO_URL_TO_BE_FILLED` is retained cleanly in both manuscripts and `cover_letter_JOI.docx`.

---

## Open Issues for Author Review
1. **Manuscript length for a full Research Article**: `manuscript_JOI.docx` is **2,677 words** and `manuscript_QSS.docx` is **2,741 words** (including tables/references). While Elsevier's *Journal of Informetrics* has no hard minimum word count under "Your Paper Your Way," full empirical articles at JOI and QSS (5,000–8,000 words) typically include deeper institutional/disciplinary discussion or additional robustness tables. Consider whether to expand the literature/background slightly or submit as-is given the concise empirical focus.
2. **Two missing DOIs**: `Azoulay et al. (2017)` and `Bar-Ilan & Halevi (2019)` could not be matched to verified DOIs via OpenAlex search and are left without DOIs rather than fabricated; verify both on the publisher pages before final upload.
3. **Graphical Abstract (JOI)**: Optional at initial submission under Elsevier's "Your Paper Your Way" (not generated).

## What You (Swastik Srivastava) Must Personally Confirm Before Submission
1. Replace `AFFILIATION TO BE FILLED`, `EMAIL TO BE FILLED`, and `ORCID TO BE FILLED` in the chosen `.docx` and `cover_letter_JOI.docx`.
2. Push this project (`src/`, `output/robustness_check.py`, `requirements.txt`, `README.md`) to a public GitHub/Zenodo/OSF repository and replace `PUBLIC_REPO_URL_TO_BE_FILLED`.
3. Fill in `Suggested reviewers: TODO` in `output/cover_letter_JOI.docx` (2–3 potential reviewers).
