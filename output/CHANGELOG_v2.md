# Revision Pass v2 CHANGELOG

## Deliverables Added / Updated
- `output/manuscript_QSS.docx` — Primary target (*Quantitative Science Studies*, MIT Press — APA 7th Author–Date).
- `output/manuscript_JOI.docx` — Secondary target (*Journal of Informetrics*, Elsevier — Elsevier Numbered `[1]`, CRediT statement, Elsevier declarations).
- `output/manuscript_Scientometrics_ShortComm.docx` — Fallback target (*Scientometrics*, Springer — Springer Numbered `[1]`, Short Communication).
- `output/highlights_JOI.docx` — Separate Elsevier Highlights file (5 bullets, each ≤ 85 characters, derived strictly from Abstract/Conclusions).
- `output/cover_letter_QSS.docx` — One-page cover letter for *Quantitative Science Studies*.

---

## Specific Deltas from v1 → v2

1. **Differentiated `manuscript_QSS.docx` vs. `manuscript_JOI.docx` (Diff Verified)**
   - **QSS**: Formatted in **APA 7th Edition Author–Date** style (`(Lu et al., 2013)`, alphabetical reference list) with standard `Declarations`.
   - **JOI**: Reformatted per Elsevier's *Journal of Informetrics* guidelines to **Elsevier Numbered** style (`[1]`, `[1, 2]`, `[1–3]`, sequential first-appearance reference list), **CRediT authorship contribution statement**, **Declaration of competing interest**, and **Data availability** referencing `highlights_JOI.docx`.
   - **Verified Diff**: Running `difflib.unified_diff` on extracted paragraph text between `output/manuscript_QSS.docx` and `output/manuscript_JOI.docx` produced **51 diff lines** across in-text citations, declarations, and the reference list.

2. **Fixed Redundant Double-Citation Bugs (Section 2, `Related work`)**
   - Fixed all 4 narrative-citation duplications in `manuscript_QSS.docx`:
     - `Lu et al. (Lu et al., 2013)` → `Lu et al. (2013)`
     - `Azoulay et al. (Azoulay et al., 2017)` → `Azoulay et al. (2017)`
     - `Santos Silva and Tenreyro (Santos Silva & Tenreyro, 2006)` → `Santos Silva and Tenreyro (2006)`
     - `Correia et al. (Correia et al., 2020)` → `Correia et al. (2020)`
   - Combined adjacent parenthetical citations in Section 1 (`Introduction`): `(Lu et al., 2013); (Azoulay et al., 2017)` → `(Lu et al., 2013; Azoulay et al., 2017)`.
   - Regex verification across all three files returned `double_paren_bugs = []`.

3. **Fixed Double-Bracket Citation in `manuscript_Scientometrics_ShortComm.docx` & Verified Numbering**
   - Fixed `[1]; [2]` → `[1, 2]` in Section 1 (`Introduction`).
   - Regex verification across all three files returned `double_bracket_bugs = []`.
   - Verified sequential first-appearance reference numbering `[1]` through `[11]` in both `manuscript_JOI.docx` and `manuscript_Scientometrics_ShortComm.docx`.

4. **Word Count vs. Target-Journal Limits**
   - Observed total word counts (including title, abstract, declarations, references):
     - `manuscript_QSS.docx`: **1,427 words**
     - `manuscript_JOI.docx`: **1,379 words**
     - `manuscript_Scientometrics_ShortComm.docx`: **1,373 words**
   - **QSS (MIT Press) Findings**: QSS recognizes **Articles (5,000–8,000 words)**, **Reviews (5,000–10,000 words)**, **Letters (up to 1,000 words)**, and **Book reviews (1,000–2,000 words)** — there is **no** "Research Note" or "Brief" category. **Flag**: At ~1,427 words, `manuscript_QSS.docx` is **under** QSS's Article range (5,000–8,000 words) and **over** a Letter (1,000 words). **Recommendation**: Either expand `Introduction`, `Related work`, `Discussion`, and add disciplinary/cohort heterogeneity before submitting to QSS as an Article, OR submit to *Scientometrics* as a Short Communication where this length fits directly.
   - **Journal of Informetrics (Elsevier) Findings**: No rigid word cap under "Your Paper Your Way," though full empirical articles typically run longer (4,000–7,000+ words). Expanding the discussion/heterogeneity is recommended if targeting JOI.
   - **Scientometrics (Springer) Findings**: Officially accepts **Short Communications** with no hard word cap in Springer's Instructions for Authors (practically ~1,500–3,000 words; abstract ≤ 350 words). `manuscript_Scientometrics_ShortComm.docx` fits this track well as-is.

5. **DOI Verification Findings (9 of 11 Verified via OpenAlex API; 2 Flagged)**
   - **Verified DOIs added**:
     - `[1]` Lu et al. (2013): `https://doi.org/10.1038/srep03146`
     - `[4]` Santos Silva & Tenreyro (2006): `https://doi.org/10.1162/rest.88.4.641`
     - `[5]` Furman et al. (2012): `https://doi.org/10.1016/j.respol.2011.11.001`
     - `[6]` Priem et al. (2022): `https://doi.org/10.48550/arxiv.2205.01833`
     - `[7]` Steen (2011): `https://doi.org/10.1136/jme.2010.040923`
     - `[8]` Fang et al. (2012): `https://doi.org/10.1073/pnas.1212247109`
     - `[9]` Hsiao & Schneider (2021): `https://doi.org/10.1162/qss_a_00155`
     - `[10]` Hamilton (2019): `https://doi.org/10.1016/j.ijrobp.2018.11.014`
     - `[11]` Correia et al. (2020): `https://doi.org/10.1177/1536867x20909691`
   - **Flagged (DOI not verified via OpenAlex search — left without DOI rather than fabricated)**:
     - `[2]` Azoulay, P., Bonatti, A., & Krieger, J. L. (2017). *Retractions*. Review of Economics and Statistics, 99(5), 889–901.
     - `[3]` Bar-Ilan, J., & Halevi, G. (2019). *Post-retraction citations among manuscripts published in Retraction Watch*. Scientometrics, 118, 1–15.
