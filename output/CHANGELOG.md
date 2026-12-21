# Round 4 JOI Revision CHANGELOG

## Deliverables Updated in `final_submission/` & GitHub (`https://github.com/Swastik-Sri/ARWA`)
- `final_submission/manuscript_JOI.docx` — Primary *Journal of Informetrics* Research Article (3,155 words; 200-word Abstract; 25/25 verified DOIs in exact `[1..25]` first-appearance order; 7 main tables including `Table 3B` core robustness).
- `final_submission/supplementary_JOI.docx` — Online Supplementary Material (`Tables S1–S3`).
- `final_submission/manuscript_QSS.docx` — Fallback *Quantitative Science Studies* Research Article (APA 7th Author–Date).
- `final_submission/cover_letter_JOI.docx` — Updated cover letter matching Round 4 primary random-pool framing.
- `final_submission/highlights_JOI.txt` — Updated 5 bullets (77–84 chars each, ≤ 85 chars).

---

## Every Round 4 Referee Issue Resolved

1. **APC Collinearity & Within-Cell Exact-Month Lag (`Table 5`)**
   - Revised §4.1 and §5 to accurately explain the Age–Period–Cohort identity ($\text{Lag} \equiv \text{RetYear} - \text{PubYear}$): `PubYear FE` alone halves the gap (`+0.283 → +0.161, p = 0.014`), adding `Quartiles` leaves `+0.213` (`p = 0.002`), and entering `PubYear FE + RetYear FE` simultaneously absorbs 100% of any linear lag gradient regardless of the binary step indicator's VIF (`2.16–2.23`).
   - Added **Models 6a–6b** breaking the calendar-year APC identity via exact day/month-level lag within identical `(PubYear × RetYear)` cells: continuous exact lag is `+0.072/yr` (`p = 0.253`) and exact lag `> 24 mo` is `+0.260` (`p = 0.082`).

2. **Post-Treatment Outcome Conditioning in the 179 Recovered Pairs (`Table 3B`)**
   - Explicitly disclosed that `C` in `[0.4×C, 1.6×C + 5]` was 2026 lifetime `cited_by_count`.
   - Designated the **2,995 outcome-blind random-pool pairs (`−52.6%`, `β = −0.746`, `N = 37,609`)** as the primary benchmark and reported the **179 lifetime-recovered pairs (`−45.1%`, `β = −0.600`, `N = 2,820`)** separately, proving post-treatment conditioning attenuated the recovered subset by 7.5 percentage points.

3. **Restored Data Disclosures, Core Robustness in Main `Table 3B`, Bookkeeping, & Pre-Trend Bound**
   - Restored work-type breakdown (`93.8%` `article` treated vs. `100%` control) and added strict `article–article` estimates (`−52.8%` random pool, `2,822` pairs; `−52.2%` combined, `2,978` pairs).
   - Added `Drop k = 0` sensitivity (`−62.1%` random pool; `−61.1%` combined) to `Table 3B` alongside `Top-1% trim` (`−51.1%`) and `Quartiles Q1–Q4` (`−23.6%` vs. `−46.6%` to `−52.8%`).
   - Added `Model 1b` explicitly to `Table 1` with note explaining why retaining 147 singletons (`fixef_rm='none'`) preserves `N = 40,429` without changing `-0.540`.
   - Added a linear pre-trend extrapolation bound following Rambachan & Roth (2023): extrapolating the balanced `-0.0356/yr` pre-trend to `k = +5` (`-0.214`) still leaves a net penalty of **`−0.925` (`IRR = 0.397, −60.3%, z = −20.68, p < 0.001`)**.
