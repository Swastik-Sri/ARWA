# Revision CHANGELOG (Addressing Every Major & Minor JOI Referee Comment)

## Deliverables Produced (outputs_v4 -> final_submission & GitHub ARWA)
- `final_submission/manuscript_JOI.docx` — Primary *Journal of Informetrics* Research Article (20/20 verified DOIs, exact 1..20 first-appearance citation numbering).
- `final_submission/manuscript_QSS.docx` — Fallback *Quantitative Science Studies* Research Article (APA 7th Author–Date, alphabetical reference list).
- `final_submission/cover_letter_JOI.docx` — Updated cover letter matching `outputs_v4/` figures and results.
- `final_submission/highlights_JOI.txt` — 5 Elsevier Highlights bullets (77–84 characters each, ≤ 85 chars).

---

## Every Referee Issue Resolved

1. **Fixed Corrupted Foundational References (20/20 Verified Publisher DOIs)**
   - Split conflated Azoulay reference into:
     - Azoulay, Furman, Krieger, & Murray (2015), *The Review of Economics and Statistics*, 97(5), 1118–1136 (`10.1162/REST_a_00469`).
     - Azoulay, Bonatti, & Krieger (2017), *Research Policy*, 46(9), 1552–1569 (`10.1016/j.respol.2017.07.003`).
   - Replaced invalid Bar-Ilan & Halevi (2019) record with the verified *Scientometrics* papers:
     - Bar-Ilan & Halevi (2017), *Scientometrics*, 113(1), 547–565 (`10.1007/s11192-017-2242-0`).
     - Bar-Ilan & Halevi (2018), *Scientometrics*, 116(3), 1771–1783 (`10.1007/s11192-018-2802-y`).
   - Added Abadie & Spiess (2022, *JASA*, `10.1080/01621459.2020.1840383`), Cabanac & Labbé (2021, *JASIST*, `10.1002/asi.24495`), and Else & Van Noorden (2021, *Nature*, `10.1038/d41586-021-00733-5`).

2. **Recovered High-Citation Tail & Reported Exact Balance / Work-Type Audits**
   - Ran 314 targeted OpenAlex `cited_by_count` bracket queries (`[0.4*C, 1.6*C+5]`), recovering 179 previously unmatched papers (`2,995 -> 3,174` matched pairs, **94.9%** of the `3,346` eligible universe; `54,892` paper-years).
   - Reported exact lag exclusions from total 2012–2018/2015–2020 retractions (`7,214` total: `2,018` lag ≤ 0, `1,850` lag = 1, `3,346` lag ≥ 2).
   - Reported both window (`k ∈ [-3, -1]`: `10.35` vs `8.95`, `SMD = 0.045`, `VR = 2.27`) and cumulative (`13.33` vs `11.33`, `SMD = 0.044`, `VR = 2.20`) balance, plus OpenAlex work-type breakdown (`93.8%` `article` treated vs `100%` control) and exact-month boundary misclassification (`448/1120` lag=2 > 24 mo; `123/806` lag=3 ≤ 30 mo).

3. **Decomposed TWFE (`-41.1%`) vs. Pair × Year FE (`-51.6%`) & Balanced-Panel Event Study**
   - Table 2 shows TWFE full (`-41.1%`, `N=49,757`) vs. TWFE on identical non-separated Pair × Year sample (`-41.7%`, `N=40,282`) vs. Journal × Year FE (`-47.4%`, `N=44,786`) vs. Pair × Year FE (`-51.6%`, `N=40,429`, `2,740` unique surviving pairs).
   - Table 3 presents both Full (`Wald p = 0.350`) and Balanced (`lag >= 3`, `N = 27,709`, `Wald p = 0.068`) event studies.
   - Top-1% outlier trimming yields `-51.1%` (`N=39,855`); quartile stratification shows Q1 (`-23.6%`) vs. Q2–Q4 (`-46.6%` to `-52.8%`).

4. **Honest Resolution of Retraction-Lag Confounding & Fine-Grained Heterogeneity**
   - Table 4 disaggregates 5-way Reason and 4-way Discipline (all interactions non-significant at 5%).
   - Table 5 + Table A1 (all 23 covariates reported) show that unadjusted discrete (`lag=2..6+`) and exact-month (`<=24, 24-36, >36`) lag gaps attenuate to non-significance (`+0.120, p = 0.139`; simultaneous `2013–2017 + k >= -1`: `+0.112, p = 0.174`) once publication-year FE, retraction-year FE, and citation quartiles are jointly controlled.

5. **OpenAlex Audit & Clean Balanced-Sample Placebo**
   - Audited 765 citing works across 100 stratified retracted papers in `k ∈ {0, +1}`: `4.6%` retraction/erratum notices and `9.5%` self-citations; confirmed zero left-truncation for 2012–2015 `counts_by_year`.
   - Table 6 tests the clean balanced `lag >= 3` sample strictly within `k ∈ [-3, -1]` (fake treatment at `k >= -2`): Pair × Year FE `β = −0.046` (`p = 0.042`, 15.8× smaller than `-0.725`), TWFE `β = +0.088` (`p < 0.001`, opposite sign).
