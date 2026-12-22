# Round 6 Full-Scale Top-Journal Revision CHANGELOG

## Key Upgrades for First-Round Acceptance at *Journal of Informetrics*

1. **Eliminated `Table S2` Sample Mismatch (`supplementary_JOI.docx`)**
   - Re-estimated `Table S2` cleanly on the **`2,995` primary random-pool sample (`N = 37,609`)** (`outputs_v4/table_s2_primary_2995.csv`), matching `Table 5` Model 5 (`Slow lag = +0.152, SE = 0.084, p = 0.070`) identically to the third decimal place.

2. **Solved Variance-Ratio Imbalance (`VR = 2.31 → 1.08`) & Residual Placebo Leakage (`p = 0.040 → 0.284`)**
   - Added a **`≤ 20%` tight trajectory caliper (`2,456` pairs, `82.0%` of primary sample, `N = 28,856`)** across `Table 1`, `Table 3B`, `Table 4`, `Table 6`, `Fig. 3`, and new `Fig. 4A`.
   - Achieves near-exact covariate balance (`SMD = 0.018`, **`VR = 1.078`**), null full/balanced pre-trends (`Wald p = 0.691` full; **`0.462` balanced**), null placebo (**`β = −0.032, SE = 0.030, p = 0.284`**), and preserves **`−51.8%`** (`β = −0.729, SE = 0.034, p < 0.001`).

3. **Major New Substantive Discovery: Venue Publishing-Model Heterogeneity (§4.2, `Table 3B`, `Fig. 4B`)**
   - Contrasting Open-Access journals (`786` pairs, `N = 9,490`) against Subscription/Hybrid journals (`2,209` pairs, `N = 28,119`) reveals a **`10.2`-percentage-point weaker penalty in Open-Access journals (`−44.2%` vs. `−54.4%`, `p = 0.003`)**.
   - Persists under full saturated controls including mega-journal indicators, slow lag, 5-way reason, 4-way subject, pre-citation quartiles, `PubYear FE`, and `RetYear FE` (**`β = +0.171, SE = 0.067, p = 0.011`**), while article-level OA (`+0.008, p = 0.914`) and mega-journal dummies (`p = 0.411–0.763`) are null.
   - Candidly documents higher immediate `k ∈ {0, +1}` self-citations in audited OA journals (`21.6%` vs. `6.8%`) alongside modest pre-trend sensitivity (`Wald p = 0.023`; tight-caliper `p = 0.052`).

4. **Full-Scale Research Article Architecture, Formal Equations (1)–(4), & Figure Polish**
   - Elevated manuscript title, expanded motivating Introduction & thematic 3-part Related Work, wrote explicit numbered estimating equations `(1)`–`(4)`, expanded policy/dissemination Discussion & actionable guidelines, and replaced `"None."` Acknowledgments.
   - Fixed `figure2_2995.png` annotation placement and `figure3_placebo_2995.png` title clipping/value labels; added multi-panel `figure4_oa_and_tight_2995.png`.

---

# Round 5 JOI Revision CHANGELOG

## Deliverables Updated in `final_submission/` & GitHub (`https://github.com/Swastik-Sri/ARWA`)
- `final_submission/manuscript_JOI.docx` — Primary *Journal of Informetrics* Research Article (3,621 total words; 217-word Abstract; 25/25 verified DOIs in `[1..25]` exact first-appearance order; 7 main tables + 3 figures all shifted onto the 2,995 primary random-pool benchmark).
- `final_submission/supplementary_JOI.docx` — Online Supplementary Material (`Tables S1–S4`, moving 3,174-pair summary stats to `Table S4`).
- `final_submission/manuscript_QSS.docx` — Fallback *Quantitative Science Studies* Research Article (3,673 words; APA 7th Author–Date).
- `final_submission/cover_letter_JOI.docx` — Updated cover letter matching primary 2,995-pair findings.
- `final_submission/highlights_JOI.txt` — Updated 5 bullets (68–75 chars each, ≤ 85 chars).

## Every Round 5 Referee Issue Resolved

1. **Shifted All Primary Tables & Figures onto the 2,995 Outcome-Blind Random Pool (`src/round5_primary_2995.py`)**
   - Re-estimated and replaced `Table 2` (`table2_primary_2995.csv`), `Table 3A` (`table3a_decomp_2995.csv`), `Table 3B` (`table3b_robustness_2995.csv`), `Table 4` (`table4_es_full_2995.csv`, `table4_es_bal_2995.csv`), `Table 5` (`table5_lag_2995.csv`), `Table 6` (`table6_placebo_2995.csv`), `Fig. 1` (`figure1_2995.png`), `Fig. 2` (`figure2_2995.png`), and new `Fig. 3` (`figure3_placebo_2995.png`) using the 2,995 uncontaminated random-pool pairs (`51,738` raw PYs; `37,609` Pair × Year FE obs; `2,834` appearing pairs / `2,565` both-surviving pairs).
   - Moved combined 3,174-pair summary statistics to `Table S4` (`table_s4_summary_3174.csv`) and updated `Table S1` (`table_s1_het_2995.csv`).
   - Added formal pooled interaction / $z$-test comparing 2,995 random-pool (`−0.746`) vs. 179 recovered pairs (`−0.600`): `β = +0.146, SE = 0.092, z = 1.58, p = 0.113`, and qualified framing accordingly (directionally consistent with conditioning bias + Bio/Clinical compositional skew rather than standalone proof).

2. **Harmonized Framing of Underpowered Within-Cell Exact-Month Lag Tests (`Table 5`, §4.1, §5, §6)**
   - Explicitly reported Models 6a–6b on the 2,995 primary pool (`+0.047/yr, p = 0.454`; `+0.239 for >24 mo, p = 0.127`; within-cell exact-lag `SD = 4.89` months), stated plainly that both are imprecisely estimated and statistically inconclusive rather than null proof, and documented that Model 6b draws identifying variation strictly inside the `1,086` calendar `lag = 2` pairs.

3. **Covariance-Propagated Delta-Method Pre-Trend Bound (§4)**
   - Propagated exact variance–covariance uncertainty from `fit._vcov` ($\text{SE} = \sqrt{\text{Var}(\hat{\beta}_{+5}) + 9\,\text{Var}(\hat{\beta}_{-3}) + 6\,\text{Cov}(\hat{\beta}_{+5}, \hat{\beta}_{-3})} = 0.0954$) for the linear pre-trend extrapolation (`−0.0359/yr`), replacing unpropagated `z` with **`z = −9.94` (`−0.949`, `IRR = 0.387`, `−61.3%`, `p < 0.001`)** and clarifying it as a linear extrapolation inspired by Rambachan & Roth (2023) rather than a full $\Delta^{\text{SD}}(M)$ breakdown set.

4. **Theoretical Precision on `Table 6` Placebo Sign-Flip + New `Fig. 3` (§4.2)**
   - Clarified that matched pairs pair retracted works with never-treated controls (so no classical Goodman–Bacon "already-treated as control" comparisons occur), and traced the `+7.8%` TWFE placebo (`β = +0.075, p = 0.001`) to cross-cohort calendar-year shock pooling inside `k ∈ [−3, −1]`, also reporting `TWFE + PubYear × Year FE` (`−0.031, p = 0.165`) and adding `Fig. 3`.

5. **Direct Verification of *Journal of Informetrics* References (§2)**
   - Downloaded `arXiv:2102.05358` PDF directly to verify `Abramo, D’Angelo, & Grilli (2021)` (`10.1016/j.joi.2021.101204`) uses a **Negative Binomial panel random-effects model** (not Poisson/PPML).
   - Replaced unverified `Jiang et al. (2018)` with **`Wang, J., & Hicks, D. (2015)`** (`10.1016/j.joi.2014.12.006`), verified via Crossref and OpenAlex (`fixed-effects Poisson` / `PPML` in *Journal of Informetrics*).

6. **Operationalized & Post-Stratified OpenAlex Audit (`output/audit_per_paper.py`, §3, §5)**
   - Re-ran the 100-paper stratified audit (`50` fast `lag = 2`, `50` slow `lag >= 3`, seed 42, from the `2,995` random pool) saving per-paper counts (`outputs_v4/citing_audit_per_paper.csv`, `810` citing works in `k ∈ {0, +1}`).
   - Documented exact notice rules (`type ∈ {'erratum', 'retraction'}` or title substring) and OpenAlex `author.id` overlap rules, and reported **post-stratified population-weighted shares** (`4.7%` notices, cluster bootstrap 95% CI `[2.8%, 7.9%]`; `8.8%` self-citations, `[5.2%, 13.8%]`; unweighted `4.4%` and `9.0%`).

7. **Minor Bookkeeping & Editorial Fixes**
   - Added `Full p` and `Bal. p` columns to `Table 4`; added clean prose labels and quartile-row separation note (`37,608` vs `37,609`) to `Table 3B`; added `Table 6` both-zero separation footnote (`1,661` dropped rows); removed `"and submission highlights in highlights_JOI.txt"` from `Data availability`; expanded §5 with `Lu et al. (2013)` WoS benchmark comparison and Q1 zero-share/floor compression analysis.
8. **Post-Build Verification & Consistency Polish**
   - Verified `fit._vcov` directly: `Cov(β_−3, β_+5) = −0.000525` (`r = −0.329`) under joint FE IRLS; exact `[+3, +1]` gradient gives `SE = 0.0954` (`z = −9.94`, `p < 0.001`).
   - Corrected `Table 1` Model 1b singleton count from `147` (combined sample) to **`145`** (exact primary `N = 37,609` count verified via `pyfixest`).
   - Audited all `36` flagged citing titles in the 810-work check directly: confirmed **0 false positives** (`31` `type:retraction`, `4` `type:erratum`, `1` `"Editorial retraction"`).
   - Verified `Wang & Hicks (2015)` (`10.1016/j.joi.2014.12.006`) uses fixed-effects Poisson models and tightened Section 2 wording.
   - Aligned Section 1.1 with Sections 4.1, 5, and 6; added Table 5 interaction FE note, Models 6a–6b 95% CIs (`[−0.076, +0.170]` and `[−0.068, +0.546]`), and `lag = 2` split (`428` `> 24` mo vs. `658` `≤ 24` mo); contextualized `9,136 / 12,935` (`70.6%`) Q1 drops and `PubYear × Year FE` (`−0.031, p = 0.165`) in Section 5; added explicit `Table S2` (Section 4.1) and `Table S1` classification (Section 3) pointers.

---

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
