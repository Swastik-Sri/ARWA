# Round 3 JOI Revision CHANGELOG

## Deliverables Updated in `final_submission/` & GitHub (`https://github.com/Swastik-Sri/ARWA`)
- `final_submission/manuscript_JOI.docx` — Primary *Journal of Informetrics* Research Article (24/24 verified DOIs, `[1..24]` exact first-appearance order).
- `final_submission/supplementary_JOI.docx` — Online Supplementary Material (`Tables S1–S4`).
- `final_submission/manuscript_QSS.docx` — Fallback *Quantitative Science Studies* Research Article (APA 7th Author–Date).
- `final_submission/cover_letter_JOI.docx` — Updated to match Round 3 framing & findings.
- `final_submission/highlights_JOI.txt` — Updated 5 bullets (76–82 chars each, ≤ 85 chars).

---

## Every Round 3 Major & Minor Referee Comment Addressed

1. **M1 (Causal Framing Walked Back)**: Retitled and reframed throughout (Title, Abstract, §1, §3, §5, §6) as measuring the **citation response to the formal retraction event**, with an explicit paragraph in §3 distinguishing this from the causal effect of underlying misconduct/error itself.
2. **M2 (Placebo Leakage Acknowledged Candidly)**: Abstract, §4.2, and §5.1 explicitly report the Pair × Year FE placebo (`β = −0.046, p = 0.042`) as minor residual pre-trend leakage (and balanced event-study Wald `p = 0.068`), explaining mechanically why the gentle drift between `k = −3` (`+0.071, p = 0.021`) and `k = −1` (`0.000`) produces `−0.046` when `k ≥ −2` is pooled against `k = −3`.
3. **M3 (TWFE Sign-Flip Diagnosed Empirically — Table 6)**: Showed that replacing calendar-year FE with `RetYear × Year FE` (on identical `N = 10,356`) immediately reverses TWFE from `+0.088` (`+9.2%, p < 0.001`) to `−0.048` (`p = 0.019`), matching Pair × Year FE (`−0.046, p = 0.042`) and directly illustrating staggered-timing bias (Goodman-Bacon, 2021; de Chaisemartin & D'Haultfœuille, 2020).
4. **M4 (Sequential Lag Models & Collinearity Diagnostics — Table 5)**: Sequential regressions (`Baseline -> + PubYear FE -> + RetYear FE -> + Both -> Saturated`) show `PubYear FE` alone halves the slow-lag coefficient (`+0.283 -> +0.161, p = 0.014, VIF = 1.31`), `Slow SE` shrinks (`0.097 -> 0.080–0.081`), `VIF ≤ 2.23`, and `Cond. # = 6.65`—ruling out multicollinearity.
5. **M5 (Recovered vs. Naturally Matched Comparison — Table S3)**: Quantified the 179 targeted-bracket recovered pairs (`27.27` vs `9.34` pre-cites, `85.5%` Bio/Clinical, `81.0%` slow lag, `VR = 1.89`) vs. the 2,995 naturally matched pairs (`VR = 2.31`).
6. **M6 (Q1 Exception Owned)**: Abstract, §4, §5, and §6 explicitly own the `−23.6%` Q1 response (PPML floor compression near zero citations) vs. `−46.6%` to `−52.8%` across Q2–Q4.
7. **Minor 1–6**:
   - Added **Table 1** (Sample Attrition & Estimation Bookkeeping).
   - Hedged 2019/2020 retraction-year indicators (`p = 0.065–0.066`) as marginal relative to `Q2–Q4` (`p ≤ 0.005`) and `2018 cohort` (`p = 0.021`).
   - Clarified in §3 that $\alpha_i$ is a **paper-level** FE (within-pair treated vs. control), non-redundant with $\delta_{p(i),t}$.
   - Reported exact audit stratification (`50` fast `lag = 2` + `50` slow `lag > 2`) and Wilson 95% CIs (`4.6% [3.3%, 6.3%]`; `9.5% [7.7%, 11.8%]`).
   - Moved `Tables S1–S4` to `supplementary_JOI.docx`.
   - Added JoI PPML/Poisson applications (`Jiang et al., 2018`; `Abramo et al., 2021`).
