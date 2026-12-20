# Revision Pass v4 CHANGELOG (Full Universe, Trajectory Matching, Retraction-Lag Heterogeneity, 2023–2025 Literature)

## Empirical Upgrades (`outputs_v3/`)
1. **Eliminated the 1,500-paper sample cap**: Ran the **full eligible 2012–2018 / 2015–2020 Retraction Watch universe** (`N = 3,346` eligible articles across `2,076` `(journal, year)` cells), yielding **2,995 trajectory- and caliper-matched pairs** (`51,738` paper-year observations; `351` excluded due to no OpenAlex match or no within-caliper control).
2. **Eliminated the pre-trend violation via Trajectory Matching + Pair × Year FE**:
   - Upgraded `src/data_pipeline.py` to minimize year-by-year L1 trajectory distance across pre-retraction years within `caliper = max(3, 0.5 * treated_pre_cites)`, yielding `SMD = 0.035` (`9.34` vs. `8.25`).
   - Switched primary event-study (`Fig. 1` & `Table 3`) to **Pair × Year FE** (`N = 37,695`): pre-retraction leads are completely flat ($k = -3: +0.017, p = 0.657$; $k = -2: +0.019, p = 0.447$; **Wald $\chi^2(2) = 0.579, p = 0.749$**).
   - **Placebo falsification test (`output/table4_placebo_robustness.csv`)**: Both TWFE ($p = 0.071$) and Pair × Year FE ($p = 0.066$) are non-significant at the 5% level.
3. **Explained the TWFE (`-40.9%`) vs. Pair × Year FE (`-52.2%`) gap**: Documented cohort-pooling vs. within-pair comparison and separation-induced sample differences (`46,639` vs. `37,695` obs).
4. **Added Substantive Novelty & Sensitivity Checks (`Table 2`, Models 4–6)**:
   - **Retraction Lag heterogeneity**: Fast retractions ($\le 2$ years) incur a **$-64.2\%$** drop ($\hat{\beta} = -1.028, p < 0.001$), whereas slow retractions ($> 2$ years) suffer a significantly smaller penalty (interaction $= +0.357, p < 0.001$).
   - **Discipline heterogeneity** (Biomedical/Health `65.0%` vs. Other Sciences `35.0%`, $p = 0.386$) and **Misconduct vs. Error** ($p = 0.347$) remain null even in the full 2,995-pair universe.
   - **Dropping $k = 0$ sensitivity**: Excluding partial-year retraction exposure sharpens the Pair × Year FE penalty to **$-61.8\%$** ($\hat{\beta} = -0.963, N = 32,519$).
5. **Added 4 Verified 2023–2025 References & Documented Data Choices**:
   - Added Ortega & Delgado-Quirós (2024, *Scientometrics*), Culbert et al. (2025, *Scientometrics*), Roth et al. (2023, *Journal of Econometrics*), and Wing et al. (2024, *Annual Review of Public Health*) — total **15 references**.
   - Documented Retraction Watch snapshot date (`December 8, 2026`), window trimming ($k \in [-3, +5]$ dropped rather than binned), and OpenAlex `counts_by_year` inclusion of self-citations and retraction-notice citations.
