# Revision Pass v3 CHANGELOG (Addressing All Major & Minor Referee Comments)

## Root Cause Fixed: Control-Group Selection Bias (`src/data_pipeline.py` & `colab_cell.py`)
- **Previous bug**: `fetch_control_candidates()` queried OpenAlex with `per-page=25, sort="cited_by_count:desc"`, which selected only the top-25 most-cited papers in each `(journal, year)` cell and artificially inflated control citations (`10.87 -> 28.67`, `SMD = -0.265`).
- **Fix applied**: Replaced `sort="cited_by_count:desc"` with OpenAlex's native random sampling (`sample=25, seed=42`) and added a nearest-neighbor caliper of `max(3, 0.5 * treated_pre_cites)`.
- **Re-run results (`outputs_v2/`)**:
  - **Sample attrition**: `1,500` sampled retracted papers → `1,384` matched pairs (`116` excluded due to no OpenAlex match or no within-caliper control) → `23,882` paper-years (`21,753` in TWFE PPML after dropping `2,129` separated all-zero FE rows; `18,077` in Pair × Year FE PPML after dropping `5,805` separated rows).
  - **Pre-retraction balance**: Cumulative pre-retraction citations `8.48` (`SD = 16.14`) vs. `8.00` (`SD = 14.21`), **SMD = `0.031`**; annual pre-retraction citations `3.227` vs. `3.045` (Table 1).
  - **Main PPML DiD (Table 2)**: Baseline TWFE $\hat{\beta} = -0.524$ ($SE = 0.059, p < 0.001$, IRR $= 0.592$, **$-40.8\%$**); Pair × Year FE $\hat{\beta} = -0.737$ ($SE = 0.059, p < 0.001$, IRR $= 0.478$, **$-52.2\%$**).
  - **Event Study (Table 3 & Fig. 1)**: Pre-retraction visibility rise ($k = -3: -0.260$, $k = -2: -0.182$, $k = -1: 0.000$; Wald $\chi^2(2) = 36.59, p < 0.001$), followed by a sharp monotonic post-retraction drop from **$-5.4\%$** ($k = 0$) to **$-74.3\%$** ($k = +5$).
  - **Placebo Falsification Test (`output/table4_placebo_robustness.csv`)**: Pair × Year FE placebo $\hat{\beta} = -0.017$ ($SE = 0.068, p = 0.806$, IRR $= 0.983$, $N = 5,547$) — **null**; TWFE placebo $\hat{\beta} = +0.101$ ($SE = 0.047, p = 0.031$, IRR $= 1.106$, $N = 6,579$) — small positive pre-retraction visibility gain, opposite in sign to the post-retraction penalty.

## Additional Editorial & Table Fixes
1. Documented the `Misconduct/Fraud` (`70.9%`) vs. `Error/Other` (`29.1%`) keyword classification rule and sample attrition in Section 3 (*Data and methods*).
2. Fixed nested parentheses in Section 1 (`(Crossref Retraction Watch and OpenAlex; Priem et al., 2022)`).
3. Consolidated Table 2 and Table 3 into compact, portrait-friendly *Scientometrics*-style regression tables (`Beta (SE)`, `p-value`, `IRR [95% CI]`, `% change`, `N obs`).
4. Rebuilt all deliverables: `output/manuscript_QSS.docx`, `output/manuscript_JOI.docx`, `output/manuscript_Scientometrics_ShortComm.docx`, `output/highlights_JOI.docx`, and `output/cover_letter_QSS.docx`.
