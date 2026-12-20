# Retraction Watch + OpenAlex PPML Event-Study Project

This repository implements a fully reproducible, open-data empirical pipeline to estimate post-retraction citation dynamics using **Crossref Retraction Watch** and **OpenAlex** with **Poisson Pseudo-Maximum Likelihood (PPML)** difference-in-differences and event-study regressions.

## Quickstart (Google Colab — Recommended)

1. Get a free OpenAlex API key at [openalex.org](https://openalex.org/) (free \$1/day budget).
2. Open [`colab_retraction_ppml.ipynb`](colab_retraction_ppml.ipynb) in Google Colab (or paste [`colab_cell.py`](colab_cell.py) into a single Colab cell).
3. Click **Run**, enter your OpenAlex API key when prompted, and wait for `retraction_ppml_outputs.zip` to download automatically.
4. Upload the zip (or `table1_summary_stats.csv`, `table2_ppml_did.csv`, `table3_event_study_coefs.csv`, `console_summary.txt`, and `figure1_event_study.png`) back to the chat to generate the completed *Scientometrics* Short Communication manuscript.

## Local CLI Usage

```bash
pip install -r requirements.txt
export OPENALEX_API_KEY="your_key_here"
python -m src.run_pipeline --work-dir outputs
python -m manuscript.build_manuscript --outputs-dir outputs
```

## Project Structure

- `colab_cell.py` / `colab_retraction_ppml.ipynb`: All-in-one Colab script and notebook.
- `src/data_pipeline.py`: Retraction Watch downloader, cohort filter, OpenAlex client with checkpointing, and 1:1 matched panel builder.
- `src/ppml_analysis.py`: PPML DiD, Pair×Year FE, reason heterogeneity, and dynamic event-study regressions (`pyfixest`) + pre-trend Wald test.
- `src/plotting.py`: 300 DPI `figure1_event_study.png` generator.
- `src/run_pipeline.py`: End-to-end CLI runner and zip packager.
- `manuscript/`: *Scientometrics* LaTeX template (`manuscript_template.tex`), bibliography (`references.bib`), and automated table/number injector (`build_manuscript.py`).
- `tests/test_pipeline.py`: Synthetic end-to-end verification tests.
