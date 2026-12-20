"""
Synthetic end-to-end verification of panel construction, PPML DiD,
event-study estimation, plotting, zip packaging, and manuscript building.
(Uses synthetic data strictly for code verification; never for empirical claims.)
"""

from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path

import numpy as np
import pandas as pd

from manuscript.build_manuscript import build_manuscript
from src.data_pipeline import build_matched_panel, classify_retraction_reason, normalize_doi
from src.run_pipeline import run_analysis_from_panel


class TestPipelineSynthetic(unittest.TestCase):
    def test_doi_normalization_and_reason(self) -> None:
        self.assertEqual(normalize_doi("https://doi.org/10.1000/XYZ"), "10.1000/xyz")
        self.assertIsNone(normalize_doi("unavailable"))
        self.assertEqual(classify_retraction_reason("Plagiarism of Article"), "Misconduct/Fraud")
        self.assertEqual(classify_retraction_reason("Error in Data"), "Error/Other")

    def test_end_to_end_synthetic_panel(self) -> None:
        rng = np.random.default_rng(123)
        n_pairs = 60
        cohort_rows = []
        treated_works = {}
        control_pool = {}

        for i in range(n_pairs):
            doi = f"10.1000/ret.{i}"
            pub_y = int(rng.integers(2013, 2016))
            ret_y = pub_y + 3
            src_id = f"https://openalex.org/S{i % 5}"
            reason = "Falsification/Fabrication" if i % 2 == 0 else "Error in Methods"
            cohort_rows.append(
                {
                    "doi_norm": doi,
                    "pub_year": pub_y,
                    "ret_year": ret_y,
                    "reason_group": classify_retraction_reason(reason),
                }
            )

            # Synthetic counts_by_year with a post-retraction drop for treated papers
            t_counts = []
            c_counts = []
            for y in range(pub_y, 2025):
                base_rate = 6.0 if y < ret_y else 5.5
                t_rate = base_rate * (0.55 if y >= ret_y else 1.0)
                t_counts.append({"year": y, "cited_by_count": int(rng.poisson(t_rate))})
                c_counts.append({"year": y, "cited_by_count": int(rng.poisson(base_rate))})

            treated_works[doi] = {
                "id": f"https://openalex.org/W_T_{i}",
                "doi": f"https://doi.org/{doi}",
                "publication_year": pub_y,
                "counts_by_year": t_counts,
                "primary_location": {"source": {"id": src_id}},
            }
            key = f"{src_id}::{pub_y}"
            control_pool.setdefault(key, []).append(
                {
                    "id": f"https://openalex.org/W_C_{i}",
                    "doi": f"https://doi.org/10.1000/ctrl.{i}",
                    "publication_year": pub_y,
                    "counts_by_year": c_counts,
                    "primary_location": {"source": {"id": src_id}},
                }
            )

        cohort_df = pd.DataFrame(cohort_rows)
        panel_df, pairs_df = build_matched_panel(
            cohort_df, treated_works, control_pool, set(cohort_df["doi_norm"])
        )
        self.assertEqual(len(pairs_df), n_pairs)
        self.assertGreater(len(panel_df), n_pairs * 10)

        tmp_dir = Path(tempfile.mkdtemp())
        try:
            artifacts = run_analysis_from_panel(panel_df, pairs_df, tmp_dir)
            for key in ("table1", "table2", "table3", "pairs", "figure1", "summary_txt", "zip"):
                self.assertTrue(artifacts[key].exists(), f"Missing {key}")
                self.assertGreater(artifacts[key].stat().st_size, 0)

            out_tex = build_manuscript(
                tmp_dir,
                Path("manuscript/manuscript_template.tex"),
                tmp_dir / "manuscript.tex",
            )
            tex_text = out_tex.read_text(encoding="utf-8")
            self.assertNotIn("{{N_PAIRS}}", tex_text)
            self.assertNotIn("{{TABLE1_LATEX}}", tex_text)
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
