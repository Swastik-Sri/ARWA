"""
Data acquisition and panel construction for the Retraction Watch + OpenAlex PPML study.
"""

from __future__ import annotations

import json
import os
import re
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import requests

RETRACTION_WATCH_URL = (
    "https://gitlab.com/crossref/retraction-watch-data/-/raw/main/retraction_watch.csv"
)
OPENALEX_WORKS_URL = "https://api.openalex.org/works"

MISCONDUCT_KEYWORDS = (
    "falsification",
    "fabrication",
    "plagiarism",
    "duplication",
    "manipulation",
    "fake peer review",
    "compromised peer review",
    "misconduct",
    "ethical violations",
    "forged",
    "fraud",
)


def classify_retraction_reason(reason_str: Any) -> str:
    """Classify Retraction Watch Reason string into Misconduct vs. Error/Other."""
    if not isinstance(reason_str, str) or not reason_str.strip():
        return "Error/Other"
    lower = reason_str.lower()
    if any(kw in lower for kw in MISCONDUCT_KEYWORDS):
        return "Misconduct/Fraud"
    return "Error/Other"


def classify_broad_subject(subject_str: Any) -> str:
    """Classify Retraction Watch Subject into Biomedical/Health vs. Other Sciences."""
    if not isinstance(subject_str, str) or not subject_str.strip():
        return "Other Sciences"
    lower = subject_str.lower()
    bio_kw = (
        "(bls)", "(hsc)", "medicine", "biology", "biochem", "pharmacol",
        "neurosci", "immunol", "genetics", "clinical", "oncology", "health",
    )
    return "Biomedical/Health" if any(kw in lower for kw in bio_kw) else "Other Sciences"


def normalize_doi(doi: Any) -> Optional[str]:
    """Normalize a DOI string to lowercase bare identifier."""
    if not isinstance(doi, str):
        return None
    cleaned = doi.strip().lower()
    cleaned = re.sub(r"^https?://(dx\.)?doi\.org/", "", cleaned)
    if not cleaned or cleaned in {"unavailable", "na", "n/a", "none", "nan"}:
        return None
    if not cleaned.startswith("10."):
        return None
    return cleaned


def download_retraction_watch(dest_path: str | Path, force: bool = False) -> Path:
    """Download the Crossref Retraction Watch CSV from GitLab if not cached."""
    dest = Path(dest_path)
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists() and not force and dest.stat().st_size > 1_000_000:
        return dest

    resp = requests.get(RETRACTION_WATCH_URL, stream=True, timeout=120)
    resp.raise_for_status()
    with open(dest, "wb") as f:
        for chunk in resp.iter_content(chunk_size=1024 * 1024):
            if chunk:
                f.write(chunk)
    return dest


def load_and_filter_retraction_watch(
    csv_path: str | Path,
    pub_year_min: int = 2012,
    pub_year_max: int = 2018,
    ret_year_min: int = 2015,
    ret_year_max: int = 2020,
    max_papers: Optional[int] = 1500,
    random_seed: int = 42,
) -> Tuple[pd.DataFrame, set[str]]:
    """
    Load Retraction Watch CSV, extract all retracted DOIs (for control exclusion),
    and filter to the target study cohort.
    """
    df = pd.read_csv(csv_path, low_memory=False)
    df["doi_norm"] = df["OriginalPaperDOI"].apply(normalize_doi)
    all_retracted_dois = set(df["doi_norm"].dropna().unique())

    # Parse dates
    df["pub_date"] = pd.to_datetime(df["OriginalPaperDate"], errors="coerce")
    df["ret_date"] = pd.to_datetime(df["RetractionDate"], errors="coerce")
    df["pub_year"] = df["pub_date"].dt.year
    df["ret_year"] = df["ret_date"].dt.year

    # Keep only valid DOIs, journal retractions with clean event timing
    mask = (
        df["doi_norm"].notna()
        & df["pub_year"].between(pub_year_min, pub_year_max)
        & df["ret_year"].between(ret_year_min, ret_year_max)
        & (df["ret_year"] > df["pub_year"] + 1)  # at least 2 pre-retraction years
    )
    if "RetractionNature" in df.columns:
        mask &= df["RetractionNature"].astype(str).str.lower().str.contains("retraction")

    cohort = df.loc[mask].copy()
    cohort = cohort.drop_duplicates(subset=["doi_norm"]).reset_index(drop=True)
    cohort["pub_year"] = cohort["pub_year"].astype(int)
    cohort["ret_year"] = cohort["ret_year"].astype(int)
    cohort["reason_group"] = cohort["Reason"].apply(classify_retraction_reason)
    cohort["subject_group"] = (
        cohort["Subject"].apply(classify_broad_subject)
        if "Subject" in cohort.columns
        else "Other Sciences"
    )
    cohort["ret_lag"] = cohort["ret_year"] - cohort["pub_year"]

    if max_papers is not None and len(cohort) > max_papers:
        cohort = cohort.sample(n=max_papers, random_state=random_seed).reset_index(
            drop=True
        )

    return cohort, all_retracted_dois


class OpenAlexClient:
    """Rate-limit-aware OpenAlex API client with checkpointing."""

    def __init__(
        self,
        api_key: Optional[str] = None,
        mailto: Optional[str] = None,
        min_delay: float = 0.12,
        max_retries: int = 6,
    ) -> None:
        self.api_key = api_key.strip() if api_key else None
        self.mailto = mailto.strip() if mailto else None
        self.min_delay = min_delay
        self.max_retries = max_retries
        self.session = requests.Session()
        self._last_req = 0.0

    def _get(self, url: str, params: Dict[str, Any]) -> Dict[str, Any]:
        req_params = dict(params)
        if self.api_key:
            req_params["api_key"] = self.api_key
        if self.mailto:
            req_params["mailto"] = self.mailto

        for attempt in range(self.max_retries):
            elapsed = time.time() - self._last_req
            if elapsed < self.min_delay:
                time.sleep(self.min_delay - elapsed)
            self._last_req = time.time()

            try:
                resp = self.session.get(url, params=req_params, timeout=60)
            except requests.exceptions.RequestException as exc:
                wait = min(120.0, (2 ** attempt) * 5.0)
                print(
                    f"[OpenAlex] Network error ({exc.__class__.__name__}) on attempt "
                    f"{attempt + 1}; sleeping {wait:.0f}s..."
                )
                time.sleep(wait)
                continue
            if resp.status_code == 200:
                return resp.json()
            if resp.status_code in (429, 500, 502, 503, 504):
                # New OpenAlex accounts may be paced at $0.10 / 5 min
                wait = min(300.0, (2 ** attempt) * 5.0)
                print(
                    f"[OpenAlex] HTTP {resp.status_code} on attempt {attempt + 1}; "
                    f"sleeping {wait:.0f}s..."
                )
                time.sleep(wait)
                continue
            resp.raise_for_status()

        raise RuntimeError(f"OpenAlex request failed after {self.max_retries} retries.")

    def fetch_works_by_dois(
        self,
        dois: List[str],
        batch_size: int = 50,
        cache_path: Optional[str | Path] = None,
    ) -> Dict[str, Dict[str, Any]]:
        """Batch-fetch OpenAlex works by normalized DOI."""
        results: Dict[str, Dict[str, Any]] = {}
        if cache_path and Path(cache_path).exists():
            with open(cache_path, "r", encoding="utf-8") as f:
                results = json.load(f)

        remaining = [d for d in dois if d not in results]
        select_fields = (
            "id,doi,publication_year,type,cited_by_count,"
            "counts_by_year,primary_location,is_retracted"
        )

        for start in range(0, len(remaining), batch_size):
            batch = remaining[start : start + batch_size]
            doi_filter = "|".join(f"https://doi.org/{d}" for d in batch)
            data = self._get(
                OPENALEX_WORKS_URL,
                {
                    "filter": f"doi:{doi_filter}",
                    "per-page": batch_size,
                    "select": select_fields,
                },
            )
            for work in data.get("results", []):
                w_doi = normalize_doi(work.get("doi"))
                if w_doi:
                    results[w_doi] = work

            if cache_path:
                Path(cache_path).parent.mkdir(parents=True, exist_ok=True)
                with open(cache_path, "w", encoding="utf-8") as f:
                    json.dump(results, f)

        return results

    def fetch_control_candidates(
        self,
        source_year_pairs: List[Tuple[str, int]],
        per_cell: int = 25,
        cache_path: Optional[str | Path] = None,
    ) -> Dict[str, List[Dict[str, Any]]]:
        """Fetch non-retracted control candidates grouped by (source_id, pub_year)."""
        results: Dict[str, List[Dict[str, Any]]] = {}
        if cache_path and Path(cache_path).exists():
            with open(cache_path, "r", encoding="utf-8") as f:
                results = json.load(f)

        select_fields = (
            "id,doi,publication_year,type,cited_by_count,"
            "counts_by_year,primary_location,is_retracted"
        )

        unique_pairs = sorted(set(source_year_pairs))
        for idx, (source_id, pub_year) in enumerate(unique_pairs):
            key = f"{source_id}::{pub_year}"
            if key in results:
                continue
            short_source = source_id.split("/")[-1]
            data = self._get(
                OPENALEX_WORKS_URL,
                {
                    "filter": (
                        f"primary_location.source.id:{short_source},"
                        f"publication_year:{pub_year},"
                        "is_retracted:false,"
                        "type:article"
                    ),
                    "per-page": per_cell,
                    "sample": per_cell,
                    "seed": 42,
                    "select": select_fields,
                },
            )
            results[key] = data.get("results", [])

            if cache_path and (idx % 20 == 0 or idx == len(unique_pairs) - 1):
                Path(cache_path).parent.mkdir(parents=True, exist_ok=True)
                with open(cache_path, "w", encoding="utf-8") as f:
                    json.dump(results, f)

        return results


def extract_yearly_citations(
    work: Dict[str, Any], year_min: int, year_max: int
) -> Dict[int, int]:
    """Convert OpenAlex counts_by_year list into a dense {year: citations} dict."""
    counts = {y: 0 for y in range(year_min, year_max + 1)}
    for entry in work.get("counts_by_year", []) or []:
        y = entry.get("year")
        c = entry.get("cited_by_count", 0)
        if isinstance(y, int) and year_min <= y <= year_max:
            counts[y] = int(max(0, c))
    return counts


def build_matched_panel(
    cohort_df: pd.DataFrame,
    treated_works: Dict[str, Dict[str, Any]],
    control_pool: Dict[str, List[Dict[str, Any]]],
    all_retracted_dois: set[str],
    rel_min: int = -3,
    rel_max: int = 5,
    obs_year_max: int = 2025,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Match each retracted paper 1:1 to a non-retracted paper in the same
    (journal, publication_year) with closest pre-retraction citation count,
    then construct the balanced paper-year panel.
    """
    matched_pairs: List[Dict[str, Any]] = []
    panel_rows: List[Dict[str, Any]] = []
    used_control_ids: set[str] = set()

    for idx, row in cohort_df.iterrows():
        doi = row["doi_norm"]
        work = treated_works.get(doi)
        if not work:
            continue
        source = (work.get("primary_location") or {}).get("source") or {}
        source_id = source.get("id")
        if not source_id:
            continue

        pub_year = int(row["pub_year"])
        ret_year = int(row["ret_year"])
        if ret_year + rel_max > obs_year_max:
            continue

        t_cites = extract_yearly_citations(work, pub_year, obs_year_max)
        pre_years = [y for y in range(pub_year, ret_year) if y >= ret_year + rel_min]
        t_pre_total = sum(t_cites.get(y, 0) for y in pre_years)

        pool_key = f"{source_id}::{pub_year}"
        candidates = control_pool.get(pool_key, [])
        best_ctrl = None
        best_diff = float("inf")
        best_ctrl_cites: Dict[int, int] = {}

        for cand in candidates:
            cid = cand.get("id")
            c_doi = normalize_doi(cand.get("doi"))
            if not cid or cid in used_control_ids:
                continue
            if c_doi and c_doi in all_retracted_dois:
                continue
            if cid == work.get("id"):
                continue

            c_cites = extract_yearly_citations(cand, pub_year, obs_year_max)
            c_pre_total = sum(c_cites.get(y, 0) for y in pre_years)
            diff_total = abs(c_pre_total - t_pre_total)
            traj_dist = sum(abs(c_cites.get(y, 0) - t_cites.get(y, 0)) for y in pre_years)
            caliper = max(3.0, 0.5 * t_pre_total)
            if diff_total <= caliper and traj_dist < best_diff:
                best_diff = traj_dist
                best_ctrl = cand
                best_ctrl_cites = c_cites

        if best_ctrl is None:
            continue

        used_control_ids.add(best_ctrl["id"])
        pair_id = len(matched_pairs) + 1
        reason_group = row["reason_group"]
        subject_group = row.get("subject_group", "Other Sciences")
        ret_lag = int(ret_year - pub_year)

        matched_pairs.append(
            {
                "pair_id": pair_id,
                "treated_doi": doi,
                "control_id": best_ctrl["id"],
                "source_id": source_id,
                "pub_year": pub_year,
                "ret_year": ret_year,
                "ret_lag": ret_lag,
                "reason_group": reason_group,
                "subject_group": subject_group,
                "treated_pre_cites": t_pre_total,
                "control_pre_cites": sum(best_ctrl_cites.get(y, 0) for y in pre_years),
            }
        )

        for k in range(rel_min, rel_max + 1):
            cal_year = ret_year + k
            if cal_year < pub_year or cal_year > obs_year_max:
                continue
            post = int(k >= 0)
            for treated_flag, pid_str, cites_map in (
                (1, f"T_{pair_id}", t_cites),
                (0, f"C_{pair_id}", best_ctrl_cites),
            ):
                panel_rows.append(
                    {
                        "paper_id": pid_str,
                        "pair_id": pair_id,
                        "treated": treated_flag,
                        "year": cal_year,
                        "pub_year": pub_year,
                        "ret_year": ret_year,
                        "ret_lag": ret_lag,
                        "is_slow_lag": int(ret_lag > 2),
                        "rel_time": k,
                        "post": post,
                        "pair_year": f"{pair_id}_{cal_year}",
                        "reason_group": reason_group,
                        "is_misconduct": int(reason_group == "Misconduct/Fraud"),
                        "subject_group": subject_group,
                        "is_biomed": int(subject_group == "Biomedical/Health"),
                        "citations": int(cites_map.get(cal_year, 0)),
                    }
                )

    return pd.DataFrame(panel_rows), pd.DataFrame(matched_pairs)
