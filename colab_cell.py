# ==============================================================================
# ALL-IN-ONE GOOGLE COLAB CELL: Retraction Watch + OpenAlex PPML Event Study
# Paste this entire script into a single Google Colab cell and click Run.
# ==============================================================================

import subprocess
import sys

# 1. Install dependencies (only pyfixest is not pre-installed on Colab)
subprocess.check_call(
    [sys.executable, "-m", "pip", "install", "-q", "pyfixest>=0.24.0", "scipy", "matplotlib", "pandas", "requests"]
)

import getpass
import json
import os
import re
import time
import zipfile
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import pyfixest as pf
import requests
from scipy import stats

# 2. Prompt for OpenAlex API key
API_KEY = os.environ.get("OPENALEX_API_KEY", "").strip()
if not API_KEY:
    API_KEY = getpass.getpass("Enter your free OpenAlex API key (press Enter to try unauthenticated): ").strip()

WORK_DIR = Path("retraction_ppml_outputs")
WORK_DIR.mkdir(parents=True, exist_ok=True)

RETRACTION_WATCH_URL = "https://gitlab.com/crossref/retraction-watch-data/-/raw/main/retraction_watch.csv"
OPENALEX_WORKS_URL = "https://api.openalex.org/works"
MAX_PAPERS = 1500  # Adjust higher if desired; 1,500 papers fits comfortably in OpenAlex free daily budget
REL_MIN, REL_MAX, OBS_YEAR_MAX = -3, 5, 2025

MISCONDUCT_KEYWORDS = (
    "falsification", "fabrication", "plagiarism", "duplication", "manipulation",
    "fake peer review", "compromised peer review", "misconduct", "ethical violations",
    "forged", "fraud",
)


def classify_reason(reason_str):
    if not isinstance(reason_str, str) or not reason_str.strip():
        return "Error/Other"
    lower = reason_str.lower()
    return "Misconduct/Fraud" if any(kw in lower for kw in MISCONDUCT_KEYWORDS) else "Error/Other"


def normalize_doi(doi):
    if not isinstance(doi, str):
        return None
    cleaned = re.sub(r"^https?://(dx\.)?doi\.org/", "", doi.strip().lower())
    if not cleaned or cleaned in {"unavailable", "na", "n/a", "none", "nan"} or not cleaned.startswith("10."):
        return None
    return cleaned


print("[1/5] Downloading Crossref Retraction Watch CSV (~64 MB)...")
rw_csv = WORK_DIR / "retraction_watch.csv"
if not rw_csv.exists() or rw_csv.stat().st_size < 1_000_000:
    resp = requests.get(RETRACTION_WATCH_URL, stream=True, timeout=120)
    resp.raise_for_status()
    with open(rw_csv, "wb") as f:
        for chunk in resp.iter_content(chunk_size=1024 * 1024):
            if chunk:
                f.write(chunk)

print("[2/5] Filtering Retraction Watch cohort (pub 2012-2018, ret 2015-2020)...")
rw_df = pd.read_csv(rw_csv, low_memory=False)
rw_df["doi_norm"] = rw_df["OriginalPaperDOI"].apply(normalize_doi)
all_retracted_dois = set(rw_df["doi_norm"].dropna().unique())

rw_df["pub_year"] = pd.to_datetime(rw_df["OriginalPaperDate"], errors="coerce").dt.year
rw_df["ret_year"] = pd.to_datetime(rw_df["RetractionDate"], errors="coerce").dt.year
mask = (
    rw_df["doi_norm"].notna()
    & rw_df["pub_year"].between(2012, 2018)
    & rw_df["ret_year"].between(2015, 2020)
    & (rw_df["ret_year"] > rw_df["pub_year"] + 1)
)
if "RetractionNature" in rw_df.columns:
    mask &= rw_df["RetractionNature"].astype(str).str.lower().str.contains("retraction")

cohort_df = rw_df.loc[mask].drop_duplicates(subset=["doi_norm"]).reset_index(drop=True)
cohort_df["pub_year"] = cohort_df["pub_year"].astype(int)
cohort_df["ret_year"] = cohort_df["ret_year"].astype(int)
cohort_df["reason_group"] = cohort_df["Reason"].apply(classify_reason)
if len(cohort_df) > MAX_PAPERS:
    cohort_df = cohort_df.sample(n=MAX_PAPERS, random_state=42).reset_index(drop=True)
print(f"      Cohort size: {len(cohort_df):,} retracted papers.")


class OpenAlexClient:
    def __init__(self, api_key="", min_delay=0.12, max_retries=6):
        self.api_key = api_key
        self.min_delay = min_delay
        self.max_retries = max_retries
        self.session = requests.Session()
        self._last_req = 0.0

    def get(self, params):
        req_params = dict(params)
        if self.api_key:
            req_params["api_key"] = self.api_key
        for attempt in range(self.max_retries):
            elapsed = time.time() - self._last_req
            if elapsed < self.min_delay:
                time.sleep(self.min_delay - elapsed)
            self._last_req = time.time()
            r = self.session.get(OPENALEX_WORKS_URL, params=req_params, timeout=60)
            if r.status_code == 200:
                return r.json()
            if r.status_code in (429, 500, 502, 503, 504):
                wait = min(300.0, (2 ** attempt) * 5.0)
                print(f"      [OpenAlex HTTP {r.status_code}] Rate-limit/transient pause: sleeping {wait:.0f}s...")
                time.sleep(wait)
                continue
            r.raise_for_status()
        raise RuntimeError("OpenAlex request failed after max retries.")


client = OpenAlexClient(api_key=API_KEY)
select_fields = "id,doi,publication_year,type,cited_by_count,counts_by_year,primary_location,is_retracted"

print("[3/5] Fetching retracted works from OpenAlex (with checkpointing)...")
treated_cache = WORK_DIR / "cache_treated_works.json"
treated_works = json.loads(treated_cache.read_text()) if treated_cache.exists() else {}
remaining_dois = [d for d in cohort_df["doi_norm"].tolist() if d not in treated_works]

for i in range(0, len(remaining_dois), 50):
    batch = remaining_dois[i : i + 50]
    doi_filter = "|".join(f"https://doi.org/{d}" for d in batch)
    data = client.get({"filter": f"doi:{doi_filter}", "per-page": 50, "select": select_fields})
    for w in data.get("results", []):
        wd = normalize_doi(w.get("doi"))
        if wd:
            treated_works[wd] = w
    treated_cache.write_text(json.dumps(treated_works))

source_year_pairs = sorted({
    (((treated_works[d].get("primary_location") or {}).get("source") or {}).get("id"), int(py))
    for d, py in zip(cohort_df["doi_norm"], cohort_df["pub_year"])
    if d in treated_works and ((treated_works[d].get("primary_location") or {}).get("source") or {}).get("id")
})

print(f"[4/5] Fetching matched control candidates across {len(source_year_pairs):,} (journal, year) cells...")
ctrl_cache = WORK_DIR / "cache_control_pool.json"
control_pool = json.loads(ctrl_cache.read_text()) if ctrl_cache.exists() else {}
for idx, (src_id, py) in enumerate(source_year_pairs):
    key = f"{src_id}::{py}"
    if key in control_pool:
        continue
    short_src = src_id.split("/")[-1]
    data = client.get({
        "filter": f"primary_location.source.id:{short_src},publication_year:{py},is_retracted:false,type:article",
        "per-page": 25,
        "sample": 25,
        "seed": 42,
        "select": select_fields,
    })
    control_pool[key] = data.get("results", [])
    if idx % 20 == 0 or idx == len(source_year_pairs) - 1:
        ctrl_cache.write_text(json.dumps(control_pool))


def extract_cites(work, y_min, y_max):
    counts = {y: 0 for y in range(y_min, y_max + 1)}
    for entry in work.get("counts_by_year", []) or []:
        y, c = entry.get("year"), entry.get("cited_by_count", 0)
        if isinstance(y, int) and y_min <= y <= y_max:
            counts[y] = int(max(0, c))
    return counts


matched_pairs, panel_rows, used_ctrl = [], [], set()
for _, row in cohort_df.iterrows():
    doi = row["doi_norm"]
    work = treated_works.get(doi)
    if not work:
        continue
    src_id = ((work.get("primary_location") or {}).get("source") or {}).get("id")
    if not src_id:
        continue
    py, ry = int(row["pub_year"]), int(row["ret_year"])
    if ry + REL_MAX > OBS_YEAR_MAX:
        continue

    t_cites = extract_cites(work, py, OBS_YEAR_MAX)
    pre_years = [y for y in range(py, ry) if y >= ry + REL_MIN]
    t_pre = sum(t_cites.get(y, 0) for y in pre_years)

    best_ctrl, best_diff, best_c_cites = None, float("inf"), {}
    for cand in control_pool.get(f"{src_id}::{py}", []):
        cid, c_doi = cand.get("id"), normalize_doi(cand.get("doi"))
        if not cid or cid in used_ctrl or cid == work.get("id") or (c_doi and c_doi in all_retracted_dois):
            continue
        c_cites = extract_cites(cand, py, OBS_YEAR_MAX)
        diff = abs(sum(c_cites.get(y, 0) for y in pre_years) - t_pre)
        if diff < best_diff:
            best_diff, best_ctrl, best_c_cites = diff, cand, c_cites

    if best_ctrl is None:
        continue
    used_ctrl.add(best_ctrl["id"])
    pair_id = len(matched_pairs) + 1
    rg = row["reason_group"]
    matched_pairs.append({
        "pair_id": pair_id, "treated_doi": doi, "control_id": best_ctrl["id"],
        "source_id": src_id, "pub_year": py, "ret_year": ry, "reason_group": rg,
        "treated_pre_cites": t_pre, "control_pre_cites": sum(best_c_cites.get(y, 0) for y in pre_years),
    })
    for k in range(REL_MIN, REL_MAX + 1):
        yr = ry + k
        if yr < py or yr > OBS_YEAR_MAX:
            continue
        for tr, pid_str, cmap in ((1, f"T_{pair_id}", t_cites), (0, f"C_{pair_id}", best_c_cites)):
            panel_rows.append({
                "paper_id": pid_str, "pair_id": pair_id, "treated": tr, "year": yr,
                "pub_year": py, "ret_year": ry, "rel_time": k, "post": int(k >= 0),
                "pair_year": f"{pair_id}_{yr}", "reason_group": rg,
                "is_misconduct": int(rg == "Misconduct/Fraud"), "citations": int(cmap.get(yr, 0)),
            })

panel_df = pd.DataFrame(panel_rows)
pairs_df = pd.DataFrame(matched_pairs)
print(f"      Matched {len(pairs_df):,} pairs ({len(panel_df):,} paper-years). Running PPML regressions...")

print("[5/5] Estimating PPML DiD & Event-Study models...")
# Table 1: Summary Stats
t1_rows = []
for tr, glabel in ((1, "Retracted (Treated)"), (0, "Matched Control")):
    sub = panel_df[panel_df["treated"] == tr]
    for plabel, m in (("All Years", pd.Series(True, index=sub.index)), ("Pre-Retraction (k < 0)", sub["post"] == 0), ("Post-Retraction (k >= 0)", sub["post"] == 1)):
        s = sub.loc[m, "citations"]
        t1_rows.append({
            "Group": glabel, "Period": plabel, "N_Papers": int(sub.loc[m, "paper_id"].nunique()),
            "N_Paper_Years": int(len(s)), "Mean_Citations": float(s.mean()), "SD_Citations": float(s.std(ddof=1)),
            "Median_Citations": float(s.median()), "Zero_Share": float((s == 0).mean()),
        })
table1 = pd.DataFrame(t1_rows)

# Table 2: Static PPML DiD
panel_df["post_treated"] = panel_df["post"] * panel_df["treated"]
panel_df["post_treated_misconduct"] = panel_df["post_treated"] * panel_df["is_misconduct"]

def extract_row(fit, term, name):
    r = fit.tidy().loc[term]
    b, se = float(r["Estimate"]), float(r["Std. Error"])
    return {
        "Model": name, "Term": term, "Beta": b, "SE": se, "Z_stat": float(r["t value"]),
        "P_value": float(r["Pr(>|t|)"]), "IRR": float(np.exp(b)),
        "IRR_CI_Low": float(np.exp(b - 1.96 * se)), "IRR_CI_High": float(np.exp(b + 1.96 * se)),
        "Pct_Change": float((np.exp(b) - 1.0) * 100.0), "N_Obs": int(fit._N),
    }

fit_twfe = pf.fepois("citations ~ post_treated | paper_id + year", data=panel_df, vcov={"CRV1": "pair_id"})
fit_py = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel_df, vcov={"CRV1": "pair_id"})
fit_het = pf.fepois("citations ~ post_treated + post_treated_misconduct | paper_id + year", data=panel_df, vcov={"CRV1": "pair_id"})
table2 = pd.DataFrame([
    extract_row(fit_twfe, "post_treated", "1. Baseline TWFE PPML"),
    extract_row(fit_py, "post_treated", "2. Pair x Year FE PPML"),
    extract_row(fit_het, "post_treated", "3. Heterogeneity (Base: Error/Other)"),
    extract_row(fit_het, "post_treated_misconduct", "3. Heterogeneity (Interaction: Misconduct/Fraud)"),
])

# Table 3: Event Study PPML
est_times = [k for k in sorted(panel_df["rel_time"].unique()) if k != -1]
icols, col_to_k = [], {}
for k in est_times:
    cname = f"D_k_{'m' + str(abs(k)) if k < 0 else 'p' + str(k)}"
    panel_df[cname] = ((panel_df["rel_time"] == k) & (panel_df["treated"] == 1)).astype(int)
    icols.append(cname)
    col_to_k[cname] = k

fit_es = pf.fepois(f"citations ~ {' + '.join(icols)} | paper_id + year", data=panel_df, vcov={"CRV1": "pair_id"})
tidy_es = fit_es.tidy()
es_rows = [{"rel_time": -1, "Beta": 0.0, "SE": 0.0, "CI_Low": 0.0, "CI_High": 0.0, "IRR": 1.0, "IRR_CI_Low": 1.0, "IRR_CI_High": 1.0, "P_value": np.nan, "N_Obs": int(fit_es._N)}]
for c in icols:
    b = float(tidy_es.loc[c, "Estimate"])
    se = float(tidy_es.loc[c, "Std. Error"])
    p = float(tidy_es.loc[c, "Pr(>|t|)"])
    es_rows.append({
        "rel_time": col_to_k[c], "Beta": b, "SE": se, "CI_Low": b - 1.96 * se, "CI_High": b + 1.96 * se,
        "IRR": float(np.exp(b)), "IRR_CI_Low": float(np.exp(b - 1.96 * se)), "IRR_CI_High": float(np.exp(b + 1.96 * se)),
        "P_value": p, "N_Obs": int(fit_es._N),
    })
table3 = pd.DataFrame(es_rows).sort_values("rel_time").reset_index(drop=True)

pre_cols = [c for c, k in col_to_k.items() if k < -1 and c in tidy_es.index]
pre_p = np.nan
pre_chi2 = np.nan
if pre_cols:
    cnames = list(tidy_es.index)
    idxs = [cnames.index(c) for c in pre_cols]
    b_pre = tidy_es.loc[pre_cols, "Estimate"].to_numpy(dtype=float)
    v_pre = np.asarray(fit_es._vcov, dtype=float)[np.ix_(idxs, idxs)]
    pre_chi2 = float(b_pre.T @ np.linalg.pinv(v_pre) @ b_pre)
    pre_p = float(1.0 - stats.chi2.cdf(pre_chi2, len(pre_cols)))

# Save CSVs & Figure 1
table1.to_csv(WORK_DIR / "table1_summary_stats.csv", index=False)
table2.to_csv(WORK_DIR / "table2_ppml_did.csv", index=False)
table3.to_csv(WORK_DIR / "table3_event_study_coefs.csv", index=False)
pairs_df.to_csv(WORK_DIR / "matched_pairs_metadata.csv", index=False)

plt.rcParams.update({"font.family": "sans-serif", "font.size": 10, "axes.spines.top": False, "axes.spines.right": False})
fig, ax = plt.subplots(figsize=(7.5, 4.6), dpi=300)
x, y = table3["rel_time"].to_numpy(), table3["Beta"].to_numpy()
ax.axvspan(-0.5, x.max() + 0.4, color="#f3f4f6", alpha=0.85, zorder=0)
ax.axhline(0.0, color="#374151", linewidth=0.9, zorder=1)
ax.axvline(-0.5, color="#b91c1c", linestyle="--", linewidth=1.2, zorder=2)
ax.errorbar(x, y, yerr=[y - table3["CI_Low"].to_numpy(), table3["CI_High"].to_numpy() - y],
            fmt="o-", color="#1d4ed8", ecolor="#60a5fa", elinewidth=1.8, capsize=4, markersize=6, linewidth=1.6, zorder=3,
            label="PPML log-point estimate (95% CI)")
ax.scatter([-1], [0], color="#111827", s=45, zorder=4, label="Reference (k = -1)")
ax.set_xticks(x)
ax.set_xlabel("Years Relative to Retraction (k = t − Retraction Year)", fontsize=10.5)
ax.set_ylabel("PPML Estimate (Log Citation Ratio)", fontsize=10.5)
ax.set_title("Event-Study PPML Estimates of Post-Retraction Citation Dynamics", fontsize=11.5, fontweight="bold", pad=10)
ax.text(0.02, 0.05, f"Matched pairs: {len(pairs_df):,}\nN (obs): {int(table3['N_Obs'].iloc[0]):,}\nPre-trend Wald p = {pre_p:.3f}",
        transform=ax.transAxes, fontsize=8.5, verticalalignment="bottom",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="white", edgecolor="#d1d5db"))
ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor="#e5e7eb", fontsize=8.5)
fig.tight_layout()
fig_path = WORK_DIR / "figure1_event_study.png"
fig.savefig(fig_path, dpi=300, bbox_inches="tight")
plt.show()

summary_lines = [
    "=== RETRACTION WATCH + OPENALEX PPML SUMMARY ===",
    f"Matched pairs: {len(pairs_df):,}",
    f"Total panel observations: {len(panel_df):,}",
    f"Pre-trend Wald chi2({len(pre_cols)}): {pre_chi2:.4f} (p = {pre_p:.4f})",
    "",
    "--- Table 1: Summary Statistics ---",
    table1.to_string(index=False),
    "",
    "--- Table 2: Static PPML DiD & Heterogeneity ---",
    table2.to_string(index=False),
    "",
    "--- Table 3: Event-Study PPML Coefficients ---",
    table3.to_string(index=False),
]
summary_txt = "\n".join(summary_lines)
(WORK_DIR / "console_summary.txt").write_text(summary_txt, encoding="utf-8")
print("\n" + summary_txt)

zip_path = Path("retraction_ppml_outputs.zip")
with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
    for fname in ("table1_summary_stats.csv", "table2_ppml_did.csv", "table3_event_study_coefs.csv",
                  "matched_pairs_metadata.csv", "figure1_event_study.png", "console_summary.txt"):
        zf.write(WORK_DIR / fname, arcname=fname)

print(f"\nSaved {zip_path.resolve()}!")
try:
    from google.colab import files
    files.download(str(zip_path))
except ImportError:
    pass
