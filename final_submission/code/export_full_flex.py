import json
import pandas as pd
import pyfixest as pf
from src.comprehensive_analysis import build_v4_panel

panel, pairs, _ = build_v4_panel()
panel["post_treated"] = panel["post"] * panel["treated"]
panel["pt_slow"] = panel["post_treated"] * panel["is_slow_lag"]

r_terms = []
for c in sorted(panel["reason_5way"].unique()):
    if c != "Honest Error/Unreliable":
        col = "pt_r_" + c.split("/")[0].replace(" ", "_")
        panel[col] = panel["post_treated"] * (panel["reason_5way"] == c).astype(int)
        r_terms.append(col)

s_terms = []
for c in sorted(panel["subject_4way"].unique()):
    if c != "Biomedical/Life Sci":
        col = "pt_s_" + c.split("/")[0].replace(" ", "_")
        panel[col] = panel["post_treated"] * (panel["subject_4way"] == c).astype(int)
        s_terms.append(col)

panel["pre_q"] = pd.qcut(panel["treated_pre_win"].rank(method="first"), 4, labels=["Q1", "Q2", "Q3", "Q4"])
q_terms = []
for q in ("Q2", "Q3", "Q4"):
    col = f"pt_{q}"
    panel[col] = panel["post_treated"] * (panel["pre_q"] == q).astype(int)
    q_terms.append(col)

ry_terms = []
for ry in range(2016, 2021):
    col = f"pt_ry_{ry}"
    panel[col] = panel["post_treated"] * (panel["ret_year"] == ry).astype(int)
    ry_terms.append(col)

py_terms = []
for py in range(2013, 2019):
    col = f"pt_py_{py}"
    panel[col] = panel["post_treated"] * (panel["pub_year"] == py).astype(int)
    py_terms.append(col)

all_rhs = " + ".join(["post_treated", "pt_slow"] + r_terms + s_terms + q_terms + ry_terms + py_terms)
fit_flex = pf.fepois(f"citations ~ {all_rhs} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
fit_flex.tidy().to_csv("outputs_v4/table_flex_full_coefs_v4.csv")
print("=== FLEXIBLE MODEL ALL COEFFICIENTS (N=", fit_flex._N, ") ===")
print(fit_flex.tidy()[["Estimate", "Std. Error", "Pr(>|t|)"]].to_string())

# Check Reason & Subject shares across matched pairs
print("\n=== REASON 5-WAY SHARES ===")
print((pairs["reason_5way"].value_counts(normalize=True) * 100).round(1).to_string())
print("\n=== SUBJECT 4-WAY SHARES ===")
print((pairs["subject_4way"].value_counts(normalize=True) * 100).round(1).to_string())

# Check OpenAlex work types in treated vs control
tw = json.loads(open("outputs_v4/cache_treated_works.json", encoding="utf-8").read())
cp = json.loads(open("outputs_v4/cache_control_pool.json", encoding="utf-8").read())
ctrl_by_id = {w["id"]: w for lst in cp.values() for w in lst if w.get("id")}
t_types = pd.Series([tw[d].get("type") for d in pairs["treated_doi"] if d in tw]).value_counts().to_dict()
c_types = pd.Series([ctrl_by_id[cid].get("type") for cid in pairs["control_id"] if cid in ctrl_by_id]).value_counts().to_dict()
print("\n=== OPENALEX TYPES ===", "Treated:", t_types, "Control:", c_types)
