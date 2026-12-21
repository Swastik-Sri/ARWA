import json
from pathlib import Path
import numpy as np
import pandas as pd
import pyfixest as pf
from src.comprehensive_analysis import build_v4_panel

def main():
    panel_all, pairs, _ = build_v4_panel(Path("outputs_v4"))
    panel_all["post_treated"] = panel_all["post"] * panel_all["treated"]
    panel_all["pt_slow"] = panel_all["post_treated"] * panel_all["is_slow_lag"]
    v3_dois = set(pd.read_csv("outputs_v3/matched_pairs_metadata.csv")["treated_doi"])
    rand_pids = set(pairs.loc[pairs["treated_doi"].isin(v3_dois), "pair_id"])
    panel = panel_all[panel_all["pair_id"].isin(rand_pids)].copy()
    p_rand = pairs[pairs["pair_id"].isin(rand_pids)]
    tw = json.loads(Path("outputs_v4/cache_treated_works.json").read_text(encoding="utf-8"))
    non_art = [tw.get(d, {}).get("type", "unknown") for d in p_rand["treated_doi"] if tw.get(d, {}).get("type") != "article"]
    print("Random pairs:", len(p_rand), "Fast(<=2):", int((p_rand["ret_lag"]<=2).sum()), "Slow(>=3):", int((p_rand["ret_lag"]>=3).sum()))
    print("Non-article types in random pool:", len(non_art), pd.Series(non_art).value_counts().to_dict())

    fit_lag = pf.fepois("citations ~ post_treated + pt_slow | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    t = fit_lag.tidy()
    b_f = float(t.loc["post_treated", "Estimate"]); se_f = float(t.loc["post_treated", "Std. Error"])
    b_i = float(t.loc["pt_slow", "Estimate"]); se_i = float(t.loc["pt_slow", "Std. Error"])
    p_col = [c for c in t.columns if "Pr" in c][0]
    vc = fit_lag._vcov
    b_s = b_f + b_i
    se_s = float(np.sqrt(vc[0,0] + vc[1,1] + 2*vc[0,1]))
    print(f"Lag=2 Fast: Beta={b_f:.4f} (SE={se_f:.4f}), IRR={np.exp(b_f):.3f}, Pct={(np.exp(b_f)-1)*100:.1f}%")
    print(f"Slow Int: Beta={b_i:.4f} (SE={se_i:.4f}), p={float(t.loc['pt_slow', p_col]):.4f}")
    print(f"Slow Combined: Beta={b_s:.4f} (SE={se_s:.4f}), IRR={np.exp(b_s):.3f}, Pct={(np.exp(b_s)-1)*100:.1f}%")

    f_f = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["ret_lag"]<=2], vcov={"CRV1": "pair_id"})
    f_s = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["ret_lag"]>=3], vcov={"CRV1": "pair_id"})
    print(f"Separate Fast N={f_f._N} (matched={int((p_rand['ret_lag']<=2).sum())}), b={f_f.tidy().loc['post_treated','Estimate']:.4f}")
    print(f"Separate Slow N={f_s._N} (matched={int((p_rand['ret_lag']>=3).sum())}), b={f_s.tidy().loc['post_treated','Estimate']:.4f}")

    # Check exact unique surviving pairs for Table 3A:
    for name, fe in [("1a. TWFE", "paper_id + year"), ("1c. JY", "paper_id + source_year"), ("1d. PY", "paper_id + pair_year")]:
        f = pf.fepois(f"citations ~ post_treated | {fe}", data=panel, vcov={"CRV1": "pair_id"})
        print(name, "N_Obs:", f._N, "fixef_removed:", f._fixef_removed if hasattr(f, "_fixef_removed") else "")

    # Check why quartiles sum to 37608 vs 37609:
    panel["pre_q"] = pd.qcut(panel["treated_pre_win"].rank(method="first"), 4, labels=["Q1", "Q2", "Q3", "Q4"])
    for q in ["Q1", "Q2", "Q3", "Q4"]:
        fq_def = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pre_q"] == q], vcov={"CRV1": "pair_id"})
        fq_none = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=panel[panel["pre_q"] == q], vcov={"CRV1": "pair_id"}, fixef_rm="none")
        print(q, "raw:", int((panel["pre_q"]==q).sum()), "def_rm:", fq_def._N, "none_rm:", fq_none._N)

if __name__ == "__main__":
    main()
