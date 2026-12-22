import json
from pathlib import Path
import numpy as np
import pandas as pd
import pyfixest as pf
from src.comprehensive_analysis import build_v4_panel


def wald_pre(fit, terms=("es_k_m3", "es_k_m2")) -> float:
    names = list(fit.tidy().index)
    idx = [names.index(t) for t in terms if t in names]
    b = fit.tidy()["Estimate"].to_numpy(dtype=float)[idx]
    V = fit._vcov[np.ix_(idx, idx)]
    from scipy.stats import chi2
    stat = float(b.T @ np.linalg.inv(V) @ b)
    return float(1.0 - chi2.cdf(stat, df=len(idx)))


def main():
    panel_all, pairs, _ = build_v4_panel(Path("outputs_v4"))
    panel_all["post_treated"] = panel_all["post"] * panel_all["treated"]
    panel_all["pt_slow"] = panel_all["post_treated"] * panel_all["is_slow_lag"]
    v3_dois = set(pd.read_csv("outputs_v3/matched_pairs_metadata.csv")["treated_doi"])
    rand_pids = set(pairs.loc[pairs["treated_doi"].isin(v3_dois), "pair_id"])
    panel = panel_all[panel_all["pair_id"].isin(rand_pids)].copy()
    p_rand = pairs[pairs["pair_id"].isin(rand_pids)].copy()
    tw = json.loads(Path("outputs_v4/cache_treated_works.json").read_text(encoding="utf-8"))

    print("Exact reason_5way counts:", p_rand["reason_5way"].value_counts().to_dict())
    print("Exact subject_4way counts:", p_rand["subject_4way"].value_counts().to_dict())

    cov_rows = []
    for _, r in p_rand.iterrows():
        d = str(r["treated_doi"]).lower().strip()
        w = tw.get(d, {})
        pl = w.get("primary_location") or {}
        src = pl.get("source") or {}
        sn = str(r["source_name"])
        is_mega = int(any(m in sn for m in (
            "PLoS ONE", "PLOS ONE", "Scientific Reports", "Tumor Biology",
            "Oncotarget", "BioMed Research International", "RSC Advances",
        )))
        cov_rows.append({
            "pair_id": int(r["pair_id"]),
            "src_oa": int(bool(src.get("is_oa", False))),
            "is_oa": int(bool(pl.get("is_oa", False))),
            "is_doaj": int(bool(src.get("is_in_doaj", False))),
            "is_mega": is_mega,
        })
    cov = pd.DataFrame(cov_rows).set_index("pair_id")
    p_rand["src_oa"] = p_rand["pair_id"].map(cov["src_oa"])
    p_rand["is_mega"] = p_rand["pair_id"].map(cov["is_mega"])
    for c in cov.columns:
        panel[c] = panel["pair_id"].map(cov[c])

    print("Top OA journals:", p_rand[p_rand["src_oa"] == 1]["source_name"].value_counts().head(8).to_dict())
    print("Top Non-OA journals:", p_rand[p_rand["src_oa"] == 0]["source_name"].value_counts().head(8).to_dict())

    panel["pt_src_oa"] = panel["post_treated"] * panel["src_oa"]
    panel["pt_mega"] = panel["post_treated"] * panel["is_mega"]
    panel["pre_q"] = pd.qcut(panel["treated_pre_win"].rank(method="first"), 4, labels=["Q1", "Q2", "Q3", "Q4"])
    q_terms = []
    for q in ["Q2", "Q3", "Q4"]:
        panel[f"pt_{q}"] = panel["post_treated"] * (panel["pre_q"] == q).astype(int)
        q_terms.append(f"pt_{q}")

    r_vals = [x for x in sorted(p_rand["reason_5way"].unique()) if x != "Honest Error/Unreliable"]
    r_terms = []
    for rv in r_vals:
        col = "pt_r_" + rv.split("/")[0].replace(" ", "_")
        panel[col] = panel["post_treated"] * (panel["reason_5way"] == rv).astype(int)
        r_terms.append(col)

    s_vals = [x for x in sorted(p_rand["subject_4way"].unique()) if x != "Biomedical/Life Sci"]
    s_terms = []
    for sv in s_vals:
        col = "pt_s_" + sv.split("/")[0].replace(" ", "_")
        panel[col] = panel["post_treated"] * (panel["subject_4way"] == sv).astype(int)
        s_terms.append(col)

    py_terms = []
    for y in sorted(panel["pub_year"].unique())[1:]:
        col = f"pt_py_{y}"
        panel[col] = panel["post_treated"] * (panel["pub_year"] == y).astype(int)
        py_terms.append(col)
    ry_terms = []
    for y in sorted(panel["ret_year"].unique())[1:]:
        col = f"pt_ry_{y}"
        panel[col] = panel["post_treated"] * (panel["ret_year"] == y).astype(int)
        ry_terms.append(col)

    # 1. Exact Table S2 on 2,995 (matching Table 5 Model 5!) + adding OA journal
    f_s2 = pf.fepois(f"citations ~ post_treated + pt_slow + {' + '.join(r_terms + s_terms + q_terms + ry_terms + py_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    print("\n=== EXACT TABLE S2 ON 2,995 (N=37,609) ===")
    print("N_obs:", f_s2._N, "pt_slow:", f_s2.tidy().loc["pt_slow", ["Estimate", "Std. Error", "Pr(>|t|)"]].to_dict())

    f_oa_sat = pf.fepois(f"citations ~ post_treated + pt_src_oa + pt_mega + pt_slow + {' + '.join(r_terms + s_terms + q_terms + ry_terms + py_terms)} | paper_id + pair_year", data=panel, vcov={"CRV1": "pair_id"})
    print("\n=== OA JOURNAL IN FULL SATURATED MODEL (+ Mega + Slow + Reason + Subject + Quartiles + PubYr + RetYr) ===")
    t_oa = f_oa_sat.tidy()
    for k in ("post_treated", "pt_src_oa", "pt_mega", "pt_slow"):
        print(k, t_oa.loc[k, ["Estimate", "Std. Error", "Pr(>|t|)"]].to_dict())

    # 2. OA vs Non-OA separate Pair x Year FE models + pre-trend checks
    for flag, lbl in [(0, "Subscription/Hybrid Journal (src_oa=0)"), (1, "Open-Access Journal (src_oa=1)")]:
        sub = panel[panel["src_oa"] == flag].copy()
        f_stat = pf.fepois("citations ~ post_treated | paper_id + pair_year", data=sub, vcov={"CRV1": "pair_id"})
        r_s = f_stat.tidy().loc["post_treated"]
        ks = [-3, -2, 0, 1, 2, 3, 4, 5]
        icols = []
        for k in ks:
            c = f"es_k_{'m'+str(-k) if k<0 else 'p'+str(k)}"
            sub[c] = ((sub["rel_time"] == k) & (sub["treated"] == 1)).astype(int)
            icols.append(c)
        f_es = pf.fepois(f"citations ~ {' + '.join(icols)} | paper_id + pair_year", data=sub, vcov={"CRV1": "pair_id"})
        wp = wald_pre(f_es)
        print(f"\n--- {lbl} (pairs={int((p_rand['src_oa']==flag).sum())}, N={f_stat._N}) ---")
        print(f"Static: Beta={r_s['Estimate']:.4f} (SE={r_s['Std. Error']:.4f}), Pct={(np.exp(r_s['Estimate'])-1)*100:.1f}%")
        print(f"ES Wald p(-3,-2)={wp:.4f}, k=+5 Beta={f_es.tidy().loc['es_k_p5','Estimate']:.4f} (SE={f_es.tidy().loc['es_k_p5','Std. Error']:.4f})")

    # 3. Tight 20% Caliper Full Check (static, ES full, ES balanced, placebo, OA int inside tight!)
    tight_pids = set(p_rand.loc[(p_rand["treated_pre_win"] - p_rand["control_pre_win"]).abs() <= np.maximum(1.0, 0.2 * p_rand["treated_pre_win"]), "pair_id"])
    sub_t = panel[panel["pair_id"].isin(tight_pids)].copy()
    ks = [-3, -2, 0, 1, 2, 3, 4, 5]
    icols = []
    for k in ks:
        c = f"es_k_{'m'+str(-k) if k<0 else 'p'+str(k)}"
        sub_t[c] = ((sub_t["rel_time"] == k) & (sub_t["treated"] == 1)).astype(int)
        icols.append(c)
    ft_es = pf.fepois(f"citations ~ {' + '.join(icols)} | paper_id + pair_year", data=sub_t, vcov={"CRV1": "pair_id"})
    ft_bal = pf.fepois(f"citations ~ {' + '.join(icols)} | paper_id + pair_year", data=sub_t[sub_t["ret_lag"] >= 3], vcov={"CRV1": "pair_id"})
    ft_oa = pf.fepois("citations ~ post_treated + pt_src_oa | paper_id + pair_year", data=sub_t, vcov={"CRV1": "pair_id"})
    print("\n=== TIGHT 20% CALIPER DIAGNOSTICS (2,456 pairs) ===")
    print("Full ES Wald p:", wald_pre(ft_es), "| Bal ES Wald p:", wald_pre(ft_bal))
    print("Bal k=-3:", ft_bal.tidy().loc["es_k_m3", ["Estimate", "Std. Error", "Pr(>|t|)"]].to_dict())
    print("Tight OA int:", ft_oa.tidy().loc["pt_src_oa", ["Estimate", "Std. Error", "Pr(>|t|)"]].to_dict())

    # 4. Check citing_audit_per_paper split by src_oa!
    aud = pd.read_csv("outputs_v4/citing_audit_per_paper.csv")
    aud["src_oa"] = aud["pair_id"].map(cov["src_oa"])
    for flag, lbl in [(0, "Audit Non-OA Journal"), (1, "Audit OA Journal")]:
        a_s = aud[aud["src_oa"] == flag]
        cc = a_s["n_citing_k0_k1"].sum()
        print(f"{lbl}: papers={len(a_s)}, cites={cc}, notices={a_s['n_notice'].sum()} ({a_s['n_notice'].sum()/cc:.3f}), self={a_s['n_self'].sum()} ({a_s['n_self'].sum()/cc:.3f})")


if __name__ == "__main__":
    main()
