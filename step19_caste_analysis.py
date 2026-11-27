from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats

ROOT = Path(__file__).resolve().parent
CLEAN = ROOT / "PMAY_clean"
OUT_DIR = CLEAN / "report_outputs"

panel = pd.read_csv(CLEAN / "panel.csv", low_memory=False, encoding="utf-8-sig")
f10 = pd.read_csv(CLEAN / "F10_district_year.csv", low_memory=False, encoding="utf-8-sig")
cl = pd.read_csv(OUT_DIR / "cluster_assignments_active.csv", encoding="utf-8-sig")
blk = pd.read_csv(OUT_DIR / "blackout_blocks_80.csv", encoding="utf-8-sig")

# =====================================================================
# 1. F10 DIRECT CASTE INSTALMENT PROGRESSION (31 DISTRICTS, 2023-26)
# =====================================================================
print("=== 1. F10 INSTALMENT DISBURSEMENT BY CASTE (31 DISTRICTS, 2023-24 to 2025-26) ===")
f10_3 = f10[f10["financial_year"].isin(["2023-2024", "2024-2025", "2025-2026"])].copy()
groups = ["sc", "st", "minority", "others", "total"]
for inst in [1, 2, 3, 4]:
    for g in groups:
        c = f"f10_inst{inst}_{g}"
        if c in f10_3.columns:
            f10_3[c] = pd.to_numeric(f10_3[c], errors="coerce")

rows = []
for g in groups:
    i1 = f10_3[f"f10_inst1_{g}"].sum()
    i2 = f10_3[f"f10_inst2_{g}"].sum()
    i3 = f10_3[f"f10_inst3_{g}"].sum()
    i4 = f10_3[f"f10_inst4_{g}"].sum()
    rows.append({
        "group": g.upper(),
        "inst1": i1, "inst2": i2, "inst3": i3, "inst4": i4,
        "inst2_to_inst1_pct": 100 * i2 / i1 if i1 else np.nan,
        "inst3_to_inst1_pct": 100 * i3 / i1 if i1 else np.nan,
    })
f10_tbl = pd.DataFrame(rows)
tot_i1 = f10_tbl.loc[f10_tbl["group"] == "TOTAL", "inst1"].values[0]
tot_i3 = f10_tbl.loc[f10_tbl["group"] == "TOTAL", "inst3"].values[0]
f10_tbl["share_of_inst1_pct"] = 100 * f10_tbl["inst1"] / tot_i1
f10_tbl["share_of_inst3_pct"] = 100 * f10_tbl["inst3"] / tot_i3
print(f10_tbl.round(2).to_string(index=False))

# Check if F10 values are counts or rupees (print sample district row)
print("\nSample F10 row (to verify units: beneficiaries vs. Rs/lakhs):")
print(f10_3[["financial_year", "canonical_district", "f10_inst1_files", "f10_inst1_sc", "f10_inst1_st", "f10_inst1_total"]].head(3).to_string(index=False))

# =====================================================================
# 2. E1 CASTE SHARES vs. K-MEANS CLUSTERS & 80 MIS BLACKOUT BLOCKS
# =====================================================================
p25 = panel[panel["financial_year"] == "2025-2026"].copy()
for c in ["e1_total_households", "e1_sc", "e1_st",
          "b3_funds_sc", "b3_funds_st", "b3_funds_minority", "b3_funds_others", "b3_funds_total",
          "i2_gp_total", "i2_gp_priority_done_sc", "i2_gp_priority_done_st",
          "i2_gp_priority_done_minority", "i2_gp_priority_done_others",
          "i2_gp_appellate_verified_sc", "i2_gp_appellate_verified_st",
          "i2_gp_appellate_verified_minority", "i2_gp_appellate_verified_others"]:
    p25[c] = pd.to_numeric(p25[c], errors="coerce")

e1hh = p25["e1_total_households"].replace(0, np.nan)
p25["e1_sc_share"] = 100 * p25["e1_sc"] / e1hh
p25["e1_st_share"] = 100 * p25["e1_st"] / e1hh
p25["e1_scst_share"] = p25["e1_sc_share"] + p25["e1_st_share"]

print("\n=== 2A. E1 SECC CASTE SHARES ACROSS K-MEANS CLUSTERS (ACTIVE BLOCKS) ===")
cl_e1 = cl.merge(p25[["block_id", "e1_sc_share", "e1_st_share", "e1_scst_share"]], on="block_id", how="left").dropna(subset=["e1_sc_share"])
print(f"Active clustered blocks with E1 data: n = {len(cl_e1)} of {len(cl)}")
print(cl_e1.groupby("cluster")[["e1_sc_share", "e1_st_share", "e1_scst_share", "cum_rate_1000"]].agg(["count", "mean", "median"]).loc[["Low", "Moderate", "High"]].round(2).to_string())

for col in ["e1_sc_share", "e1_st_share", "e1_scst_share"]:
    g_vals = [cl_e1.loc[cl_e1["cluster"] == k, col] for k in ["Low", "Moderate", "High"]]
    H, pval = stats.kruskal(*g_vals)
    r, pr = stats.spearmanr(cl_e1[col], cl_e1["cum_rate_1000"])
    print(f"  {col:<15}: Kruskal-Wallis H={H:.2f} (p={pval:.4f}) | Spearman vs 9-yr rate: rho={r:.3f} (p={pr:.4f})")

print("\n=== 2B. E1 CASTE SHARES: MIS BLACKOUT (n=80) vs ACTIVE BLOCKS ===")
p25["is_blackout"] = p25["block_id"].isin(set(blk["block_id"]))
b_e1 = p25.dropna(subset=["e1_sc_share"])
print(b_e1.groupby("is_blackout")[["e1_sc_share", "e1_st_share", "e1_scst_share"]].agg(["count", "mean", "median"]).round(2).to_string())
for col in ["e1_sc_share", "e1_st_share", "e1_scst_share"]:
    a = b_e1.loc[~b_e1["is_blackout"], col]
    b = b_e1.loc[b_e1["is_blackout"], col]
    u, pval = stats.mannwhitneyu(a, b, alternative="two-sided")
    print(f"  {col:<15}: Mann-Whitney U p={pval:.4f}")

# =====================================================================
# 3. B3 FUNDS (2025-26) vs. E1 SECC HOUSEHOLD SHARE (PROPORTIONALITY)
# =====================================================================
print("\n=== 3. B3 FUNDS SHARE (2025-26) vs. E1 HOUSEHOLD SHARE ===")
b3_tot = p25["b3_funds_total"].replace(0, np.nan)
p25["b3_sc_share"] = 100 * p25["b3_funds_sc"] / b3_tot
p25["b3_st_share"] = 100 * p25["b3_funds_st"] / b3_tot
b3_e1 = p25.dropna(subset=["b3_sc_share", "e1_sc_share"]).copy()
b3_e1["sc_gap_pp"] = b3_e1["b3_sc_share"] - b3_e1["e1_sc_share"]
b3_e1["st_gap_pp"] = b3_e1["b3_st_share"] - b3_e1["e1_st_share"]
print(f"Blocks with both B3 (2025-26) and E1: n = {len(b3_e1)}")
print(b3_e1[["e1_sc_share", "b3_sc_share", "sc_gap_pp", "e1_st_share", "b3_st_share", "st_gap_pp"]].describe().T[["mean", "50%", "std", "min", "max"]].round(2).to_string())

# =====================================================================
# 4. I2 GP ADMINISTRATIVE READINESS BY CASTE (2025-26)
# =====================================================================
print("\n=== 4. I2 GP READINESS SHARES BY CASTE (2025-26, n=231) ===")
gp = p25["i2_gp_total"].replace(0, np.nan)
i2_rows = []
for g in ["sc", "st", "minority", "others"]:
    prio = 100 * p25[f"i2_gp_priority_done_{g}"] / gp
    appl = 100 * p25[f"i2_gp_appellate_verified_{g}"] / gp
    i2_rows.append({
        "group": g.upper(),
        "priority_done_mean_pct": prio.mean(),
        "priority_done_med_pct": prio.median(),
        "appellate_ver_mean_pct": appl.mean(),
        "gap_prio_minus_appl_pp": (prio - appl).mean(),
    })
print(pd.DataFrame(i2_rows).round(2).to_string(index=False))