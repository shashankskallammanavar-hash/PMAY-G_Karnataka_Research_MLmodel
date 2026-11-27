from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats
from sklearn.base import clone
from sklearn.cluster import KMeans
from sklearn.dummy import DummyRegressor
from sklearn.ensemble import RandomForestRegressor
from sklearn.linear_model import RidgeCV
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score, silhouette_score
from sklearn.model_selection import GroupKFold
from sklearn.pipeline import make_pipeline
from sklearn.preprocessing import StandardScaler
from xgboost import XGBRegressor

ROOT = Path(__file__).resolve().parent
CLEAN = ROOT / "PMAY_clean"
OUT_DIR = CLEAN / "report_outputs"
OUT_DIR.mkdir(parents=True, exist_ok=True)

panel = pd.read_csv(CLEAN / "panel.csv", low_memory=False, encoding="utf-8-sig")

YEARS = [
    "2017-2018", "2018-2019", "2019-2020", "2020-2021", "2021-2022",
    "2022-2023", "2023-2024", "2024-2025", "2025-2026",
]
p9 = panel[panel["financial_year"].isin(YEARS)].copy()

num_cols = [
    "a1_total_completed", "i1_awaasplus_total_households", "a2_sanctions_geotagged",
    "b1_district_allocation", "i2_gp_total", "i2_gp_priority_done_st", "i2_gp_awaasplus_sc",
    "f9_generated_inst1_beneficiaries", "f9_generated_inst2_beneficiaries",
    "f9_generated_inst3_beneficiaries",
]
for c in num_cols:
    p9[c] = pd.to_numeric(p9[c], errors="coerce")

# Map fixed household denominator & identify blackout + flagged blocks
hh_map = p9.groupby("block_id")["i1_awaasplus_total_households"].first().replace(0, np.nan)
p9["hh"] = p9["block_id"].map(hh_map)
p9["rate_1000"] = 1000 * p9["a1_total_completed"] / p9["hh"]

a1_9yr = p9.groupby("block_id")["a1_total_completed"].sum()
blackout_blocks = set(a1_9yr[a1_9yr == 0].index)

p25 = p9[p9["financial_year"] == "2025-2026"].set_index("block_id")
flagged_blocks = set(p25.index[(p25["a2_sanctions_geotagged"] / p25["hh"]) > 1])

active_ids = set(a1_9yr[a1_9yr > 0].index) - flagged_blocks
p_act = p9[p9["block_id"].isin(active_ids)].dropna(subset=["hh"]).copy()
print(f"Active non-flagged blocks with HH: {p_act['block_id'].nunique()} "
      f"(excluded: {len(blackout_blocks)} blackout, {len(flagged_blocks)} flagged)")

# =====================================================================
# PART 1: TWO-WAY FIXED EFFECTS PANEL REGRESSION (H3: F9 -> A1, 2023-26)
# =====================================================================
def twfe_cluster_ols(df, y_col, x_cols, entity="block_id", time="financial_year"):
    sub = df[[entity, time, y_col] + x_cols].dropna().reset_index(drop=True)
    yrs = sorted(sub[time].unique())
    t_cols = []
    for yr in yrs[1:]:
        cname = f"_yr_{yr}"
        sub[cname] = (sub[time] == yr).astype(float)
        t_cols.append(cname)
    all_x = x_cols + t_cols
    dm = sub[[y_col] + all_x] - sub.groupby(entity)[[y_col] + all_x].transform("mean")
    y = dm[y_col].to_numpy()
    W = dm[all_x].to_numpy()
    beta, _, _, _ = np.linalg.lstsq(W, y, rcond=None)
    resid = y - W @ beta

    N, G, K_W = len(sub), sub[entity].nunique(), W.shape[1]
    XtX_inv = np.linalg.pinv(W.T @ W)
    meat = np.zeros((K_W, K_W))
    for _, idx in sub.groupby(entity).groups.items():
        u = W[idx].T @ resid[idx]
        meat += np.outer(u, u)
    dof = (G / (G - 1)) * ((N - 1) / (N - G - K_W))
    se = np.sqrt(np.diag(dof * (XtX_inv @ meat @ XtX_inv)))
    t_stat = beta / se
    p_val = 2 * stats.t.sf(np.abs(t_stat), df=G - 1)
    r2_within = 1 - np.sum(resid ** 2) / np.sum(y ** 2)

    tbl = pd.DataFrame({
        "coef": beta[:len(x_cols)],
        "se_clust": se[:len(x_cols)],
        "t": t_stat[:len(x_cols)],
        "p": p_val[:len(x_cols)],
    }, index=x_cols).round(4)
    return tbl, N, G, r2_within

p3 = p_act[p_act["financial_year"].isin(["2023-2024", "2024-2025", "2025-2026"])].copy()
p3 = p3.sort_values(["block_id", "financial_year"])
for k in [1, 2, 3]:
    p3[f"f9_i{k}_rate"] = 1000 * p3[f"f9_generated_inst{k}_beneficiaries"] / p3["hh"]
    p3[f"lag_f9_i{k}_rate"] = p3.groupby("block_id")[f"f9_i{k}_rate"].shift(1)
p3["lag_a1_rate"] = p3.groupby("block_id")["rate_1000"].shift(1)

print("\n=== PART 1A: TWO-WAY FE (SAME-YEAR F9 -> A1, 2023-24 to 2025-26) ===")
t1, n1, g1, r1 = twfe_cluster_ols(p3, "rate_1000", ["f9_i1_rate", "f9_i2_rate", "f9_i3_rate"])
print(f"N={n1}, Blocks={g1}, Within-R2={r1:.3f}")
print(t1.to_string())

print("\n=== PART 1B: TWO-WAY FE (LAGGED t-1 F9 -> A1, 2024-25 to 2025-26, ZERO LEAKAGE) ===")
t2, n2, g2, r2 = twfe_cluster_ols(p3, "rate_1000", ["lag_f9_i1_rate", "lag_f9_i2_rate", "lag_f9_i3_rate"])
print(f"N={n2}, Blocks={g2}, Within-R2={r2:.3f}")
print(t2.to_string())

# =====================================================================
# PART 2: LAGGED & CHRONOLOGICAL ML (H8)
# =====================================================================
def score_line(name, y_true, y_pred):
    mae = mean_absolute_error(y_true, y_pred)
    rmse = np.sqrt(mean_squared_error(y_true, y_pred))
    r2 = r2_score(y_true, y_pred)
    print(f"  {name:<20} MAE={mae:6.2f}  RMSE={rmse:6.2f}  R2={r2:7.3f}")

ml_models = {
    "Ridge": make_pipeline(StandardScaler(), RidgeCV(alphas=np.logspace(-2, 3, 20))),
    "RF (shallow)": RandomForestRegressor(n_estimators=300, max_depth=3, min_samples_leaf=10, random_state=42),
    "XGB (shallow)": XGBRegressor(
        n_estimators=100, max_depth=2, learning_rate=0.05,
        min_child_weight=10, subsample=0.8, reg_lambda=10.0, random_state=42
    ),
}

# 2A: Predict 2025-26 using 2024-25 lags + B1 + I2 (5-fold district GroupKFold)
b1_24 = p_act[p_act["financial_year"] == "2024-2025"][["block_id", "b1_district_allocation"]]
m25 = p3[p3["financial_year"] == "2025-2026"].merge(b1_24, on="block_id", how="left", suffixes=("", "_24"))
m25["b1_alloc_log"] = np.log1p(m25["b1_district_allocation_24"] / m25["hh"])
gp = m25["i2_gp_total"].replace(0, np.nan)
m25["i2_sc_share"] = m25["i2_gp_awaasplus_sc"] / gp
m25["i2_st_share"] = m25["i2_gp_priority_done_st"] / gp

feats_2a = ["lag_a1_rate", "lag_f9_i1_rate", "lag_f9_i2_rate", "lag_f9_i3_rate",
            "b1_alloc_log", "i2_sc_share", "i2_st_share"]
d2a = m25.dropna(subset=feats_2a + ["rate_1000"]).reset_index(drop=True)
X, y, g = d2a[feats_2a], d2a["rate_1000"].to_numpy(), d2a["canonical_district"]

print(f"\n=== PART 2A: 2025-26 OUT-OF-DISTRICT CV WITH 2024-25 LAGS (n={len(d2a)}) ===")
score_line("Baseline (prev yr)", y, d2a["lag_a1_rate"].to_numpy())
oof_mean = np.zeros(len(y))
for tr, te in GroupKFold(n_splits=5).split(X, y, g):
    oof_mean[te] = DummyRegressor(strategy="mean").fit(X.iloc[tr], y[tr]).predict(X.iloc[te])
score_line("Baseline (mean)", y, oof_mean)
for name, base in ml_models.items():
    oof = np.zeros(len(y))
    for tr, te in GroupKFold(n_splits=5).split(X, y, g):
        oof[te] = clone(base).fit(X.iloc[tr], y[tr]).predict(X.iloc[te])
    score_line(name, y, oof)

# 2B: True chronological split (Train: 2024-25 from 2023-24 -> Test: 2025-26 from 2024-25)
feats_2b = ["lag_a1_rate", "lag_f9_i1_rate", "lag_f9_i2_rate", "lag_f9_i3_rate"]
tr_df = p3[p3["financial_year"] == "2024-2025"].dropna(subset=feats_2b + ["rate_1000"])
te_df = p3[p3["financial_year"] == "2025-2026"].dropna(subset=feats_2b + ["rate_1000"])
print(f"\n=== PART 2B: CHRONOLOGICAL SPLIT (Train 24-25 n={len(tr_df)} -> Test 25-26 n={len(te_df)}) ===")
y_te = te_df["rate_1000"].to_numpy()
score_line("Baseline (prev yr)", y_te, te_df["lag_a1_rate"].to_numpy())
score_line("Baseline (tr mean)", y_te, np.full(len(y_te), tr_df["rate_1000"].mean()))
for name, base in ml_models.items():
    pred = clone(base).fit(tr_df[feats_2b], tr_df["rate_1000"]).predict(te_df[feats_2b])
    score_line(name, y_te, pred)

# =====================================================================
# PART 3: K-MEANS CLUSTERING ON 9-YEAR TRAJECTORIES (144 ACTIVE BLOCKS)
# =====================================================================
piv = p_act.pivot(index="block_id", columns="financial_year", values="rate_1000")
dist_map = p_act.groupby("block_id")["canonical_district"].first()

cl = pd.DataFrame(index=piv.index)
cl["canonical_district"] = cl.index.map(dist_map)
cl["cum_rate_1000"] = piv.sum(axis=1)
cl["recent_rate_1000"] = piv[["2023-2024", "2024-2025", "2025-2026"]].mean(axis=1)
cl["pct_zero_yrs"] = (piv == 0).mean(axis=1)
cl["volatility_cv"] = piv.std(axis=1) / piv.mean(axis=1).replace(0, np.nan)
cl = cl.dropna().copy()

X_cl_raw = pd.DataFrame({
    "log_cum": np.log1p(cl["cum_rate_1000"]),
    "log_recent": np.log1p(cl["recent_rate_1000"]),
    "pct_zero": cl["pct_zero_yrs"],
    "cv": cl["volatility_cv"],
}, index=cl.index)
X_cl = StandardScaler().fit_transform(X_cl_raw)

print(f"\n=== PART 3: K-MEANS CLUSTERING (n={len(cl)} active blocks) ===")
for k in [2, 3, 4, 5]:
    km = KMeans(n_clusters=k, n_init=20, random_state=42).fit(X_cl)
    print(f"  k={k}: silhouette = {silhouette_score(X_cl, km.labels_):.3f}")

km3 = KMeans(n_clusters=3, n_init=20, random_state=42).fit(X_cl)
cl["raw_cluster"] = km3.labels_
order = cl.groupby("raw_cluster")["cum_rate_1000"].mean().sort_values().index.tolist()
label_map = {order[0]: "Low", order[1]: "Moderate", order[2]: "High"}
cl["cluster"] = cl["raw_cluster"].map(label_map)

prof = cl.groupby("cluster")[["cum_rate_1000", "recent_rate_1000", "pct_zero_yrs", "volatility_cv"]].agg(["count", "mean"])
print("\nCluster profiles (k=3):")
print(cl.groupby("cluster").agg(
    blocks=("cum_rate_1000", "count"),
    mean_9yr_rate=("cum_rate_1000", "mean"),
    mean_23_26_rate=("recent_rate_1000", "mean"),
    mean_zero_share=("pct_zero_yrs", "mean"),
    mean_cv=("volatility_cv", "mean"),
).loc[["Low", "Moderate", "High"]].round(2).to_string())

print("\nDistricts with most blocks in 'Low' cluster:")
print(cl[cl["cluster"] == "Low"]["canonical_district"].value_counts().head(10).to_string())

# =====================================================================
# PART 4: EXPORT CLEAN REPORT CSVs
# =====================================================================
cl.drop(columns=["raw_cluster"]).reset_index().to_csv(
    OUT_DIR / "cluster_assignments_active.csv", index=False, encoding="utf-8-sig"
)

# Blackout table with 2023-26 F9 3rd instalment proof
f9_3yr = (
    p9[p9["financial_year"].isin(["2023-2024", "2024-2025", "2025-2026"])]
    .groupby(["block_id", "canonical_district"])["f9_generated_inst3_beneficiaries"]
    .sum().reset_index(name="f9_inst3_ben_2023_26")
)
blk_out = f9_3yr[f9_3yr["block_id"].isin(blackout_blocks)].sort_values("f9_inst3_ben_2023_26", ascending=False)
blk_out.to_csv(OUT_DIR / "blackout_blocks_80.csv", index=False, encoding="utf-8-sig")

# Annual trend (all 233 vs 144 active)
tr_all = p9.groupby("financial_year")["a1_total_completed"].sum().rename("all_233_completed")
tr_act = p_act.groupby("financial_year")["a1_total_completed"].agg(
    active_144_completed="sum", active_mean_rate="mean", active_median="median"
)
pd.concat([tr_all, tr_act], axis=1).round(2).to_csv(
    OUT_DIR / "annual_trend_2017_2026.csv", encoding="utf-8-sig"
)

# District disparity table (active blocks + blackout count)
dist_act = cl.groupby("canonical_district").agg(
    active_blocks=("cum_rate_1000", "count"),
    mean_9yr_rate=("cum_rate_1000", "mean"),
    low_cluster_blocks=("cluster", lambda s: (s == "Low").sum()),
)
dist_blk = blk_out.groupby("canonical_district").size().rename("blackout_blocks")
dist_tbl = dist_act.join(dist_blk, how="outer").fillna({"blackout_blocks": 0}).round(2)
dist_tbl.to_csv(OUT_DIR / "district_disparity_summary.csv", encoding="utf-8-sig")

print(f"\nExported 4 CSVs to: {OUT_DIR}")