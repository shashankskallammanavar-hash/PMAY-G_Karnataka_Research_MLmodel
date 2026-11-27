from difflib import get_close_matches
from pathlib import Path
import re
import numpy as np
import pandas as pd
from scipy import stats
from sklearn.base import clone
from sklearn.dummy import DummyRegressor
from sklearn.ensemble import RandomForestRegressor
from sklearn.linear_model import RidgeCV
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
from sklearn.model_selection import GroupKFold
from sklearn.pipeline import make_pipeline
from sklearn.preprocessing import StandardScaler
from xgboost import XGBRegressor

ROOT = Path(__file__).resolve().parent
CLEAN = ROOT / "PMAY_clean"
SHRUG = ROOT / "SHRUG"

def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())

# =====================================================================
# 1. BUILD RURAL-ONLY KARNATAKA SUBDISTRICT TABLE FROM SHRUG v2.2
# =====================================================================
loc = pd.read_csv(SHRUG / "shrug-shrid-keys-csv" / "shrid_loc_names.csv", low_memory=False)
ka_loc = loc[loc["state_name"].astype(str).str.lower().str.contains("karnataka", na=False)].copy()
ka_loc["is_urban"] = ka_loc["town_name"].notna() & (ka_loc["town_name"].astype(str).str.strip() != "")

# Deduplicate to 1 row per shrid2 so merges never double-count
shrid_ka = (
    ka_loc.groupby("shrid2", as_index=False)
    .agg(
        shrug_dist=("district_name", "first"),
        shrug_subdist=("subdistrict_name", "first"),
        is_urban=("is_urban", "max"),
    )
)
shrid_ka["sd_norm"] = shrid_ka["shrug_subdist"].map(norm)

# --- Census 2011 Rural PCA (exclude urban SHRIDs) ---
pca_cols = [
    "shrid2", "pc11_pca_tot_p", "pc11_pca_no_hh", "pc11_pca_p_06",
    "pc11_pca_p_sc", "pc11_pca_p_st", "pc11_pca_p_lit", "pc11_pca_tot_work_p",
    "pc11_pca_main_cl_p", "pc11_pca_main_al_p", "pc11_pca_marg_cl_p", "pc11_pca_marg_al_p",
]
pca = pd.read_csv(SHRUG / "shrug-pca11-csv" / "pc11_pca_clean_shrid.csv", usecols=pca_cols, low_memory=False)
pca_r = shrid_ka[~shrid_ka["is_urban"]].merge(pca, on="shrid2", how="inner")

pca_sd = pca_r.groupby("sd_norm", as_index=False).agg(
    shrug_dist=("shrug_dist", "first"),
    shrug_subdist=("shrug_subdist", "first"),
    pc11_rural_hh=("pc11_pca_no_hh", "sum"),
    tot_p=("pc11_pca_tot_p", "sum"),
    p_06=("pc11_pca_p_06", "sum"),
    p_sc=("pc11_pca_p_sc", "sum"),
    p_st=("pc11_pca_p_st", "sum"),
    p_lit=("pc11_pca_p_lit", "sum"),
    tot_work=("pc11_pca_tot_work_p", "sum"),
    ag_work=("pc11_pca_main_cl_p", "sum"),
)
# Add remaining ag-worker components (main AL + marginal CL + marginal AL)
ag_extra = pca_r.groupby("sd_norm")[["pc11_pca_main_al_p", "pc11_pca_marg_cl_p", "pc11_pca_marg_al_p"]].sum().sum(axis=1)
pca_sd["ag_work"] = pca_sd["ag_work"] + pca_sd["sd_norm"].map(ag_extra)

pca_sd["pc11_sc_share"] = pca_sd["p_sc"] / pca_sd["tot_p"].replace(0, np.nan)
pca_sd["pc11_st_share"] = pca_sd["p_st"] / pca_sd["tot_p"].replace(0, np.nan)
pca_sd["pc11_lit_rate"] = pca_sd["p_lit"] / (pca_sd["tot_p"] - pca_sd["p_06"]).replace(0, np.nan)
pca_sd["pc11_ag_work_share"] = pca_sd["ag_work"] / pca_sd["tot_work"].replace(0, np.nan)
pca_sd = pca_sd[["sd_norm", "shrug_dist", "shrug_subdist", "pc11_rural_hh",
                 "pc11_sc_share", "pc11_st_share", "pc11_lit_rate", "pc11_ag_work_share"]]

# --- SECC Rural (weighted by secc_hh to subdistrict) ---
secc_cols = [
    "shrid2", "secc_hh", "wall_mat_solid_share", "roof_mat_solid_share",
    "inc_source_manlab_share", "land_own_share", "inc_5k_plus_share", "ed_sec_share",
]
secc = pd.read_csv(SHRUG / "shrug-secc-mord-rural-csv" / "secc_rural_shrid.csv", usecols=secc_cols, low_memory=False)
secc_r = shrid_ka[["shrid2", "sd_norm"]].merge(secc, on="shrid2", how="inner")

def wmean(df, col, w="secc_hh"):
    m = df[col].notna() & df[w].notna() & (df[w] > 0)
    return np.average(df.loc[m, col], weights=df.loc[m, w]) if m.any() else np.nan

secc_rows = []
for sd, grp in secc_r.groupby("sd_norm"):
    w_solid = wmean(grp, "wall_mat_solid_share")
    r_solid = wmean(grp, "roof_mat_solid_share")
    secc_rows.append({
        "sd_norm": sd,
        "secc_kutcha_wall_share": 1.0 - w_solid if pd.notna(w_solid) else np.nan,
        "secc_kutcha_roof_share": 1.0 - r_solid if pd.notna(r_solid) else np.nan,
        "secc_manlab_share": wmean(grp, "inc_source_manlab_share"),
        "secc_land_own_share": wmean(grp, "land_own_share"),
        "secc_inc_5k_share": wmean(grp, "inc_5k_plus_share"),
        "secc_ed_sec_share": wmean(grp, "ed_sec_share"),
    })
secc_sd = pd.DataFrame(secc_rows)
shrug_sd = pca_sd.merge(secc_sd, on="sd_norm", how="left")
shrug_keys = set(shrug_sd["sd_norm"])

# =====================================================================
# 2. CROSSWALK ALL 89 UNMATCHED BLOCKS (SPELLING VARIANTS + POST-2011 PARENTS)
#    Tuple: (2011_parent_or_variant_name, is_post2011_split)
# =====================================================================
CROSSWALK = {
    # Spelling / rename variants (not split)
    "BAGALKOTE__BILAGI": ("bilgi", False),
    "BAGALKOTE__MUDHOLL": ("mudhol", False),
    "BALLARI__BALLARI": ("bellary", False),
    "BELAGAVI__BELAGAVI": ("belgaum", False),
    "BELAGAVI__BILAHONGAL": ("sampgaon", False),
    "BELAGAVI__SAVADATHI": ("parasgad", False),
    "BENGALURU__BENGALURU EAST": ("bangalore east", False),
    "BENGALURU__BENGALURU NORTH": ("bangalore north", False),
    "BENGALURU__BENGALURU SOUTH": ("bangalore south", False),
    "BENGALURU RURAL__DEVANHALLI": ("devanahalli", False),
    "BENGALURU RURAL__HOSKOTE": ("hosakote", False),
    "BIDAR__HUMNABAD": ("homnabad", False),
    "CHAMARAJA NAGARA__KOLLEGALA": ("kollegal", False),
    "CHIKKABALLAPURA__CHIKBALLAPUR": ("chikballapur", False),
    "CHIKKAMAGALURU__CHIKKAMAGALURU": ("chikmagalur", False),
    "DAVANAGERE__HARIHARA": ("harihar", False),
    "GADAG__MUNDARAGI": ("mundargi", False),
    "GADAG__NARAGUND": ("nargund", False),
    "GADAG__SHIRAHATT": ("shirhatti", False),
    "HASSAN__SAKALESHPUR": ("sakleshpur", False),
    "HAVERI__HANAGAL": ("hangal", False),
    "HAVERI__RANEBENNUR": ("ranibennur", False),
    "KALABURAGI__KALABURAGI": ("gulbarga", False),
    "KOPPAL__GANGAVATHI": ("gangawati", False),
    "KOPPAL__YELBURGA": ("yelbarga", False),
    "MANDYA__MALVALLI": ("malavalli", False),
    "MYSURU__MYSURU": ("mysore", False),
    "RAMANAGARA__RAMANAGARAM": ("ramanagara", False),
    "SHIVAMOGGA__SHIVAMOGGA": ("shimoga", False),
    "TUMAKURU__TUMAKURU": ("tumkur", False),
    "VIJAYANAGARA__HARAPPANAHALLI": ("harapanahalli", False),
    "VIJAYPURA__VIJAYPURA": ("bijapur", False),
    # Post-2011 newly carved taluks -> mapped to 2011 parent taluk
    "BAGALKOTE__GULEDAGUDDA": ("badami", True),
    "BAGALKOTE__ILKAL": ("hungund", True),
    "BAGALKOTE__RABAKAVI BANAHATTI": ("jamkhandi", True),
    "BALLARI__KAMPLI": ("hospet", True),
    "BALLARI__KURUGODU": ("bellary", True),
    "BELAGAVI__KAGAWAD": ("athni", True),
    "BELAGAVI__KITTUR": ("sampgaon", True),
    "BELAGAVI__MUDALAGI": ("gokak", True),
    "BELAGAVI__NIPPANI": ("chikodi", True),
    "BENGALURU__YELAHANKA": ("bangalore north", True),
    "BIDAR__CHITTAGUPPA": ("homnabad", True),
    "BIDAR__HULASURU": ("basavakalyan", True),
    "BIDAR__KAMALANAGARA": ("aurad", True),
    "CHAMARAJA NAGARA__HANURU": ("kollegal", True),
    "CHIKKABALLAPURA__CHELUR": ("bagepalli", True),
    "CHIKKABALLAPURA__MANCHENAHALLI": ("gauribidanur", True),
    "CHIKKAMAGALURU__AJJAMPURA": ("tarikere", True),
    "DAKSHINA KANNADA__KADABA": ("puttur", True),
    "DAKSHINA KANNADA__MUDUBIDARE": ("mangalore", True),
    "DAKSHINA KANNADA__MULKI": ("mangalore", True),
    "DAKSHINA KANNADA__ULLALA": ("mangalore", True),
    "DAVANAGERE__NYAMATHI": ("honnali", True),
    "DHARWAR__ALNAVAR": ("dharwad", True),
    "DHARWAR__ANNIGERI": ("navalgund", True),
    "DHARWAR__HUBBALINAGARA": ("hubli", True),
    "GADAG__GAJENDRAGADA": ("ron", True),
    "GADAG__LAKSHMESHWARA": ("shirhatti", True),
    "HAVERI__RATTIHALLI": ("hirekerur", True),
    "KALABURAGI__KALAGI": ("chittapur", True),
    "KALABURAGI__KAMALAPUR": ("gulbarga", True),
    "KALABURAGI__SHABAD": ("chittapur", True),
    "KALABURAGI__YADRAMI": ("jevargi", True),
    "KOLAR__K G F": ("bangarapet", True),
    "KOPPAL__KANAKAGIRI": ("gangawati", True),
    "KOPPAL__KARATAGI": ("gangawati", True),
    "KOPPAL__KUKNOOR": ("yelbarga", True),
    "MYSURU__SALIGRAMA": ("krishnarajanagara", True),
    "MYSURU__SARAGURU": ("heggadadevankote", True),
    "RAICHUR__MASKI": ("lingsugur", True),
    "RAICHUR__SIRAWARA": ("manvi", True),
    "UDUPI__BRAHMAVARA": ("udupi", True),
    "UDUPI__BYNDOOR": ("kundapura", True),
    "UDUPI__HEBRI": ("karkal", True),
    "UDUPI__KAPU": ("udupi", True),
    "UTTARA KANNADA__DANDELI": ("haliyal", True),
    "VIJAYANAGARA__KOTTUR": ("kudligi", True),
    "VIJAYPURA__ALMEL": ("sindgi", True),
    "VIJAYPURA__BABALESHWAR": ("bijapur", True),
    "VIJAYPURA__CHADACHANA": ("indi", True),
    "VIJAYPURA__DEVARA HIPPARAGI": ("sindgi", True),
    "VIJAYPURA__KOLHAR": ("basavana bagevadi", True),
    "VIJAYPURA__NIDAGUNDI": ("basavana bagevadi", True),
    "VIJAYPURA__THALIKOTI": ("muddebihal", True),
    "VIJAYPURA__THIKOTA": ("bijapur", True),
    "YADGIR__GURUMITKAL": ("yadgir", True),
    "YADGIR__HUNASAGI": ("shorapur", True),
    "YADGIR__WADEGERA": ("shahpur", True),
}

panel = pd.read_csv(CLEAN / "panel.csv", low_memory=False, encoding="utf-8-sig")
blocks = panel[["block_id", "canonical_district"]].drop_duplicates().copy()

resolved, fuzzy_log, missing = [], [], []
for _, row in blocks.iterrows():
    bid = row["block_id"]
    bname = bid.split("__")[1]
    if bid in CROSSWALK:
        target, is_split = CROSSWALK[bid]
        key = norm(target)
    else:
        key, is_split = norm(bname), False

    if key not in shrug_keys:
        cand = get_close_matches(key, list(shrug_keys), n=1, cutoff=0.72)
        if cand:
            fuzzy_log.append((bid, key, cand[0]))
            key = cand[0]
        else:
            missing.append((bid, key))
            key = np.nan
    resolved.append({"block_id": bid, "sd_norm": key, "is_post2011_split": is_split})

blk_map = pd.DataFrame(resolved).merge(shrug_sd, on="sd_norm", how="left")
blk_map.to_csv(CLEAN / "shrug_karnataka_blocks.csv", index=False, encoding="utf-8-sig")

print(f"=== 1. SHRUG MERGE AUDIT ===")
print(f"Matched blocks: {blk_map['pc11_lit_rate'].notna().sum()} / {len(blk_map)} "
      f"(post-2011 parent-mapped: {int(blk_map['is_post2011_split'].sum())})")
if fuzzy_log:
    print("Fuzzy-resolved spellings (verify):")
    for b, k1, k2 in fuzzy_log:
        print(f"  {b}: '{k1}' -> '{k2}'")
if missing:
    print("STILL UNMATCHED:", missing)

# =====================================================================
# 2. PREPARE 144 ACTIVE NON-FLAGGED BLOCKS + SHRUG FEATURES
# =====================================================================
YEARS = [
    "2017-2018", "2018-2019", "2019-2020", "2020-2021", "2021-2022",
    "2022-2023", "2023-2024", "2024-2025", "2025-2026",
]
p9 = panel[panel["financial_year"].isin(YEARS)].copy()
num_cols = [
    "a1_total_completed", "i1_awaasplus_total_households", "a2_sanctions_geotagged",
    "b1_district_allocation", "i2_gp_total", "i2_gp_priority_done_st", "i2_gp_awaasplus_sc",
    "f9_generated_inst1_beneficiaries", "f9_generated_inst2_beneficiaries", "f9_generated_inst3_beneficiaries",
]
for c in num_cols:
    p9[c] = pd.to_numeric(p9[c], errors="coerce")

hh_map = p9.groupby("block_id")["i1_awaasplus_total_households"].first().replace(0, np.nan)
p9["hh"] = p9["block_id"].map(hh_map)
p9["rate_1000"] = 1000 * p9["a1_total_completed"] / p9["hh"]

a1_9yr = p9.groupby("block_id")["a1_total_completed"].sum()
p25_chk = p9[p9["financial_year"] == "2025-2026"].set_index("block_id")
flagged = set(p25_chk.index[(p25_chk["a2_sanctions_geotagged"] / p25_chk["hh"]) > 1])
active_ids = set(a1_9yr[a1_9yr > 0].index) - flagged
p_act = p9[p9["block_id"].isin(active_ids)].dropna(subset=["hh"]).copy()

p3 = p_act[p_act["financial_year"].isin(["2023-2024", "2024-2025", "2025-2026"])].sort_values(["block_id", "financial_year"]).copy()
for k in [1, 2, 3]:
    p3[f"f9_i{k}_rate"] = 1000 * p3[f"f9_generated_inst{k}_beneficiaries"] / p3["hh"]
    p3[f"lag_f9_i{k}_rate"] = p3.groupby("block_id")[f"f9_i{k}_rate"].shift(1)
p3["lag_a1_rate"] = p3.groupby("block_id")["rate_1000"].shift(1)

b1_24 = p_act[p_act["financial_year"] == "2024-2025"][["block_id", "b1_district_allocation"]]
m25 = p3[p3["financial_year"] == "2025-2026"].merge(b1_24, on="block_id", how="left", suffixes=("", "_24"))
m25["b1_alloc_log"] = np.log1p(m25["b1_district_allocation_24"] / m25["hh"])
gp = m25["i2_gp_total"].replace(0, np.nan)
m25["i2_sc_share"] = m25["i2_gp_awaasplus_sc"] / gp
m25["i2_st_share"] = m25["i2_gp_priority_done_st"] / gp
m25 = m25.merge(blk_map, on="block_id", how="left")

# =====================================================================
# 3. SPEARMAN CORRELATIONS & CLUSTER PROFILES WITH SHRUG
# =====================================================================
cl = pd.read_csv(CLEAN / "report_outputs" / "cluster_assignments_active.csv").merge(blk_map, on="block_id", how="left")
shrug_feats = [
    "pc11_lit_rate", "pc11_ag_work_share", "pc11_sc_share", "pc11_st_share",
    "secc_kutcha_wall_share", "secc_kutcha_roof_share", "secc_manlab_share",
    "secc_land_own_share", "secc_inc_5k_share", "secc_ed_sec_share",
]
print("\n=== 2. SPEARMAN vs. 9-YEAR CUMULATIVE RATE (144 ACTIVE BLOCKS) ===")
for c in shrug_feats:
    sub = cl.dropna(subset=[c, "cum_rate_1000"])
    r, p = stats.spearmanr(sub[c], sub["cum_rate_1000"])
    print(f"  {c:<25}: rho = {r:+.3f} (p = {p:.4f})  | mean Low={sub.loc[sub['cluster']=='Low', c].mean():.3f}, High={sub.loc[sub['cluster']=='High', c].mean():.3f}")

# =====================================================================
# 4. ML BENCHMARK: DOES SHRUG BOOST CROSS-SECTIONAL & LAGGED PREDICTION?
# =====================================================================
def eval_cv(df, feats, label, perm=False):
    sub = df.dropna(subset=feats + ["rate_1000"]).reset_index(drop=True)
    X, y, g = sub[feats], sub["rate_1000"].to_numpy(), sub["canonical_district"]
    gkf = GroupKFold(n_splits=5)

    models = {
        "Ridge": make_pipeline(StandardScaler(), RidgeCV(alphas=np.logspace(-2, 3, 25))),
        "RF (shallow)": RandomForestRegressor(n_estimators=300, max_depth=3, min_samples_leaf=10, random_state=42),
        "XGB (shallow)": XGBRegressor(
            n_estimators=100, max_depth=2, learning_rate=0.05,
            min_child_weight=10, subsample=0.8, reg_lambda=10.0, random_state=42
        ),
    }
    print(f"\n--- {label} (n={len(sub)}, features={len(feats)}) ---")
    oof_m = np.zeros(len(y))
    for tr, te in gkf.split(X, y, g):
        oof_m[te] = DummyRegressor(strategy="mean").fit(X.iloc[tr], y[tr]).predict(X.iloc[te])
    print(f"  {'Baseline (mean)':<18} MAE={mean_absolute_error(y, oof_m):5.2f}  RMSE={np.sqrt(mean_squared_error(y, oof_m)):5.2f}  R2={r2_score(y, oof_m):6.3f}")
    if "lag_a1_rate" in sub.columns and "lag_a1_rate" in feats:
        py = sub["lag_a1_rate"].to_numpy()
        print(f"  {'Baseline (prev)':<18} MAE={mean_absolute_error(y, py):5.2f}  RMSE={np.sqrt(mean_squared_error(y, py)):5.2f}  R2={r2_score(y, py):6.3f}")

    for name, mod in models.items():
        oof = np.zeros(len(y))
        for tr, te in gkf.split(X, y, g):
            oof[te] = clone(mod).fit(X.iloc[tr], y[tr]).predict(X.iloc[te])
        r2 = r2_score(y, oof)
        extra = ""
        if perm and name == "Ridge":
            rng = np.random.default_rng(42)
            cnt = 0
            for _ in range(300):
                yp = rng.permutation(y)
                poof = np.zeros(len(y))
                for tr, te in gkf.split(X, yp, g):
                    poof[te] = clone(mod).fit(X.iloc[tr], yp[tr]).predict(X.iloc[te])
                if r2_score(yp, poof) >= r2:
                    cnt += 1
            extra = f"  (perm p={(cnt + 1) / 301:.4f})"
        print(f"  {name:<18} MAE={mean_absolute_error(y, oof):5.2f}  RMSE={np.sqrt(mean_squared_error(y, oof)):5.2f}  R2={r2:6.3f}{extra}")

    # Print standardized Ridge coefs on full sample
    pipe = make_pipeline(StandardScaler(), RidgeCV(alphas=np.logspace(-2, 3, 25))).fit(X, y)
    coefs = pd.Series(pipe.named_steps["ridgecv"].coef_, index=feats).sort_values(key=abs, ascending=False)
    print("  Top Ridge std coefs:", coefs.head(6).round(3).to_dict())

core_mis = ["b1_alloc_log", "i2_sc_share", "i2_st_share"]
lag_mis = ["lag_a1_rate", "lag_f9_i1_rate", "lag_f9_i2_rate", "lag_f9_i3_rate"] + core_mis
shrug_core = ["pc11_lit_rate", "pc11_ag_work_share", "pc11_sc_share", "pc11_st_share",
              "secc_kutcha_wall_share", "secc_kutcha_roof_share", "secc_manlab_share"]

print("\n=== 3. CROSS-SECTIONAL & LAGGED ML BENCHMARK WITH SHRUG ===")
eval_cv(m25, shrug_core, "A1. SHRUG Socioeconomic ONLY (zero MIS inputs)", perm=True)
eval_cv(m25, core_mis, "A2. MIS Core ONLY (B1 + I2, no lags)", perm=True)
eval_cv(m25, core_mis + shrug_core, "A3. MIS Core + SHRUG (no lags)", perm=True)
eval_cv(m25, lag_mis, "B1. Lagged Pipeline ONLY (prev benchmark)")
eval_cv(m25, lag_mis + shrug_core, "B2. Lagged Pipeline + SHRUG (all active)")
eval_cv(m25[~m25["is_post2011_split"]], lag_mis + shrug_core, "B3. SENSITIVITY: Lagged + SHRUG (pre-2011 unsplit taluks only)")

# Chronological split check with SHRUG
tr_c = p3[p3["financial_year"] == "2024-2025"].merge(blk_map, on="block_id", how="left")
te_c = p3[p3["financial_year"] == "2025-2026"].merge(blk_map, on="block_id", how="left")
c_feats = ["lag_a1_rate", "lag_f9_i1_rate", "lag_f9_i2_rate", "lag_f9_i3_rate"] + shrug_core
tr_c = tr_c.dropna(subset=c_feats + ["rate_1000"])
te_c = te_c.dropna(subset=c_feats + ["rate_1000"])
y_te = te_c["rate_1000"].to_numpy()
print(f"\n=== 4. CHRONOLOGICAL SPLIT WITH SHRUG (Train 24-25 n={len(tr_c)} -> Test 25-26 n={len(te_c)}) ===")
print(f"  {'Baseline (prev)':<18} MAE={mean_absolute_error(y_te, te_c['lag_a1_rate']):5.2f}  R2={r2_score(y_te, te_c['lag_a1_rate']):6.3f}")
for name, mod in [
    ("Ridge (+SHRUG)", make_pipeline(StandardScaler(), RidgeCV(alphas=np.logspace(-2, 3, 25)))),
    ("RF (+SHRUG)", RandomForestRegressor(n_estimators=300, max_depth=3, min_samples_leaf=10, random_state=42)),
    ("XGB (+SHRUG)", XGBRegressor(n_estimators=100, max_depth=2, learning_rate=0.05, min_child_weight=10, subsample=0.8, reg_lambda=10.0, random_state=42)),
]:
    pred = mod.fit(tr_c[c_feats], tr_c["rate_1000"]).predict(te_c[c_feats])
    print(f"  {name:<18} MAE={mean_absolute_error(y_te, pred):5.2f}  R2={r2_score(y_te, pred):6.3f}")