from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parent
f10 = pd.read_csv(ROOT / "PMAY_clean" / "F10_district_year.csv", low_memory=False, encoding="utf-8-sig")

YEARS = ["2023-2024", "2024-2025", "2025-2026"]
GROUPS = ["sc", "st", "minority", "others", "total"]
f = f10[f10["financial_year"].isin(YEARS)].copy()

for inst in [1, 2, 3]:
    for g in GROUPS:
        f[f"f10_inst{inst}_{g}"] = pd.to_numeric(f[f"f10_inst{inst}_{g}"], errors="coerce")

# 1. Year-by-year counts & share of inst1 / inst3
for inst in [1, 2, 3]:
    cols = [f"f10_inst{inst}_{g}" for g in GROUPS]
    tbl = f.groupby("financial_year")[cols].sum()
    tbl.columns = [g.upper() for g in GROUPS]
    pct = tbl.div(tbl["TOTAL"], axis=0).mul(100).round(1)
    print(f"\n=== INSTALMENT {inst} COUNTS BY YEAR ===")
    print(tbl.astype(int).to_string())
    print(f"\n=== INSTALMENT {inst} CASTE SHARES (%) BY YEAR ===")
    print(pct.drop(columns=["TOTAL"]).to_string())

# 2. Lag-adjusted progression: (2024-25 + 2025-26 inst3) / (2023-24 + 2024-25 inst1)
i1_early = f[f["financial_year"].isin(["2023-2024", "2024-2025"])]
i2_late = f[f["financial_year"].isin(["2024-2025", "2025-2026"])]
i3_late = f[f["financial_year"].isin(["2024-2025", "2025-2026"])]

rows = []
for g in GROUPS:
    s1 = i1_early[f"f10_inst1_{g}"].sum()
    s2 = i2_late[f"f10_inst2_{g}"].sum()
    s3 = i3_late[f"f10_inst3_{g}"].sum()
    rows.append({
        "group": g.upper(),
        "inst1_23_25": int(s1),
        "inst2_24_26": int(s2),
        "inst3_24_26": int(s3),
        "lagged_i2_to_i1_pct": round(100 * s2 / s1, 2) if s1 else None,
        "lagged_i3_to_i1_pct": round(100 * s3 / s1, 2) if s1 else None,
    })

print("\n=== LAG-ADJUSTED PROGRESSION (EXCLUDES 2025-26 NEW INST1 COHORT) ===")
print(pd.DataFrame(rows).to_string(index=False))