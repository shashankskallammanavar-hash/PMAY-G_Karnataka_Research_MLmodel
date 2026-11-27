from pathlib import Path
import re
import pandas as pd

ROOT = Path(__file__).resolve().parent
SHRUG_DIR = ROOT / "SHRUG"

csvs = sorted(SHRUG_DIR.rglob("*.csv"))
print(f"Found {len(csvs)} CSV files under {SHRUG_DIR.name}:")

loc_file = None
for f in csvs:
    cols = pd.read_csv(f, nrows=0).columns.tolist()
    print(f"\n- {f.relative_to(SHRUG_DIR)} ({len(cols)} cols)")
    print(" ", cols)
    low = [c.lower() for c in cols]
    if any("state_name" in c for c in low) and any("subdistrict_name" in c for c in low):
        loc_file = f

if loc_file:
    df = pd.read_csv(loc_file, low_memory=False)
    st_c = next(c for c in df.columns if "state_name" in c.lower())
    di_c = next(c for c in df.columns if "district_name" in c.lower() and "sub" not in c.lower())
    sd_c = next(c for c in df.columns if "subdistrict_name" in c.lower())

    ka = df[df[st_c].astype(str).str.lower().str.contains("karnataka", na=False)]
    ka_sd = ka[[di_c, sd_c]].drop_duplicates()
    print(f"\n=== KARNATAKA IN {loc_file.name} ===")
    print(f"SHRIDs: {len(ka)} | Unique (district, subdistrict): {len(ka_sd)}")

    def norm(s):
        return re.sub(r"[^a-z0-9]", "", str(s).lower())

    shrug_sd_set = set(ka_sd[sd_c].map(norm))

    panel = pd.read_csv(ROOT / "PMAY_clean" / "panel.csv", usecols=["block_id"], low_memory=False)
    blks = panel["block_id"].drop_duplicates().str.split("__", expand=True)
    blks.columns = ["dist", "block"]
    blks["matched"] = blks["block"].map(norm).isin(shrug_sd_set)

    print(f"Direct name match: {int(blks['matched'].sum())} of {len(blks)} PMAY-G blocks")
    unmatched = blks[~blks["matched"]].sort_values(["dist", "block"])
    print(f"\nUnmatched blocks ({len(unmatched)}) — spelling variants or post-2011 taluks:")
    print((unmatched["dist"] + "__" + unmatched["block"]).tolist())