from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parent
CLEAN = ROOT / "PMAY_clean"
OUT_DIR = CLEAN / "report_outputs"
CHART_DIR = OUT_DIR / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.size": 10,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "axes.grid": True,
    "grid.alpha": 0.25,
    "grid.linestyle": "--",
})

trend = pd.read_csv(OUT_DIR / "annual_trend_2017_2026.csv")
cl = pd.read_csv(OUT_DIR / "cluster_assignments_active.csv")
f10 = pd.read_csv(CLEAN / "F10_district_year.csv", low_memory=False, encoding="utf-8-sig")

# =====================================================================
# FIG 5: Caste Targeting Shift (Panel A) & Lag-Adjusted Progression (Panel B)
# =====================================================================
YEARS = ["2023-2024", "2024-2025", "2025-2026"]
GROUPS = ["sc", "st", "minority", "others"]
LABELS = {"sc": "SC", "st": "ST", "minority": "Minority", "others": "Others"}
COLORS = {"sc": "#1d3557", "st": "#2a9d8f", "minority": "#f4a261", "others": "#c0c7ce"}

f = f10[f10["financial_year"].isin(YEARS)].copy()
for inst in [1, 2, 3]:
    for g in GROUPS + ["total"]:
        f[f"f10_inst{inst}_{g}"] = pd.to_numeric(f[f"f10_inst{inst}_{g}"], errors="coerce")

# Panel A data: 1st-instalment shares by year
i1_yr = f.groupby("financial_year")[[f"f10_inst1_{g}" for g in GROUPS + ["total"]]].sum()
i1_pct = i1_yr[[f"f10_inst1_{g}" for g in GROUPS]].div(i1_yr["f10_inst1_total"], axis=0) * 100
yr_lbls = ["2023–24", "2024–25", "2025–26"]

# Panel B data: lag-adjusted progression (2024-26 inst2/inst3 vs 2023-25 inst1)
early = f[f["financial_year"].isin(["2023-2024", "2024-2025"])]
late = f[f["financial_year"].isin(["2024-2025", "2025-2026"])]
prog_i2 = [100 * late[f"f10_inst2_{g}"].sum() / early[f"f10_inst1_{g}"].sum() for g in GROUPS]
prog_i3 = [100 * late[f"f10_inst3_{g}"].sum() / early[f"f10_inst1_{g}"].sum() for g in GROUPS]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.9), gridspec_kw={"width_ratios": [1.05, 1.15]})

# --- Panel A: Stacked bar ---
bottom = np.zeros(len(YEARS))
x_a = np.arange(len(YEARS))
for g in GROUPS:
    vals = i1_pct[f"f10_inst1_{g}"].to_numpy()
    bars = ax1.bar(x_a, vals, bottom=bottom, width=0.55, color=COLORS[g], label=LABELS[g])
    for xi, v, b in zip(x_a, vals, bottom):
        if v >= 6.5:
            txt_col = "white" if g in ("sc", "st") else "#222222"
            ax1.text(xi, b + v / 2, f"{v:.1f}%", ha="center", va="center",
                     fontsize=8.5, fontweight="bold", color=txt_col)
    bottom += vals

for xi, tot in zip(x_a, i1_yr["f10_inst1_total"].to_numpy()):
    ax1.text(xi, 102.5, f"n = {int(tot):,}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")

ax1.axhline(60, color="#d62828", ls="--", lw=1.3, alpha=0.85, label="60% SC+ST norm")
ax1.set_xticks(x_a)
ax1.set_xticklabels(yr_lbls)
ax1.set_ylim(0, 113)
ax1.set_ylabel("Share of 1st-Instalment Beneficiaries (%)")
ax1.set_title("A. 1st-Instalment Caste Composition (F10, 31 Districts)", fontweight="bold", fontsize=10, pad=10)
ax1.legend(frameon=False, ncol=3, loc="upper center", bbox_to_anchor=(0.5, -0.10))

# --- Panel B: Grouped bar (lag-adjusted progression) ---
x_b = np.arange(len(GROUPS))
w = 0.35
b2 = ax2.bar(x_b - w / 2, prog_i2, width=w, color="#457b9d", label="2nd / 1st Inst. (2024–26 ÷ 2023–25)")
b3 = ax2.bar(x_b + w / 2, prog_i3, width=w, color="#1d3557", label="3rd / 1st Inst. (2024–26 ÷ 2023–25)")

for bar in b2:
    h = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width() / 2, h + 0.8, f"{h:.1f}%", ha="center", va="bottom", fontsize=8.5)
for bar in b3:
    h = bar.get_height()
    ax2.text(bar.get_x() + bar.get_width() / 2, h + 0.8, f"{h:.1f}%", ha="center", va="bottom",
             fontsize=8.5, fontweight="bold", color="#1d3557")

ax2.set_xticks(x_b)
ax2.set_xticklabels([LABELS[g] for g in GROUPS])
ax2.set_ylim(0, 45)
ax2.set_ylabel("Lag-Adjusted Progression Ratio (%)")
ax2.set_title("B. Lag-Adjusted Progression (Excludes 2025–26 Entrants)", fontweight="bold", fontsize=10, pad=10)
ax2.legend(frameon=False, ncol=1, loc="upper center", bbox_to_anchor=(0.5, -0.10))

fig.suptitle("Caste Equity in Karnataka PMAY-G: Targeting Shift vs. Stage Progression", fontweight="bold", y=1.02)
fig.tight_layout()
fig.savefig(CHART_DIR / "fig5_caste_targeting_and_progression.png", dpi=300, bbox_inches="tight")
plt.close(fig)

# =====================================================================
# POLISH FIG 1: Clean non-overlapping label offsets
# =====================================================================
fig, ax = plt.subplots(figsize=(9, 4.8))
yrs = trend["financial_year"].str.replace("20", "", n=1).str.replace("-20", "-")
all_k = trend["all_233_completed"] / 1000.0
act_k = trend["active_144_completed"] / 1000.0

ax.plot(yrs, all_k, marker="o", lw=2.3, color="#1f4e79", label="All 233 blocks (A1 reported)")
ax.plot(yrs, act_k, marker="s", lw=1.8, ls="--", color="#e07a5f", label="144 active non-flagged blocks")
ax.fill_between(yrs, act_k, alpha=0.08, color="#e07a5f")

offsets = {
    "17-18": (0, 9), "18-19": (0, 9), "19-20": (12, 9), "20-21": (0, 14),
    "21-22": (0, 9), "22-23": (0, 14), "23-24": (0, 9), "24-25": (0, 9), "25-26": (0, 9),
}
for x, y in zip(yrs, all_k):
    dx, dy = offsets.get(x, (0, 9))
    ax.annotate(f"{y:.1f}k", (x, y), textcoords="offset points", xytext=(dx, dy),
                ha="center", fontsize=8.5, color="#1f4e79", fontweight="bold")

ax.set_title("Karnataka PMAY-G Annual Houses Completed (FY 2017–18 to 2025–26)", fontweight="bold", pad=12)
ax.set_ylabel("Houses Completed (Thousands)")
ax.set_xlabel("Financial Year")
ax.set_ylim(0, max(all_k) * 1.18)
ax.legend(frameon=False, loc="upper right")
fig.tight_layout()
fig.savefig(CHART_DIR / "fig1_annual_trend.png", dpi=300)
plt.close(fig)

# =====================================================================
# POLISH FIG 4: Clean non-overlapping cluster annotations
# =====================================================================
fig, ax = plt.subplots(figsize=(9.2, 5.5))
palette = {"Low": "#d62828", "Moderate": "#f4a261", "High": "#2a9d8f"}
markers = {"Low": "o", "Moderate": "^", "High": "s"}

for grp in ["Low", "Moderate", "High"]:
    sub = cl[cl["cluster"] == grp]
    ax.scatter(
        sub["cum_rate_1000"], sub["recent_rate_1000"],
        c=palette[grp], marker=markers[grp], s=52, alpha=0.82, edgecolors="white", lw=0.5,
        label=f"{grp} (n={len(sub)}, 9-yr mean={sub['cum_rate_1000'].mean():.1f})"
    )

ann_cfg = {
    "DAKSHINA KANNADA__PUTTUR": ("Puttur", (7, 5), "left"),
    "DAKSHINA KANNADA__MUDUBIDARE": ("Mudubidare", (-8, -13), "right"),
    "UDUPI__KAPU": ("Kapu", (8, -3), "left"),
    "MANDYA__MANDYA": ("Mandya", (-8, -11), "right"),
    "BENGALURU__YELAHANKA": ("Yelahanka", (9, -8), "left"),
    "MYSURU__MYSURU": ("Mysuru", (8, 5), "left"),
}
for bid, (txt, offset, align) in ann_cfg.items():
    row = cl[cl["block_id"] == bid]
    if not row.empty:
        x0, y0 = row["cum_rate_1000"].values[0], row["recent_rate_1000"].values[0]
        ax.annotate(txt, (x0, y0), textcoords="offset points", xytext=offset, ha=align,
                    fontsize=8.2, color="#222222",
                    arrowprops=dict(arrowstyle="-", color="#777777", lw=0.6, shrinkA=0, shrinkB=3))

ax.set_xscale("symlog", linthresh=10)
ax.set_yscale("symlog", linthresh=5)
ax.set_xlim(left=0.8, right=1150)
ax.set_ylim(bottom=-0.3)
ax.set_xlabel("9-Year Cumulative Completions per 1,000 HH (2017–2026, log scale)")
ax.set_ylabel("Recent 3-Year Mean Completions per 1,000 HH (2023–2026, log scale)")
ax.set_title("K-Means Implementation Clusters Across Active Karnataka Taluks (k=3, n=144)", fontweight="bold", pad=10)
ax.legend(frameon=True, facecolor="white", loc="upper left")
fig.tight_layout()
fig.savefig(CHART_DIR / "fig4_kmeans_clusters.png", dpi=300)
plt.close(fig)

print(f"Saved fig5 + polished fig1 & fig4 to: {CHART_DIR}")