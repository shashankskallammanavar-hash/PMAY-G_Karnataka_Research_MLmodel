from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parent
OUT_DIR = ROOT / "PMAY_clean" / "report_outputs"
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

# Load exported tables
trend = pd.read_csv(OUT_DIR / "annual_trend_2017_2026.csv")
dist = pd.read_csv(OUT_DIR / "district_disparity_summary.csv")
cl = pd.read_csv(OUT_DIR / "cluster_assignments_active.csv")
blk = pd.read_csv(OUT_DIR / "blackout_blocks_80.csv")

# =====================================================================
# FIG 1: 9-Year Annual Completions Trend (2017-18 to 2025-26)
# =====================================================================
fig, ax = plt.subplots(figsize=(9, 4.8))
yrs = trend["financial_year"].str.replace("20", "", n=1).str.replace("-20", "-")
all_k = trend["all_233_completed"] / 1000.0
act_k = trend["active_144_completed"] / 1000.0

ax.plot(yrs, all_k, marker="o", lw=2.3, color="#1f4e79", label="All 233 blocks (A1 reported)")
ax.plot(yrs, act_k, marker="s", lw=1.8, ls="--", color="#e07a5f", label="144 active non-flagged blocks")
ax.fill_between(yrs, act_k, alpha=0.08, color="#e07a5f")

for x, y in zip(yrs, all_k):
    ax.annotate(f"{y:.1f}k", (x, y), textcoords="offset points", xytext=(0, 8),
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
# FIG 2: District-wise Active vs. MIS Blackout Blocks (All 31 Districts)
# =====================================================================
d2 = dist.copy()
d2["active_blocks"] = d2["active_blocks"].fillna(0)
d2["blackout_blocks"] = d2["blackout_blocks"].fillna(0)
d2["total"] = d2["active_blocks"] + d2["blackout_blocks"]
d2 = d2.sort_values(["blackout_blocks", "active_blocks"], ascending=[True, True])

fig, ax = plt.subplots(figsize=(9.5, 8.2))
y_pos = np.arange(len(d2))
ax.barh(y_pos, d2["active_blocks"], color="#2a9d8f", label="Active A1-reporting blocks (n=144 clean)")
ax.barh(y_pos, d2["blackout_blocks"], left=d2["active_blocks"], color="#d62828",
        label="MIS Blackout blocks: 0 in A1 for 9 yrs (n=80)")

for i, (_, r) in enumerate(d2.iterrows()):
    if r["blackout_blocks"] > 0:
        ax.text(r["total"] + 0.15, i, f"{int(r['blackout_blocks'])} blackout",
                va="center", fontsize=8, color="#b51717")

ax.set_yticks(y_pos)
ax.set_yticklabels(d2["canonical_district"], fontsize=8.5)
ax.set_xlabel("Number of Blocks (excluding 8 sanctions > HH flagged blocks)")
ax.set_title("PMAY-G MIS Reporting Blackout Across Karnataka Districts (2017–2026)", fontweight="bold", pad=10)
ax.text(0.99, 0.02, f"Audit proof: 74 of 80 blackout blocks paid 3rd instalments (F9)\ncovering {int(blk['f9_inst3_ben_2023_26'].sum()):,} beneficiaries in 2023–26.",
        transform=ax.transAxes, ha="right", va="bottom", fontsize=8.5,
        bbox=dict(boxstyle="round,pad=0.4", facecolor="#fff3f3", edgecolor="#d62828", alpha=0.9))
ax.set_xlim(0, d2["total"].max() + 3.2)
ax.legend(frameon=False, loc="lower right", bbox_to_anchor=(1, 0.10))
fig.tight_layout()
fig.savefig(CHART_DIR / "fig2_mis_blackout_by_district.png", dpi=300)
plt.close(fig)

# =====================================================================
# FIG 3: ML Predictive Performance (Out-of-District CV vs Chronological)
# =====================================================================
models_a = ["Baseline\n(mean)", "Baseline\n(prev yr)", "XGB\n(shallow)", "RF\n(shallow)", "Ridge"]
mae_a = [5.70, 4.29, 3.95, 3.85, 3.55]
r2_a = [-0.032, 0.188, 0.414, 0.416, 0.511]
cols_a = ["#9e9e9e", "#6c757d", "#457b9d", "#2a9d8f", "#1d3557"]

models_b = ["Baseline\n(tr mean)", "Ridge", "XGB\n(shallow)", "RF\n(shallow)", "Baseline\n(prev yr)"]
mae_b = [6.87, 5.78, 4.58, 4.49, 4.26]
r2_b = [-0.143, -0.277, 0.139, 0.163, 0.192]
cols_b = ["#9e9e9e", "#d62828", "#457b9d", "#2a9d8f", "#1d3557"]

fig, axes = plt.subplots(1, 2, figsize=(11, 4.6), sharey=True)
for ax, names, maes, r2s, cols, title in [
    (axes[0], models_a, mae_a, r2_a, cols_a, "A. Out-of-District CV (2025–26 from 24–25 lags, n=143)"),
    (axes[1], models_b, mae_b, r2_b, cols_b, "B. Forward Chronological Split (Train 24–25 → Test 25–26, n=144)"),
]:
    bars = ax.bar(names, maes, color=cols, width=0.6)
    for bar, m, r2 in zip(bars, maes, r2s):
        ax.text(bar.get_x() + bar.get_width() / 2, m + 0.15, f"MAE {m:.2f}\n(R²={r2:.2f})",
                ha="center", va="bottom", fontsize=8)
    ax.set_title(title, fontweight="bold", fontsize=10, pad=10)
    ax.set_ylim(0, 8.2)

axes[0].set_ylabel("Mean Absolute Error (Completions per 1,000 HH) — Lower is Better")
fig.suptitle("Machine Learning Benchmark vs. Baselines (144 Active Reporting Blocks)", fontweight="bold", y=1.02)
fig.tight_layout()
fig.savefig(CHART_DIR / "fig3_ml_benchmark.png", dpi=300, bbox_inches="tight")
plt.close(fig)

# =====================================================================
# FIG 4: K-Means Implementation Clusters (n=144 Active Blocks)
# =====================================================================
fig, ax = plt.subplots(figsize=(8.8, 5.4))
palette = {"Low": "#d62828", "Moderate": "#f4a261", "High": "#2a9d8f"}
markers = {"Low": "o", "Moderate": "^", "High": "s"}

for grp in ["Low", "Moderate", "High"]:
    sub = cl[cl["cluster"] == grp]
    ax.scatter(
        sub["cum_rate_1000"], sub["recent_rate_1000"],
        c=palette[grp], marker=markers[grp], s=52, alpha=0.8, edgecolors="white", lw=0.5,
        label=f"{grp} (n={len(sub)}, 9-yr mean={sub['cum_rate_1000'].mean():.1f})"
    )

# Label 5 notable low-cluster / high-cluster extremes
top_high = cl.nlargest(3, "cum_rate_1000")
low_ex = cl[cl["cluster"] == "Low"].nsmallest(3, "cum_rate_1000")
for _, r in pd.concat([top_high, low_ex]).iterrows():
    short_lbl = r["block_id"].split("__")[1].title()
    ax.annotate(short_lbl, (r["cum_rate_1000"], r["recent_rate_1000"]),
                textcoords="offset points", xytext=(5, 4), fontsize=8, alpha=0.85)

ax.set_xscale("symlog", linthresh=10)
ax.set_yscale("symlog", linthresh=5)
ax.set_xlabel("9-Year Cumulative Completions per 1,000 HH (2017–2026, log scale)")
ax.set_ylabel("Recent 3-Year Mean Completions per 1,000 HH (2023–2026, log scale)")
ax.set_title("K-Means Implementation Clusters Across Active Karnataka Taluks (k=3, n=144)", fontweight="bold", pad=10)
ax.legend(frameon=True, facecolor="white", loc="upper left")
fig.tight_layout()
fig.savefig(CHART_DIR / "fig4_kmeans_clusters.png", dpi=300)
plt.close(fig)

print(f"Saved 4 charts to: {CHART_DIR}")