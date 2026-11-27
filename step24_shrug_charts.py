from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats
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

# Load merged active clusters + SHRUG data
cl = pd.read_csv(OUT_DIR / "cluster_assignments_active.csv", encoding="utf-8-sig")
shrug = pd.read_csv(CLEAN / "shrug_karnataka_blocks.csv", encoding="utf-8-sig")
df = cl.merge(shrug, on="block_id", how="left")

# =====================================================================
# FIG 6: "Inverse Capacity" — SHRUG Deprivation vs. 9-Yr Completion Rate
# =====================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.9), sharey=True)
palette = {"Low": "#d62828", "Moderate": "#f4a261", "High": "#2a9d8f"}
markers = {"Low": "o", "Moderate": "^", "High": "s"}

panels = [
    (ax1, "pc11_ag_work_share", "A. Agricultural Workforce Share (Census 2011)",
     "Agricultural Workers (% of Total Rural Workers)"),
    (ax2, "secc_kutcha_wall_share", "B. Kutcha Wall Housing Share (SECC 2011)",
     "Households with Non-Solid / Kutcha Walls (%)"),
]

for ax, col, title, xlabel in panels:
    sub_all = df.dropna(subset=[col, "cum_rate_1000"]).copy()
    x_pct = sub_all[col] * 100.0
    y_val = sub_all["cum_rate_1000"]

    for grp in ["Low", "Moderate", "High"]:
        s = sub_all[sub_all["cluster"] == grp]
        ax.scatter(
            s[col] * 100.0, s["cum_rate_1000"],
            c=palette[grp], marker=markers[grp], s=48, alpha=0.82,
            edgecolors="white", lw=0.5, label=f"{grp} (n={len(s)})"
        )

    # Trend line on log1p(y) mapped back for visual clarity
    slope, intercept = np.polyfit(x_pct, np.log1p(y_val), 1)
    xs = np.linspace(x_pct.min(), x_pct.max(), 100)
    ax.plot(xs, np.expm1(slope * xs + intercept), color="#1d3557", ls="--", lw=1.6, alpha=0.85)

    rho, pval = stats.spearmanr(sub_all[col], y_val)
    p_txt = "p < 0.0001" if pval < 0.0001 else f"p = {pval:.3f}"
    ax.text(
        0.97, 0.95, f"Spearman ρ = {rho:+.3f}\n({p_txt})",
        transform=ax.transAxes, ha="right", va="top", fontsize=9, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="white", edgecolor="#cccccc", alpha=0.9)
    )

    ax.set_yscale("symlog", linthresh=10)
    ax.set_xlabel(xlabel)
    ax.set_title(title, fontweight="bold", fontsize=10, pad=10)

ax1.set_ylabel("9-Year Cumulative Completions per 1,000 HH (log scale)")
handles, labels = ax1.get_legend_handles_labels()
fig.legend(handles, labels, frameon=False, ncol=3, loc="lower center", bbox_to_anchor=(0.5, -0.02))
fig.suptitle("Inverse Capacity: More Deprived Taluks Completed Fewer PMAY-G Houses (n = 144)",
             fontweight="bold", y=1.01)
fig.tight_layout(rect=[0, 0.04, 1, 0.98])
fig.savefig(CHART_DIR / "fig6_shrug_inverse_capacity.png", dpi=300, bbox_inches="tight")
plt.close(fig)

# =====================================================================
# FIG 7: ML Benchmark With vs. Without SHRUG Socioeconomic Features
# =====================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.8), gridspec_kw={"width_ratios": [1.15, 1.0]})

models = ["Ridge", "RF (shallow)", "XGB (shallow)"]
x = np.arange(len(models))

# Panel A: No-lag models (R2)
w_a = 0.25
r2_shrug_only = [0.108, 0.121, 0.019]
r2_mis_only   = [0.105, 0.013, -0.024]
r2_mis_shrug  = [0.143, 0.129, 0.045]

b1 = ax1.bar(x - w_a, r2_shrug_only, width=w_a, color="#f4a261", label="SHRUG Only (7 feats)")
b2 = ax1.bar(x,       r2_mis_only,   width=w_a, color="#457b9d", label="MIS Core Only (3 feats)")
b3 = ax1.bar(x + w_a, r2_mis_shrug,  width=w_a, color="#1d3557", label="MIS Core + SHRUG (10 feats)")

for bars in [b1, b2, b3]:
    for bar in bars:
        h = bar.get_height()
        va = "bottom" if h >= 0 else "top"
        dy = 0.005 if h >= 0 else -0.006
        ax1.text(bar.get_x() + bar.get_width() / 2, h + dy, f"{h:.3f}",
                 ha="center", va=va, fontsize=8)

ax1.axhline(0, color="#333333", lw=0.8)
ax1.set_xticks(x)
ax1.set_xticklabels(models)
ax1.set_ylim(-0.06, 0.20)
ax1.set_ylabel("Out-of-District CV R² (Higher is Better)")
ax1.set_title("A. No-Lag Models: SHRUG Boosts All Models", fontweight="bold", fontsize=10, pad=10)
ax1.legend(frameon=False, loc="upper right", fontsize=8.5)

# Panel B: Lagged pipeline models (R2)
w_b = 0.34
r2_lag_only  = [0.512, 0.416, 0.414]
r2_lag_shrug = [0.438, 0.451, 0.411]

b4 = ax2.bar(x - w_b / 2, r2_lag_only,  width=w_b, color="#2a9d8f", label="Lagged Pipeline Only (7 feats)")
b5 = ax2.bar(x + w_b / 2, r2_lag_shrug, width=w_b, color="#1d3557", label="Lagged Pipeline + SHRUG (14 feats)")

for bars in [b4, b5]:
    for bar in bars:
        h = bar.get_height()
        ax2.text(bar.get_x() + bar.get_width() / 2, h + 0.012, f"{h:.3f}",
                 ha="center", va="bottom", fontsize=8.5, fontweight="bold")

ax2.set_xticks(x)
ax2.set_xticklabels(models)
ax2.set_ylim(0, 0.60)
ax2.set_ylabel("Out-of-District CV R² (Higher is Better)")
ax2.set_title("B. Lagged Pipeline: Helps RF, Hurts Ridge", fontweight="bold", fontsize=10, pad=10)
ax2.legend(frameon=False, loc="upper right", fontsize=8.5)

fig.suptitle("Impact of External SHRUG v2.2 Socioeconomic Features on ML Accuracy (2025–26, n = 143)",
             fontweight="bold", y=1.02)
fig.tight_layout()
fig.savefig(CHART_DIR / "fig7_shrug_ml_comparison.png", dpi=300, bbox_inches="tight")
plt.close(fig)

print(f"Saved fig6 & fig7 to: {CHART_DIR}")