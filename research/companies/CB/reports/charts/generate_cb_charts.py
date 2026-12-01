#!/usr/bin/env python3
"""
Chubb Limited (NYSE: CB) — Institutional Chart Generation Suite (20 Charts @ 300 DPI)
Report Date: 2026-11-30 | Market Data As-Of: 2026-11-27
All data pulled directly from audited CB_Financial_Model_2026-11-30.xlsx, model_summary.json,
SEC filings, and yfinance market history (zero fabricated data).
"""

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/CB")
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Color Palette
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.5,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
LBLUE = "#9DC3E6"
TEAL = "#217346"
AMBER = "#D9822B"
RED = "#C00000"
SLATE = "#595959"
PURPLE = "#7030A0"
GOLD = "#BF9000"

ms = json.load(open(ROOT / "data" / "model_summary.json"))
wb = openpyxl.load_workbook(ROOT / "models" / "CB_Financial_Model_2026-11-30.xlsx", data_only=True)
ws_comp = wb["Comparable Companies"]
ws_rev = wb["Revenue Model"]
ws_bs = wb["Balance Sheet"]
ws_is = wb["Income Statement"]

YRS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
YRS_LBL = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def vals(d, keys=YRS):
    return [d[k] for k in keys]

def save_fig(fig, fname, src_text):
    fig.text(0.01, 0.01, f"Source: {src_text} | DRAFT — INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#666666", style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.96])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out.name

manifest = []

# ==============================================================================
# CHART 01: 5-Year Relative Stock Price Performance (CB vs S&P 500 vs KIE)
# ==============================================================================
def load_close(fname):
    df = pd.read_csv(ROOT / "data" / fname)
    df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_localize(None)
    return df.set_index("Date")["Close"]

cb_p = load_close("cb_price_history.csv")
sp_p = load_close("gspc_price_history.csv")
kie_p = load_close("kie_price_history.csv")
df_p = pd.concat([cb_p, sp_p, kie_p], axis=1, join="inner").dropna()
df_p.columns = ["CB", "SP500", "KIE"]
df_idx = df_p / df_p.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10.2, 4.85), gridspec_kw={"height_ratios": [1.25, 1.0]}, sharex=True)
ax1.plot(df_p.index, df_p["CB"], color=NAVY, lw=2.2, label="Chubb Limited (NYSE: CB)")
ax1.axhline(ms["target_rounded"], color=TEAL, ls="--", lw=1.6, label=f"12M Target Price: ${ms['target_rounded']} (+{ms['implied_return_pct']:.1f}%)")
ax1.axhline(ms["price"], color=AMBER, ls=":", lw=1.3, label=f"Current Price (2026-11-27): ${ms['price']:.2f}")
ax1.fill_between(df_p.index, df_p["CB"].min()*0.95, df_p["CB"], color=LBLUE, alpha=0.22)
ax1.set_title("Chubb Limited (NYSE: CB) — 5-Year Share Price & Relative Performance vs. Benchmarks", color=NAVY, pad=10)
ax1.set_ylabel("Share Price (USD)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.grid(True, alpha=0.6)
ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9)

ax2.plot(df_idx.index, df_idx["CB"], color=NAVY, lw=2.0, label=f"CB (+{df_idx['CB'].iloc[-1]-100:.1f}%)")
ax2.plot(df_idx.index, df_idx["SP500"], color=SLATE, lw=1.5, ls="--", label=f"S&P 500 (+{df_idx['SP500'].iloc[-1]-100:.1f}%)")
ax2.plot(df_idx.index, df_idx["KIE"], color=STEEL, lw=1.5, ls="-.", label=f"SPDR S&P Insurance ETF / KIE (+{df_idx['KIE'].iloc[-1]-100:.1f}%)")
ax2.set_ylabel("Indexed (Nov 2021 = 100)")
ax2.grid(True, alpha=0.6)
ax2.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9)
manifest.append((save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices (2021-11-29 to 2026-11-27), Equity Research Model"), "5-Year Share Price & Relative Performance (CB vs. S&P 500 & KIE)"))

# ==============================================================================
# CHART 02: Consolidated NPW & NPE Trajectory + YoY Growth
# ==============================================================================
npw_v = [v/1000 for v in vals(ms["segments_npw"]["Total Consolidated"])]
npe_v = [v/1000 for v in vals(ms["total_npe"])]
yoy_npw = [None] + [(npw_v[i]/npw_v[i-1]-1)*100 for i in range(1, len(npw_v))]

fig, ax1 = plt.subplots(figsize=(10.2, 5.4))
x = np.arange(len(YRS))
w = 0.36
b1 = ax1.bar(x - w/2, npw_v, width=w, color=NAVY, label="Net Premiums Written (NPW, $B)")
b2 = ax1.bar(x + w/2, npe_v, width=w, color=SKY, label="Net Premiums Earned (NPE, $B)")
ax1.axvline(2.5, color=SLATE, ls="--", lw=1.1, alpha=0.8)
ax1.text(2.55, max(npw_v)*1.03, "Forecast →", fontsize=8.5, color=SLATE, fontweight="bold")
for i, v in enumerate(npw_v):
    ax1.text(x[i]-w/2, v+0.9, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.5, color=NAVY, fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(YRS_LBL)
ax1.set_ylabel("Premiums ($ Billions)")
ax1.set_ylim(0, max(npw_v)*1.18)
ax1.grid(True, axis="y", alpha=0.5)

ax2 = ax1.twinx()
ax2.plot(x[1:], yoy_npw[1:], color=AMBER, marker="o", lw=2.2, label="NPW YoY Growth (%)")
for i in range(1, len(x)):
    ax2.text(x[i], yoy_npw[i]+0.45, f"{yoy_npw[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylabel("NPW YoY Growth (%)")
ax2.set_ylim(0, 14)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Consolidated Net Premiums Written & Earned Trajectory (FY2023A–FY2031E)", color=NAVY, pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_02_consolidated_npw_npe_trajectory.png", "Chubb FY2025 10-K, Q3 2026 10-Q, Financial Model"), "Consolidated NPW & NPE Trajectory ($B & YoY Growth %)"))

# ==============================================================================
# CHART 03 (CORE PRIORITY): Net Premiums Written by 6 Segments (Stacked Area)
# ==============================================================================
segs = ["NA Commercial", "Overseas General", "NA Personal", "Life Insurance", "NA Agricultural", "Global Reinsurance"]
seg_colors = [NAVY, STEEL, SKY, TEAL, AMBER, SLATE]
seg_data = np.array([[ms["segments_npw"][s][y]/1000 for y in YRS] for s in segs])

fig, ax = plt.subplots(figsize=(10.5, 5.6))
ax.stackplot(x, seg_data, labels=segs, colors=seg_colors, alpha=0.90)
ax.axvline(2.5, color="white", ls="--", lw=1.4)
ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
ax.text(2.56, sum(seg_data[:, -1])*0.96, "Forecast →", fontsize=8.5, color=SLATE, fontweight="bold")
# Annotate FY25A and FY31E totals and Life share
tot_25 = seg_data[:, 2].sum(); tot_31 = seg_data[:, -1].sum()
ax.annotate(f"FY25A: ${tot_25:.1f}B\n(Life: 13.3%)", xy=(2, tot_25), xytext=(1.2, tot_25+8),
            arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.5, fontweight="bold", color=NAVY)
ax.annotate(f"FY31E: ${tot_31:.1f}B\n(Life: {seg_data[3,-1]/tot_31*100:.1f}%)", xy=(8, tot_31), xytext=(6.4, tot_31+5),
            arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(YRS_LBL)
ax.set_ylabel("Net Premiums Written ($ Billions)")
ax.set_ylim(0, tot_31*1.16)
ax.set_title("Net Premiums Written by Operating Segment — 6-Segment Diversification (FY2023A–FY2031E)", color=NAVY, pad=12)
ax.grid(True, axis="y", alpha=0.45)
ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.95)
manifest.append((save_fig(fig, "chart_03_revenue_by_segment.png", "Chubb FY2025 10-K Note 19, Q3 2026 Financial Supplement, Financial Model"), "[CORE] Net Premiums Written by 6 Segments (Stacked Area)"))

# ==============================================================================
# CHART 04 (CORE PRIORITY): Net Premiums Earned by Geographic Region (Stacked Bar)
# ==============================================================================
# Pull live from Revenue Model rows 50..53 for YRS (cols 2,3,4,6,7,8,9,10,11)
yr_col_map = [2, 3, 4, 6, 7, 8, 9, 10, 11]
geo_names = ["North America", "Asia (incl. Huatai & Cigna Asia)", "EMEA", "Latin America"]
geo_vals = np.array([[ws_rev.cell(50+i, c).value/1000.0 for c in yr_col_map] for i in range(4)])
geo_colors = [NAVY, TEAL, STEEL, AMBER]

fig, ax = plt.subplots(figsize=(10.2, 5.4))
bottom = np.zeros(len(YRS))
for i in range(4):
    ax.bar(x, geo_vals[i], bottom=bottom, width=0.58, color=geo_colors[i], label=geo_names[i])
    # Label North America and Asia shares on FY23A, FY25A, FY31E
    for idx in [0, 2, 5, 8]:
        pct = geo_vals[i, idx] / geo_vals[:, idx].sum() * 100
        if pct >= 10:
            ax.text(x[idx], bottom[idx] + geo_vals[i, idx]/2, f"{pct:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
    bottom += geo_vals[i]
for i in range(len(YRS)):
    ax.text(x[i], bottom[i]+0.8, f"${bottom[i]:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(YRS_LBL)
ax.set_ylabel("Net Premiums Earned ($ Billions)")
ax.set_ylim(0, bottom.max()*1.16)
ax.set_title("Net Premiums Earned by Geographic Region — Rising Asia Mix (FY2023A–FY2031E)", color=NAVY, pad=12)
ax.grid(True, axis="y", alpha=0.5)
ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_04_revenue_by_geography.png", "Chubb FY2025 10-K Note 19 (Location of Risk), Financial Model"), "[CORE] Net Premiums Earned by Geography (Stacked Bar)"))

# ==============================================================================
# CHART 05: P&C Segment Combined Ratio vs CAY ex-CAT CR (FY25A vs 9M26A)
# ==============================================================================
seg5 = ["NA Commercial\nP&C", "NA Personal\nP&C", "NA Agricultural\n(Rain & Hail)", "Overseas\nGeneral", "Global\nReinsurance", "Total P&C\nConsolidated"]
cr_25 = [81.4, 91.5, 82.3, 85.0, 79.3, 85.7]
cr_9m26 = [85.2, 70.3, 85.3, 84.1, 77.5, 84.0]
cay_9m26 = [81.9, 70.4, 87.7, 85.0, 76.3, 82.3]

fig, ax = plt.subplots(figsize=(10.5, 5.4))
x5 = np.arange(len(seg5)); w5 = 0.26
ax.bar(x5 - w5, cr_25, width=w5, color=LBLUE, edgecolor=NAVY, lw=0.6, label="FY2025A Combined Ratio (%)")
ax.bar(x5, cr_9m26, width=w5, color=NAVY, label="9M 2026A Combined Ratio (%)")
ax.bar(x5 + w5, cay_9m26, width=w5, color=TEAL, label="9M 2026A CAY ex-CAT Combined Ratio (%)")
ax.axhline(100, color=RED, ls="--", lw=1.2, label="Underwriting Breakeven (100%)")
for i in range(len(seg5)):
    ax.text(x5[i]-w5, cr_25[i]+0.8, f"{cr_25[i]:.1f}%", ha="center", va="bottom", fontsize=7.5, color=SLATE)
    ax.text(x5[i], cr_9m26[i]+0.8, f"{cr_9m26[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.text(x5[i]+w5, cay_9m26[i]+0.8, f"{cay_9m26[i]:.1f}%", ha="center", va="bottom", fontsize=7.5, color=TEAL)
ax.set_xticks(x5); ax.set_xticklabels(seg5)
ax.set_ylim(55, 106)
ax.set_ylabel("Combined Ratio (%) — Lower is Better")
ax.set_title("P&C Underwriting Excellence Across All 5 Segments (FY2025A vs. 9M 2026A)", color=NAVY, pad=12)
ax.grid(True, axis="y", alpha=0.5)
ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_05_segment_combined_ratios.png", "Chubb FY2025 10-K, Q3 2026 Financial Supplement Table 8"), "P&C Segment Combined Ratios vs. CAY ex-CAT (FY25A vs. 9M26A)"))

# ==============================================================================
# CHART 06: Disaggregated P&C Combined Ratio Decomposition (FY23A–FY31E)
# ==============================================================================
cay_l = [v*100 for v in vals(ms["pc_cay_ex_cat_loss"])]
cat_l = [v*100 for v in vals(ms["pc_cat_pct"])]
ppd_l = [v*100 for v in vals(ms["pc_ppd_pct"])]  # negative
exp_l = [v*100 for v in vals(ms["pc_exp_ratio"])]
cr_tot = [v*100 for v in vals(ms["pc_cr"])]

fig, ax = plt.subplots(figsize=(10.5, 5.5))
ax.bar(x, cay_l, width=0.55, color=NAVY, label="CAY Loss Ratio ex-CAT")
ax.bar(x, cat_l, bottom=cay_l, width=0.55, color=RED, alpha=0.82, label="Catastrophe (CAT) Losses")
ax.bar(x, exp_l, bottom=np.array(cay_l)+np.array(cat_l), width=0.55, color=SKY, label="Expense Ratio (Acq. + Admin)")
ax.bar(x, ppd_l, width=0.55, color=TEAL, label="Favorable Prior-Period Dev. (PPD)")
ax.plot(x, cr_tot, color=AMBER, marker="D", lw=2.3, ms=6, label="Net Headline P&C Combined Ratio")
for i, v in enumerate(cr_tot):
    ax.text(x[i], v+1.6, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.3, color="#9A5B13", fontweight="bold")
ax.axhline(0, color="black", lw=0.8)
ax.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(YRS_LBL)
ax.set_ylim(-6, 102)
ax.set_ylabel("Ratio (% of P&C Net Premiums Earned)")
ax.set_title("Disaggregated P&C Combined Ratio Build — Underwriting Margin Durability (FY2023A–FY2031E)", color=NAVY, pad=12)
ax.grid(True, axis="y", alpha=0.5)
ax.legend(loc="lower right", ncol=2, frameon=True, facecolor="white", framealpha=0.95)
manifest.append((save_fig(fig, "chart_06_pc_combined_ratio_waterfall.png", "Chubb FY2025 10-K, Q3 2026 Supplement, Financial Model"), "Disaggregated P&C Combined Ratio Decomposition (FY23A–FY31E)"))

# ==============================================================================
# CHART 07: Pre-Tax Catastrophe Losses vs Favorable PPD ($M)
# ==============================================================================
cat_m = [ws_rev.cell(37, c).value for c in yr_col_map]
ppd_m = [-ws_rev.cell(38, c).value for c in yr_col_map]  # positive favorable release for visual comparison

fig, ax = plt.subplots(figsize=(10.2, 5.2))
w7 = 0.36
ax.bar(x - w7/2, cat_m, width=w7, color=RED, alpha=0.82, label="Pre-Tax Net CAT Losses ($M)")
ax.bar(x + w7/2, ppd_m, width=w7, color=TEAL, alpha=0.88, label="Pre-Tax Favorable Reserve Releases / PPD ($M)")
for i in range(len(YRS)):
    ax.text(x[i]-w7/2, cat_m[i]+55, f"${cat_m[i]:,.0f}", ha="center", va="bottom", fontsize=7.2, color=RED, fontweight="bold")
    ax.text(x[i]+w7/2, ppd_m[i]+55, f"${ppd_m[i]:,.0f}", ha="center", va="bottom", fontsize=7.2, color=TEAL, fontweight="bold")
ax.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(YRS_LBL)
ax.set_ylim(0, max(cat_m)*1.18)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylabel("Pre-Tax Amount ($ Millions)")
ax.set_title("Catastrophe Loss Load vs. Favorable Prior-Period Reserve Development (FY2023A–FY2031E)", color=NAVY, pad=12)
ax.grid(True, axis="y", alpha=0.5)
ax.legend(loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_07_cat_and_ppd_history.png", "Chubb FY2025 10-K, Q3 2026 Supplement, Financial Model"), "Pre-Tax CAT Losses vs. Favorable Reserve Releases (PPD)"))

# ==============================================================================
# CHART 08: P&C Underwriting Income ($B) & Underwriting Margin (%)
# ==============================================================================
uw_inc = [v/1000 for v in vals(ms["pc_uw_income"])]
uw_mgn = [(1 - v)*100 for v in vals(ms["pc_cr"])]

fig, ax1 = plt.subplots(figsize=(10.2, 5.2))
ax1.bar(x, uw_inc, width=0.55, color=NAVY, alpha=0.92, label="P&C Underwriting Income ($B)")
for i, v in enumerate(uw_inc):
    ax1.text(x[i], v+0.15, f"${v:.2f}B", ha="center", va="bottom", fontsize=8, color=NAVY, fontweight="bold")
ax1.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax1.set_xticks(x); ax1.set_xticklabels(YRS_LBL)
ax1.set_ylabel("P&C Underwriting Income ($ Billions)")
ax1.set_ylim(0, max(uw_inc)*1.20)
ax1.grid(True, axis="y", alpha=0.5)

ax2 = ax1.twinx()
ax2.plot(x, uw_mgn, color=TEAL, marker="o", lw=2.3, label="P&C Underwriting Margin (1 - CR, %)")
for i, v in enumerate(uw_mgn):
    ax2.text(x[i], v+0.35, f"{v:.1f}%", ha="center", va="bottom", fontsize=8, color=TEAL, fontweight="bold")
ax2.set_ylabel("Underwriting Margin (%)")
ax2.set_ylim(8, 20)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("P&C Underwriting Income & Underwriting Margin Durability (FY2023A–FY2031E)", color=NAVY, pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_08_pc_underwriting_income.png", "Chubb FY2025 10-K, Q3 2026 Supplement, Financial Model"), "P&C Underwriting Income ($B) & Margin (%)"))

# ==============================================================================
# CHART 09: Life Insurance Secular Growth Engine (Cigna Asia + Huatai China)
# ==============================================================================
life_npw = [v/1000 for v in vals(ms["segments_npw"]["Life Insurance"])]
life_sh = [ms["segments_npw"]["Life Insurance"][y]/ms["segments_npw"]["Total Consolidated"][y]*100 for y in YRS]

fig, ax1 = plt.subplots(figsize=(10.2, 5.2))
ax1.bar(x, life_npw, width=0.55, color=TEAL, alpha=0.90, label="Life Insurance NPW ($B)")
for i, v in enumerate(life_npw):
    ax1.text(x[i], v+0.25, f"${v:.2f}B", ha="center", va="bottom", fontsize=8, color=TEAL, fontweight="bold")
ax1.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax1.set_xticks(x); ax1.set_xticklabels(YRS_LBL)
ax1.set_ylabel("Life Insurance NPW ($ Billions)")
ax1.set_ylim(0, max(life_npw)*1.20)
ax1.grid(True, axis="y", alpha=0.5)

ax2 = ax1.twinx()
ax2.plot(x, life_sh, color=NAVY, marker="s", lw=2.3, label="Life Share of Consolidated NPW (%)")
for i, v in enumerate(life_sh):
    ax2.text(x[i], v+0.4, f"{v:.1f}%", ha="center", va="bottom", fontsize=8, color=NAVY, fontweight="bold")
ax2.set_ylabel("Share of Consolidated NPW (%)")
ax2.set_ylim(8, 22)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Chubb Life Insurance — Asian Secular Growth Engine (Cigna Asia + 87.2% Huatai Group)", color=NAVY, pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_09_life_insurance_growth_engine.png", "Chubb FY2025 10-K, Q3 2026 Supplement, Financial Model"), "Chubb Life Insurance NPW Growth & Mix Expansion"))

# ==============================================================================
# CHART 10: $175.5B Invested Assets Composition & Fixed-Income Maturity Ladder (Q3 2026A)
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.0, 5.0))
# Left: Asset allocation Q3'26A ($175,517M GAAP Invested Assets)
alloc_lbl = ["Fixed Maturities\nAFS ($125.8B)", "Private Equities\n($17.5B)", "Other Investments\n($10.9B)", "Public Equities\n($10.8B)", "Short-Term & Cash\n($8.3B)", "Private Debt HFI\n($2.3B)"]
alloc_val = [125.804, 17.528, 10.861, 10.760, 8.303, 2.261]
alloc_col = [NAVY, STEEL, SKY, TEAL, AMBER, SLATE]
y_pos = np.arange(len(alloc_lbl))
ax1.barh(y_pos, alloc_val, color=alloc_col, height=0.62)
ax1.invert_yaxis()
for i, v in enumerate(alloc_val):
    ax1.text(v + 2.0, i, f"${v:.1f}B ({v/sum(alloc_val)*100:.1f}%)", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.set_xlim(0, 165)
ax1.set_yticks(y_pos); ax1.set_yticklabels(alloc_lbl)
ax1.set_xlabel("Carrying Value ($ Billions)")
ax1.set_title("Total Invested Assets Mix ($175.5B, Q3'26A)", color=NAVY, fontsize=11)
ax1.grid(True, axis="x", alpha=0.5)

# Right: AFS Fixed Maturities Composition ($125.8B Fair Value, Q3'26 10-Q Note 4)
fi_lbl = ["Corporate &\nABS", "Non-U.S. Gov\n& Corp", "Mortgage-\nBacked (MBS)", "U.S. & Local\nGovernment"]
fi_val = [47.142, 42.466, 32.809, 3.387]
fi_col = [NAVY, STEEL, TEAL, AMBER]
y_fi = np.arange(len(fi_lbl))
ax2.barh(y_fi, fi_val, color=fi_col, height=0.55)
ax2.invert_yaxis()
for i, v in enumerate(fi_val):
    ax2.text(v + 1.0, i, f"${v:.1f}B ({v/sum(fi_val)*100:.1f}%)", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.set_xlim(0, 65)
ax2.set_yticks(y_fi); ax2.set_yticklabels(fi_lbl)
ax2.set_xlabel("Fair Value ($ Billions)")
ax2.set_title("AFS Fixed Maturities ($125.8B | A/A | 5.0-Yr Dur.)", color=NAVY, fontsize=11)
ax2.grid(True, axis="x", alpha=0.5)
fig.suptitle("Chubb Investment Portfolio Architecture — High-Quality Fixed-Income Core (Q3 2026A)", color=NAVY, fontsize=13, fontweight="bold", y=0.99)
manifest.append((save_fig(fig, "chart_10_investment_portfolio_mix.png", "Chubb Q3 2026 Form 10-Q Note 4 & Financial Supplement p.18"), "$175.5B Invested Assets & $125.8B AFS Fixed-Income Breakdown"))

# ==============================================================================
# CHART 11: GAAP & Adjusted NII ($B) + Fixed-Income Book Yield Roll-Up vs 6.2% Market Yield
# ==============================================================================
gnii = [v/1000 for v in vals(ms["gaap_nii"])]
anii = [v/1000 for v in vals(ms["adj_nii"])]
byld = [v*100 for v in vals(ms["fi_book_yield"])]

fig, ax1 = plt.subplots(figsize=(10.4, 5.4))
w11 = 0.36
ax1.bar(x - w11/2, gnii, width=w11, color=NAVY, label="GAAP Net Investment Income ($B)")
ax1.bar(x + w11/2, anii, width=w11, color=SKY, label="Adjusted Net Investment Income ($B)")
for i, v in enumerate(anii):
    ax1.text(x[i]+w11/2, v+0.18, f"${v:.2f}B", ha="center", va="bottom", fontsize=7.5, color=STEEL, fontweight="bold")
ax1.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax1.set_xticks(x); ax1.set_xticklabels(YRS_LBL)
ax1.set_ylabel("Pre-Tax Investment Income ($ Billions)")
ax1.set_ylim(0, max(anii)*1.22)
ax1.grid(True, axis="y", alpha=0.5)

ax2 = ax1.twinx()
ax2.plot(x, byld, color=TEAL, marker="o", lw=2.3, label="Fixed-Income Avg. Book Yield (%)")
ax2.axhline(6.2, color=AMBER, ls="--", lw=1.6, label="Q3'26A Market / New-Money Yield (6.2%)")
for i, v in enumerate(byld):
    ax2.text(x[i], v+0.12, f"{v:.2f}%", ha="center", va="bottom", fontsize=7.8, color=TEAL, fontweight="bold")
ax2.set_ylabel("Fixed-Income Yield (%)")
ax2.set_ylim(3.5, 7.0)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax1.set_title("Net Investment Income Compounding & +100 bps Reinvestment Yield Tailwind (FY2023A–FY2031E)", color=NAVY, pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_11_nii_and_yield_rollup.png", "Chubb Q3 2026 Supplement p.18, FY2025 10-K, Financial Model"), "GAAP & Adjusted NII ($B) vs. Fixed-Income Book Yield Roll-Up"))

# ==============================================================================
# CHART 12: Total Invested Assets vs Net Insurance Float ($B)
# ==============================================================================
inv_a = [v/1000 for v in vals(ms["invested_assets"])]
flt_v = [v/1000 for v in vals(ms["float"])]

fig, ax = plt.subplots(figsize=(10.2, 5.2))
ax.plot(x, inv_a, color=NAVY, marker="o", lw=2.5, label="Total Invested Assets ($B)")
ax.fill_between(x, flt_v, inv_a, color=LBLUE, alpha=0.28, label="Equity & Debt Funded Invested Assets")
ax.plot(x, flt_v, color=TEAL, marker="s", lw=2.3, label="Net Insurance Float (Negative/Zero-Cost Funding, $B)")
ax.fill_between(x, 0, flt_v, color=TEAL, alpha=0.15)
for i in [0, 2, 4, 6, 8]:
    ax.text(x[i], inv_a[i]+5, f"${inv_a[i]:.0f}B", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
    ax.text(x[i], flt_v[i]+5, f"${flt_v[i]:.0f}B", ha="center", fontsize=8.3, color=TEAL, fontweight="bold")
ax.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(YRS_LBL)
ax.set_ylim(0, max(inv_a)*1.16)
ax.set_ylabel("Balance Sheet Value ($ Billions)")
ax.set_title("Invested Assets & Insurance Float Compounding Engine (FY2023A–FY2031E)", color=NAVY, pad=12)
ax.grid(True, alpha=0.5)
ax.legend(loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_12_insurance_float_compounding.png", "Chubb FY2025 10-K, Q3 2026 10-Q, Financial Model"), "Total Invested Assets vs. Net Insurance Float ($B)"))

# ==============================================================================
# CHART 13: GAAP Net Income vs Core Operating Income ($B) & Core Operating EPS
# ==============================================================================
gni = [v/1000 for v in vals(ms["gaap_ni"])]
coni = [v/1000 for v in vals(ms["core_op_ni"])]
ceps = vals(ms["core_op_eps"])

fig, ax1 = plt.subplots(figsize=(10.4, 5.4))
w13 = 0.36
ax1.bar(x - w13/2, gni, width=w13, color=LBLUE, edgecolor=NAVY, lw=0.6, label="GAAP Net Income to Chubb ($B)")
ax1.bar(x + w13/2, coni, width=w13, color=NAVY, label="Core Operating Income ($B)")
ax1.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax1.set_xticks(x); ax1.set_xticklabels(YRS_LBL)
ax1.set_ylabel("Net Income ($ Billions)")
ax1.set_ylim(0, max(coni)*1.25)
ax1.grid(True, axis="y", alpha=0.5)

ax2 = ax1.twinx()
ax2.plot(x, ceps, color=AMBER, marker="o", lw=2.5, label="Core Operating Diluted EPS ($/sh)")
for i, v in enumerate(ceps):
    ax2.text(x[i], v+1.1, f"${v:.2f}", ha="center", va="bottom", fontsize=8.0, color="#9A5B13", fontweight="bold")
ax2.set_ylabel("Core Operating Diluted EPS ($/sh)")
ax2.set_ylim(15, max(ceps)*1.16)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("Earnings Compounding — GAAP NI, Core Operating Income & Diluted EPS (FY2023A–FY2031E)", color=NAVY, pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_13_earnings_and_eps_bridge.png", "Chubb FY2025 10-K, Q3 2026 Supplement, Financial Model"), "GAAP Net Income, Core Operating Income & Core Diluted EPS"))

# ==============================================================================
# CHART 14: GAAP ROE, Core Operating ROE & Core Operating ROTE vs Cost of Equity (Ke)
# ==============================================================================
groe = [v*100 for v in vals(ms["gaap_roe"])]
croe = [v*100 for v in vals(ms["core_roe"])]
crote = [v*100 for v in vals(ms["core_rote"])]

fig, ax = plt.subplots(figsize=(10.2, 5.2))
ax.plot(x, crote, color=NAVY, marker="o", lw=2.6, label="Core Operating ROTE (%)")
ax.plot(x, croe, color=STEEL, marker="s", lw=2.0, label="Core Operating ROE (%)")
ax.plot(x, groe, color=SKY, marker="^", lw=1.6, ls="--", label="GAAP ROE (%)")
ax.axhline(ms["ke_pct"], color=RED, ls="--", lw=1.8, label=f"Cost of Equity (Ke = {ms['ke_pct']:.2f}%)")
ax.fill_between(x, ms["ke_pct"], crote, color=TEAL, alpha=0.12, label="Excess Return Spread (ROTE - Ke)")
for i in range(len(YRS)):
    ax.text(x[i], crote[i]+0.7, f"{crote[i]:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
ax.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(YRS_LBL)
ax.set_ylim(5, 29)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("Return on Equity / Tangible Equity (%)")
ax.set_title("Structural Value Creation — Core ROTE vs. 8.80% Cost of Equity (FY2023A–FY2031E)", color=NAVY, pad=12)
ax.grid(True, alpha=0.5)
ax.legend(loc="lower left", ncol=2, frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_14_roe_and_rote_trajectory.png", "Chubb Q3 2026 Supplement, Financial Model"), "GAAP ROE, Core ROE & Core ROTE vs. Cost of Equity (Ke)"))

# ==============================================================================
# CHART 15: BVPS, TBVPS & TBVPS ex-AOCI Compounding Trajectory
# ==============================================================================
bvps = vals(ms["bvps"])
tbvps = vals(ms["tbvps"])
tbvps_exaoci = vals(ms["tbvps_ex_aoci"])

fig, ax = plt.subplots(figsize=(10.2, 5.3))
ax.plot(x, bvps, color=NAVY, marker="o", lw=2.4, label="Book Value Per Share (BVPS)")
ax.plot(x, tbvps_exaoci, color=TEAL, marker="s", lw=2.1, ls="--", label="Tangible BVPS excl. AOCI")
ax.plot(x, tbvps, color=STEEL, marker="D", lw=2.4, label="Tangible Book Value Per Share (TBVPS)")
ax.fill_between(x, tbvps, tbvps_exaoci, color=AMBER, alpha=0.18, label="Unrealized AOCI Gap (Pull-to-Par Accretion)")
for i in [0, 2, 4, 6, 8]:
    ax.text(x[i], bvps[i]+8, f"${bvps[i]:.0f}", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
    ax.text(x[i], tbvps[i]-16, f"${tbvps[i]:.0f}", ha="center", fontsize=8.2, color=STEEL, fontweight="bold")
ax.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(YRS_LBL)
ax.set_ylim(60, max(bvps)*1.15)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylabel("Per Common Share (USD)")
ax.set_title("Book Value & Tangible Book Value Per Share Compounding — AOCI Pull-to-Par Tailwind", color=NAVY, pad=12)
ax.grid(True, alpha=0.5)
ax.legend(loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_15_bvps_tbvps_aoci_compounding.png", "Chubb Q3 2026 Supplement p.26, Financial Model"), "BVPS, TBVPS & TBVPS ex-AOCI Compounding Trajectory"))

# ==============================================================================
# CHART 16: Annual Capital Return (Dividends + Buybacks) & Diluted Share Shrinkage
# ==============================================================================
divs = [-v/1000 for v in vals(ms["dividends_paid"])]
buys = [-v/1000 for v in vals(ms["buybacks"])]
shrs = vals(ms["diluted_sh"])

fig, ax1 = plt.subplots(figsize=(10.2, 5.3))
ax1.bar(x, divs, width=0.52, color=TEAL, label="Common Cash Dividends Paid ($B)")
ax1.bar(x, buys, bottom=divs, width=0.52, color=NAVY, label="Common Share Repurchases ($B)")
for i in range(len(YRS)):
    tot = divs[i] + buys[i]
    ax1.text(x[i], tot+0.18, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.0, color=NAVY, fontweight="bold")
ax1.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax1.set_xticks(x); ax1.set_xticklabels(YRS_LBL)
ax1.set_ylabel("Capital Returned to Shareholders ($ Billions)")
ax1.set_ylim(0, max(np.array(divs)+np.array(buys))*1.25)
ax1.grid(True, axis="y", alpha=0.5)

ax2 = ax1.twinx()
ax2.plot(x, shrs, color=AMBER, marker="o", lw=2.4, label="Weighted Avg. Diluted Shares (M)")
for i in [0, 2, 4, 6, 8]:
    ax2.text(x[i], shrs[i]+4, f"{shrs[i]:.1f}M", ha="center", fontsize=8.0, color="#9A5B13", fontweight="bold")
ax2.set_ylabel("Diluted Common Shares (Millions)")
ax2.set_ylim(300, 440)
ax1.set_title("Shareholder Capital Return Engine & Share Count Shrinkage (33-Yr Dividend Aristocrat)", color=NAVY, pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_16_capital_return_and_shares.png", "Chubb FY2025 10-K, Q3 2026 10-Q, Financial Model"), "Dividends, Share Repurchases & Diluted Share Count Shrinkage"))

# ==============================================================================
# CHART 17: P&C Peer Regression — P/TBV (x) vs. LTM ROTE (%)
# ==============================================================================
p_tkrs, p_ptbv, p_rote, p_ntm = [], [], [], []
for r in range(6, 15):
    p_tkrs.append(ws_comp.cell(r, 2).value)
    p_ptbv.append(float(ws_comp.cell(r, 6).value))
    p_rote.append(float(ws_comp.cell(r, 7).value)*100)
    p_ntm.append(float(ws_comp.cell(r, 9).value))
cb_ptbv = float(ws_comp.cell(20, 6).value)
cb_rote = float(ws_comp.cell(20, 7).value)*100
cb_ntm = float(ws_comp.cell(20, 9).value)
slope = float(ws_comp["C24"].value) / 100.0
intercept = float(ws_comp["C25"].value)
r2 = float(ws_comp["C26"].value) * 100

fig, ax = plt.subplots(figsize=(10.0, 5.6))
ax.scatter(p_rote, p_ptbv, s=95, color=STEEL, edgecolor=NAVY, lw=1.0, zorder=4, label="P&C Insurance Peers (9 Companies)")
ax.scatter([cb_rote], [cb_ptbv], s=180, color=AMBER, edgecolor=NAVY, lw=1.5, marker="D", zorder=5, label=f"Chubb Limited (CB: {cb_ptbv:.2f}x P/TBV, {cb_rote:.1f}% ROTE)")
# Plot FY27E target implied point too
ax.scatter([ms["core_rote"]["FY2027E"]*100], [ms["target_ptbv_fy27"]], s=150, color=TEAL, edgecolor=NAVY, lw=1.2, marker="*", zorder=5, label=f"CB at $429 Target ({ms['target_ptbv_fy27']:.2f}x FY27E TBV)")
x_line = np.linspace(5, 48, 100)
ax.plot(x_line, intercept + slope * x_line, color=NAVY, ls="--", lw=1.8, label=f"Peer OLS Regression (R² = {r2:.1f}%)")
offsets = {"PGR": (0.8, 0.10), "TRV": (0.8, 0.08), "ALL": (-2.5, -0.20), "ACGL": (0.8, -0.15), "WRB": (0.8, 0.08), "HIG": (0.8, 0.08), "CINF": (0.8, -0.12), "AIG": (0.8, 0.06), "MKL": (0.8, 0.06)}
for t, rx, py in zip(p_tkrs, p_rote, p_ptbv):
    dx, dy = offsets.get(t, (0.8, 0.06))
    ax.annotate(t, (rx, py), xytext=(rx+dx, py+dy), fontsize=8.8, fontweight="bold", color=NAVY)
ax.annotate("CB (Current)", (cb_rote, cb_ptbv), xytext=(cb_rote-5.0, cb_ptbv+0.25), arrowprops=dict(arrowstyle="->", color=AMBER), fontsize=9, fontweight="bold", color="#9A5B13")
ax.set_xlabel("Return on Tangible Common Equity (LTM ROTE, %)")
ax.set_ylabel("Price / Tangible Book Value (P/TBV, x)")
ax.set_xlim(5, 48); ax.set_ylim(0.5, 4.6)
ax.set_title("P&C Insurance Peer Valuation Regression — P/TBV vs. ROTE (9 Peers + CB)", color=NAVY, pad=12)
ax.grid(True, alpha=0.5)
ax.legend(loc="upper left", frameon=True, facecolor="white")
manifest.append((save_fig(fig, "chart_17_peer_ptbv_vs_rote_regression.png", "Yahoo Finance (2026-11-27), Q3 2026 SEC XBRL 10-Q Filings, Financial Model"), "Peer P/TBV vs. ROTE Regression Analysis"))

# ==============================================================================
# CHART 18: P&C Peer Trading Multiples Benchmarking (Forward P/E & P/TBV)
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.2, 5.2))
# Sort by Forward P/E
all_t = p_tkrs + ["CB"]
all_pe = p_ntm + [cb_ntm]
order_pe = np.argsort(all_pe)
t_pe = [all_t[i] for i in order_pe]; v_pe = [all_pe[i] for i in order_pe]
c_pe = [AMBER if t == "CB" else STEEL for t in t_pe]
ax1.barh(range(len(t_pe)), v_pe, color=c_pe, height=0.62)
ax1.axvline(ms["peer_median_ntm_pe"], color=RED, ls="--", lw=1.4, label=f"Peer Median ({ms['peer_median_ntm_pe']:.2f}x)")
for i, v in enumerate(v_pe):
    ax1.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold", color=NAVY)
ax1.set_yticks(range(len(t_pe))); ax1.set_yticklabels(t_pe)
ax1.set_xlim(0, max(v_pe)*1.20)
ax1.set_xlabel("Forward P/E Multiple (x)")
ax1.set_title("NTM / FY27E Forward P/E Comparison", color=NAVY, fontsize=11)
ax1.grid(True, axis="x", alpha=0.5); ax1.legend(loc="lower right", fontsize=8)

all_pb = p_ptbv + [cb_ptbv]
order_pb = np.argsort(all_pb)
t_pb = [all_t[i] for i in order_pb]; v_pb = [all_pb[i] for i in order_pb]
c_pb = [AMBER if t == "CB" else NAVY for t in t_pb]
ax2.barh(range(len(t_pb)), v_pb, color=c_pb, height=0.62)
ax2.axvline(ms["peer_median_ptbv"], color=RED, ls="--", lw=1.4, label=f"Peer Median ({ms['peer_median_ptbv']:.2f}x)")
for i, v in enumerate(v_pb):
    ax2.text(v + 0.08, i, f"{v:.2f}x", va="center", fontsize=8.3, fontweight="bold", color=NAVY)
ax2.set_yticks(range(len(t_pb))); ax2.set_yticklabels(t_pb)
ax2.set_xlim(0, max(v_pb)*1.20)
ax2.set_xlabel("Price / Tangible Book Value (x)")
ax2.set_title("Current P/TBV Comparison (Q3'26A TCE)", color=NAVY, fontsize=11)
ax2.grid(True, axis="x", alpha=0.5); ax2.legend(loc="lower right", fontsize=8)
fig.suptitle("Global & U.S. P&C Insurance Peer Trading Multiples (As of 2026-11-27)", color=NAVY, fontsize=13, fontweight="bold", y=0.99)
manifest.append((save_fig(fig, "chart_18_peer_valuation_multiples.png", "Yahoo Finance (2026-11-27), Q3 2026 SEC XBRL Filings"), "Peer Forward P/E & P/TBV Multiples Benchmarking"))

# ==============================================================================
# CHART 28 (CORE PRIORITY): Excess-Capital Equity DDM 5x5 Sensitivity Heatmap
# ==============================================================================
grid = np.array(ms["sens_grid"], dtype=float)
ke_lbls = [f"{k:.2f}%" for k in ms["sens_ke_headers"]]
g_lbls = [f"{g:.2f}%" for g in ms["sens_g_headers"]]

fig, ax = plt.subplots(figsize=(9.6, 5.6))
sns.heatmap(
    grid, annot=True, fmt=".2f", cmap="RdYlGn", center=ms["price"],
    xticklabels=g_lbls, yticklabels=ke_lbls, linewidths=1.2, linecolor="white",
    cbar_kws={"label": "Implied Share Price ($)"}, ax=ax,
    annot_kws={"size": 10.5, "weight": "bold"}
)
# Prefix dollar signs to annotations
for t in ax.texts:
    t.set_text("$" + t.get_text())
# Highlight Base Case center cell (row 2, col 2)
rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0)
ax.add_patch(rect)
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold", color=NAVY)
ax.set_ylabel("Cost of Equity Discount Rate (Ke)", fontsize=10.5, fontweight="bold", color=NAVY)
ax.set_title(f"Excess-Capital Equity DDM 5×5 Sensitivity — Base Center = ${ms['ddm_perp']:.2f} (vs. ${ms['price']:.2f} Close)", color=NAVY, pad=12)
manifest.append((save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "CB_Financial_Model_2026-11-30.xlsx (DCF Tab, Live Formula Grid)"), "[CORE] Excess-Capital Equity DDM 5x5 Sensitivity Heatmap (Ke vs. g)"))

# ==============================================================================
# CHART 32 (CORE PRIORITY): Valuation Football Field
# ==============================================================================
methods = [
    "Excess-Capital Equity DDM\n(50% Wt | Ke ±50bp, g ±25bp)",
    "Justified P/TBV vs. ROTE\n(25% Wt | 50% Gordon / 50% OLS)",
    "Forward P/E Trading Comps\n(25% Wt | 12.0x–15.0x FY27E)",
    "Cross-Check: DDM Exit P/E\n(0% Wt | 12.5x FY31E NI ±8%)",
    "Cross-Check: Residual Income\n(0% Wt | EOY at Ke 8.80% ±8%)",
    "Bear / Base / Bull Scenarios\n(20% / 60% / 20% Prob-Wtd $431)",
    "52-Week NYSE Trading Range\n(Trailing 12M High / Low)",
]
lows  = [ms["ddm_low"], ms["ptbv_low"], ms["fwd_pe_low"], ms["ddm_exit_pe"]*0.92, ms["residual_income"]*0.92, ms["scenarios"]["Bear"]["value"], 288.40]
bases = [ms["ddm_perp"], ms["ptbv_base"], ms["fwd_pe_base"], ms["ddm_exit_pe"], ms["residual_income"], ms["target_raw"], ms["price"]]
highs = [ms["ddm_high"], ms["ptbv_high"], ms["fwd_pe_high"], ms["ddm_exit_pe"]*1.08, ms["residual_income"]*1.08, ms["scenarios"]["Bull"]["value"], 384.26]
bar_cols = [NAVY, STEEL, TEAL, SKY, PURPLE, AMBER, SLATE]

fig, ax = plt.subplots(figsize=(11.0, 6.0))
yf_pos = np.arange(len(methods))
for i in range(len(methods)):
    ax.barh(yf_pos[i], highs[i]-lows[i], left=lows[i], height=0.52, color=bar_cols[i], alpha=0.84, edgecolor=NAVY, lw=0.8)
    ax.scatter([bases[i]], [yf_pos[i]], color="white", edgecolor="black", s=55, zorder=5)
    ax.text(lows[i]-6, yf_pos[i], f"${lows[i]:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(highs[i]+6, yf_pos[i], f"${highs[i]:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(bases[i], yf_pos[i]-0.33, f"${bases[i]:.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#222222")

ax.axvline(ms["price"], color=RED, ls="--", lw=1.8, label=f"Current Price: ${ms['price']:.2f} (2026-11-27)")
ax.axvline(ms["target_rounded"], color=TEAL, ls="-", lw=2.2, label=f"12M Blended Target: ${ms['target_rounded']} (+{ms['implied_return_pct']:.1f}%, {ms['rating']})")
ax.invert_yaxis()
ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=8.8)
ax.set_xlim(230, 615)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Equity Value Per Common Share (USD)", fontsize=10, fontweight="bold", color=NAVY)
ax.set_title("Chubb Limited (NYSE: CB) — Multi-Methodology Valuation Football Field", color=NAVY, pad=12)
ax.grid(True, axis="x", alpha=0.5)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95)
manifest.append((save_fig(fig, "chart_32_valuation_football_field.png", "CB_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab), Yahoo Finance"), "[CORE] Multi-Methodology Valuation Football Field"))

# Write chart_index.txt
idx_lines = [
    "CHUBB LIMITED (NYSE: CB) — CHART INDEX & VERIFICATION MANIFEST",
    f"Report Date: 2026-11-30 | Market Close: 2026-11-27 (${ms['price']:.2f}) | Target: ${ms['target_rounded']} ({ms['rating']})",
    "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    f"Total Charts Generated: {len(manifest)} (All 300 DPI PNGs; 100% Primary SEC / Model / yfinance Sourced)",
    "=" * 96,
]
for i, (fn, desc) in enumerate(manifest, 1):
    idx_lines.append(f"{i:02d}. {fn:<46s} | {desc}")
idx_lines.append("=" * 96)
idx_lines.append("Omitted Undisclosed Charts (No-Fabrication Rule): Policyholder retention cohorts, internal sub-line pricing triangles, and private M&A deal multiples (not primary catalyst) omitted per initiating-coverage guardrails.")
(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
print(f"Generated {len(manifest)} charts + chart_index.txt successfully!")
