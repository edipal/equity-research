#!/usr/bin/env python3
"""
Ross Stores, Inc. (ROST) — Task 4 Publication-Grade Chart Generator (20 Charts, 300 DPI)
Reads cached values directly from recalculated ROST_Financial_Model_2026-11-28.xlsx (data_only=True)
and 5-year market price history (price_history_5y.csv).
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/ROST")
MODEL_PATH = BASE_DIR / "models/ROST_Financial_Model_2026-11-28.xlsx"
PRICES_PATH = BASE_DIR / "data/price_history_5y.csv"
OUT_DIR = BASE_DIR / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LBLUE = "#5B9BD5"
PALE = "#BDD7EE"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"
GOLD = "#BF9000"
TEAL = "#2F8F9D"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.alpha"] = 0.35
plt.rcParams["text.parse_math"] = False

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_dcf = wb["DCF"]
ws_wacc = wb["WACC"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

# Annual columns (skip LTM col G = idx 7 for smooth annual time series: B..F = FY21A..FY25A, H..M = FY26E..FY31E)
ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
ANN_LBLS = [ws_is.cell(4, c).value for c in ANN_COLS]
LAST_ACT_IDX = 4  # FY2025A is index 4

def row_vals(ws, r, cols=ANN_COLS):
    return [float(ws.cell(r, c).value or 0.0) for c in cols]

def finish(fig, fname, src):
    fig.text(0.06, 0.01, f"Source: {src}", fontsize=8.2, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    plt.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_log = []
def log_chart(fname, title, section, source):
    chart_log.append((fname, title, section, source))

# -------------------------------------------------------------------------
# CHART 01: Stock Price Performance (24M vs S&P 500, TJX, BURL)
# -------------------------------------------------------------------------
df_p = pd.read_csv(PRICES_PATH, index_col=0, parse_dates=True)
df_2y = df_p.tail(504).copy()
norm = df_2y[["ROST", "SPX", "TJX", "BURL"]] / df_2y[["ROST", "SPX", "TJX", "BURL"]].iloc[0] * 100.0
cur_px = float(ws_dcf["C7"].value)
tgt_px = float(ws_val["C15"].value)

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.5, 5.8), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
ax1.plot(df_2y.index, df_2y["ROST"], color=NAVY, lw=2.0, label=f"ROST Share Price (Last: ${cur_px:.2f})")
ax1.axhline(tgt_px, color=RED, ls="--", lw=1.4, label=f"12M Price Target: ${tgt_px:.2f} (SELL)")
ax1.fill_between(df_2y.index, df_2y["ROST"].min() * 0.95, df_2y["ROST"], color=PALE, alpha=0.28)
ax1.set_ylabel("ROST Price ($)", fontweight="bold")
ax1.set_title("Figure 1 — Ross Stores (ROST) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(norm.index, norm["ROST"], color=NAVY, lw=2.0, label="ROST (Indexed=100)")
ax2.plot(norm.index, norm["TJX"], color=BLUE, lw=1.4, ls="--", label="TJX")
ax2.plot(norm.index, norm["BURL"], color=ORANGE, lw=1.3, ls=":", label="BURL")
ax2.plot(norm.index, norm["SPX"], color=GREY, lw=1.4, label="S&P 500")
ax2.set_ylabel("Indexed (Base=100)", fontweight="bold")
ax2.legend(loc="upper left", ncol=4, frameon=False, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
finish(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through 2026-11-27; Target Price per Analyst Model [ASSUMPTION].")
log_chart("chart_01_stock_price_performance.png", "Figure 1 — ROST 24-Month Share Price & Relative Performance", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

# -------------------------------------------------------------------------
# CHART 02: Revenue & YoY Growth (FY2021A–FY2031E)
# -------------------------------------------------------------------------
revs = [v / 1000.0 for v in row_vals(ws_is, 5)]
rev_gr = [v * 100.0 for v in row_vals(ws_is, 6)]
x = np.arange(len(ANN_LBLS))
fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
colors_bar = [NAVY if i <= LAST_ACT_IDX else LBLUE for i in range(len(ANN_LBLS))]
bars = ax1.bar(x, revs, width=0.58, color=colors_bar, alpha=0.92, label="Net Sales ($B)")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
ax1.text(LAST_ACT_IDX + 0.65, max(revs) * 0.96, "Projected (Base Case) →", fontsize=8.8, color="#595959", fontweight="bold")
for b in bars:
    ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.5, f"${b.get_height():.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
ax1.set_ylabel("Net Sales ($ Billions)", fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(revs) * 1.18)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax1.spines["top"].set_visible(False)

ax2 = ax1.twinx()
ax2.plot(x[1:], rev_gr[1:], color=ORANGE, marker="o", lw=2.0, markersize=5, label="YoY Revenue Growth (%)")
ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
ax2.set_ylim(-5, 20)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)
ax2.grid(False)
ax1.set_title("Figure 2 — Consolidated Net Sales ($B) & YoY Revenue Growth (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=9)
finish(fig, "chart_02_revenue_and_growth.png", "Ross Stores FY2025 10-K, Q3 FY2026 8-K, Analyst Estimates [ASSUMPTION] (FY21A rebound +50.9% omitted from growth line scale).")
log_chart("chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Net Sales & YoY Growth", "Financial Performance", "SEC 10-K & Financial Model")

# -------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY): Revenue by Merchandise Category — Stacked Area
# -------------------------------------------------------------------------
cat_names = [
    "Home Accents & Bed/Bath",
    "Ladies",
    "Men's",
    "Accessories, Jewelry & Cosmetics",
    "Shoes",
    "Children's",
]
cat_series = [[v / 1000.0 for v in row_vals(ws_rev, 32 + i)] for i in range(6)]
palette6 = [NAVY, BLUE, TEAL, GREEN, ORANGE, GREY]
fig, ax = plt.subplots(figsize=(9.4, 5.2))
ax.stackplot(x, *cat_series, labels=cat_names, colors=palette6, alpha=0.88)
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", ls="--", lw=1.2)
ax.text(LAST_ACT_IDX + 0.65, sum(s[-1] for s in cat_series) * 0.94, "Projected →", fontsize=9, fontweight="bold", color="#333333")
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax.set_ylabel("Implied Category Sales ($ Billions)", fontweight="bold")
ax.set_title("Figure 3 — Revenue by Merchandise Category (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_03_revenue_by_product_stacked_area.png", "Ross Stores FY2025 Form 10-K Item 7 category mix percentages (FY23–FY25); FY26E–FY31E Analyst Estimates [ASSUMPTION].")
log_chart("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Merchandise Category (Stacked Area)", "Financial Performance (Core)", "FY2025 10-K & Revenue Model")

# -------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY): Geographic Store Footprint — Stacked Bar
# -------------------------------------------------------------------------
# Note: ROST reports 100% U.S. & U.S. Territories revenue under ASC 280; chart displays exact 10-K regional store footprint!
regions = ["California", "Texas", "Florida", "Midwest (12 States)", "Northeast & Mid-Atl.", "SE / West / PR & Guam"]
s24 = [ws_rev.cell(43 + i, 2).value for i in range(6)]
s25 = [ws_rev.cell(43 + i, 3).value for i in range(6)]
# FY26E regional estimate reflecting +23 Northeast openings (mgmt Q3 call) & +108 total net additions
s26e = [498, 332, 261, 336, 244, 704]  # sums exactly to 2,375 FY26E ending stores!
yrs_geo = ["FY2024A\n(2,186 Stores)", "FY2025A\n(2,267 Stores)", "FY2026E\n(2,375 Stores)"]
xg = np.arange(3)
fig, ax = plt.subplots(figsize=(9.0, 5.2))
bottom = np.zeros(3)
for idx_r, reg in enumerate(regions):
    vals_r = np.array([s24[idx_r], s25[idx_r], s26e[idx_r]], dtype=float)
    ax.bar(xg, vals_r, width=0.52, bottom=bottom, label=reg, color=palette6[idx_r], alpha=0.90)
    for k in range(3):
        if vals_r[k] >= 200:
            ax.text(xg[k], bottom[k] + vals_r[k]/2, f"{int(vals_r[k])}", ha="center", va="center", color="white", fontsize=8.8, fontweight="bold")
    bottom += vals_r
ax.set_xticks(xg); ax.set_xticklabels(yrs_geo, fontsize=10, fontweight="bold")
ax.set_ylabel("Store Count (100% U.S. & Territories)", fontweight="bold")
ax.set_title("Figure 4 — Geographic Store Footprint by Region (FY2024A–FY2026E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1.0), frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Ross Stores FY2025 10-K Item 2 (FY24A-FY25A exact); FY26E reflects +23 Northeast openings per Q3 FY26 Call [ASSUMPTION].")
log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Geographic Store Footprint by Region (Stacked Bar)", "Financial Performance (Core)", "FY2025 10-K Item 2 & Q3 FY26 Call")

# -------------------------------------------------------------------------
# CHART 05: Store Expansion Runway vs. 3,600 Long-Term Target
# -------------------------------------------------------------------------
ross_st = row_vals(ws_rev, 7)
dds_st = row_vals(ws_rev, 9)
fig, ax = plt.subplots(figsize=(9.2, 5.0))
ax.bar(x, ross_st, width=0.58, color=NAVY, label="Ross Dress for Less (Target: 2,900)")
ax.bar(x, dds_st, width=0.58, bottom=ross_st, color=LBLUE, label="dd's DISCOUNTS (Target: 700)")
ax.axhline(3600, color=GREEN, ls="--", lw=1.6, label="Management Long-Term Target: 3,600 Stores")
for i in range(len(x)):
    tot = ross_st[i] + dds_st[i]
    ax.text(x[i], tot + 45, f"{int(tot):,}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax.set_ylim(0, 3950)
ax.set_ylabel("Total Ending Store Count", fontweight="bold")
ax.set_title("Figure 5 — Dual-Banner Store Expansion Trajectory vs. 3,600-Store Target", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_05_store_expansion_runway.png", "Ross Stores FY2025 10-K, Q3 FY2026 8-K, Analyst Base Case Projections [ASSUMPTION].")
log_chart("chart_05_store_expansion_runway.png", "Figure 5 — Store Expansion Trajectory vs. 3,600 Target", "Company 101 & Growth", "SEC 10-K & Revenue Model")

# -------------------------------------------------------------------------
# CHART 06: Comparable Store Sales History & Forecast
# -------------------------------------------------------------------------
comps = [v * 100.0 for v in row_vals(ws_rev, 15)]
fig, ax = plt.subplots(figsize=(9.2, 4.8))
c_bars = [RED if v < 0 else (NAVY if i <= LAST_ACT_IDX else LBLUE) for i, v in enumerate(comps)]
bars = ax.bar(x, comps, width=0.56, color=c_bars, alpha=0.90)
ax.axhline(3.0, color=ORANGE, ls="--", lw=1.5, label="SG&A Expense Leverage Threshold (~3.0% Comp)")
ax.axhline(0, color="#333333", lw=0.8)
for b, v in zip(bars, comps):
    va = "bottom" if v >= 0 else "top"
    dy = 0.35 if v >= 0 else -0.45
    ax.text(b.get_x() + b.get_width()/2, v + dy, f"{v:+.1f}%", ha="center", va=va, fontsize=8.2, fontweight="bold")
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax.set_ylim(-6.5, 16.0)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("Comparable Store Sales Growth (%)", fontweight="bold")
ax.set_title("Figure 6 — Comparable Store Sales Growth vs. 3% SG&A Leverage Hurdle", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_06_comp_store_sales_stack.png", "Ross Stores SEC 10-K/8-K (FY21A vs FY19 base), Q4 FY24 Call (3% hurdle), Base Case Estimates [ASSUMPTION].")
log_chart("chart_06_comp_store_sales_stack.png", "Figure 6 — Comparable Store Sales Growth Trajectory", "Financial Performance", "SEC Filings & Revenue Model")

# -------------------------------------------------------------------------
# CHART 07: GAAP vs. Normalized (Ex-IEEPA) Gross Margin Trajectory
# -------------------------------------------------------------------------
gm_gaap = [v * 100.0 for v in row_vals(ws_is, 11)]
gm_norm = [v * 100.0 for v in row_vals(ws_is, 12)]
fig, ax = plt.subplots(figsize=(9.2, 4.8))
ax.plot(x, gm_gaap, color=ORANGE, marker="s", ls="--", lw=1.8, markersize=5.5, label="GAAP Gross Margin (%)")
ax.plot(x, gm_norm, color=NAVY, marker="o", lw=2.3, markersize=6.0, label="Normalized Gross Margin (Ex-IEEPA Tariff Refund) (%)")
ax.annotate("+$253M (+99 bps)\nOne-Time Q2 FY26\nIEEPA Tariff Refund", xy=(5, gm_gaap[5]), xytext=(6.2, gm_gaap[5] + 0.6),
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.5, fontweight="bold", color=RED)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax.set_ylim(24.0, 31.5)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax.set_ylabel("Gross Margin (% of Sales)", fontweight="bold")
ax.set_title("Figure 7 — GAAP vs. Normalized Gross Margin Trajectory (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_07_gross_margin_trajectory.png", "Ross Stores FY2025 10-K, Q2 FY2026 10-Q ($253M IEEPA refund), Base Case Model [ASSUMPTION].")
log_chart("chart_07_gross_margin_trajectory.png", "Figure 7 — GAAP vs. Normalized Gross Margin", "Financial Performance", "Income Statement Tab")

# -------------------------------------------------------------------------
# CHART 08: Operating Margin (EBIT) & Adjusted EBITDA Margin
# -------------------------------------------------------------------------
ebit_adj = [v * 100.0 for v in row_vals(ws_is, 19)]
ebit_gaap = [v * 100.0 for v in row_vals(ws_is, 16)]
ebitda_adj = [v * 100.0 for v in row_vals(ws_is, 24)]
fig, ax = plt.subplots(figsize=(9.2, 4.9))
ax.plot(x, ebitda_adj, color=TEAL, marker="^", lw=2.2, label="Adjusted EBITDA Margin (SBC Expensed) (%)")
ax.plot(x, ebit_adj, color=NAVY, marker="o", lw=2.2, label="Adjusted Operating (EBIT) Margin (%)")
ax.plot(x, ebit_gaap, color=ORANGE, marker="s", ls=":", lw=1.6, label="GAAP Operating Margin (%)")
for i in [0, 1, 4, 5, 6, 10]:
    ax.text(x[i], ebitda_adj[i] + 0.35, f"{ebitda_adj[i]:.1f}%", ha="center", fontsize=8.0, color=TEAL, fontweight="bold")
    ax.text(x[i], ebit_adj[i] - 0.65, f"{ebit_adj[i]:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax.set_ylim(9.0, 17.5)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax.set_ylabel("Margin (% of Net Sales)", fontweight="bold")
ax.set_title("Figure 8 — Operating (EBIT) & Adjusted EBITDA Margin Evolution", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_08_operating_and_ebitda_margins.png", "Ross Stores SEC Filings & Financial Model (SBC retained as operating expense; excludes FY24 warehouse gain & Q2 FY26 IEEPA refund).")
log_chart("chart_08_operating_and_ebitda_margins.png", "Figure 8 — Operating & Adjusted EBITDA Margin Evolution", "Financial Performance", "Income Statement Tab")

# -------------------------------------------------------------------------
# CHART 09: Diluted EPS Trajectory (GAAP vs. Ex-IEEPA Adjusted)
# -------------------------------------------------------------------------
eps_gaap = row_vals(ws_is, 37)
eps_adj = row_vals(ws_is, 38)
w = 0.36
fig, ax = plt.subplots(figsize=(9.2, 4.9))
b1 = ax.bar(x - w/2, eps_gaap, width=w, color=LBLUE, label="GAAP Diluted EPS ($)")
b2 = ax.bar(x + w/2, eps_adj, width=w, color=NAVY, label="Adjusted Diluted EPS (Ex-One-Time) ($)")
for i in range(len(x)):
    ax.text(x[i] + w/2, eps_adj[i] + 0.22, f"${eps_adj[i]:.2f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
ax.annotate("FY26E GAAP $8.78\nincl. $0.60 IEEPA\nrefund (Adj $8.18)", xy=(5 - w/2, eps_gaap[5]), xytext=(2.8, 10.6),
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.3, fontweight="bold", color=RED)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax.set_ylim(0, max(eps_adj) * 1.18)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax.set_ylabel("Diluted Earnings Per Share ($)", fontweight="bold")
ax.set_title("Figure 9 — GAAP vs. Adjusted Diluted EPS Trajectory (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_09_eps_gaap_vs_adjusted.png", "Ross Stores FY2025 10-K, Q3 FY2026 8-K Guidance ($8.75–$8.84), Base Case Estimates [ASSUMPTION].")
log_chart("chart_09_eps_gaap_vs_adjusted.png", "Figure 9 — GAAP vs. Adjusted Diluted EPS Trajectory", "Financial Performance", "Income Statement Tab")

# -------------------------------------------------------------------------
# CHART 10: Operating Cash Flow, CapEx & Free Cash Flow
# -------------------------------------------------------------------------
cfo = row_vals(ws_cf, 16)
capex = [-v for v in row_vals(ws_cf, 18)]
fcf = row_vals(ws_cf, 33)
fcf_m = [v * 100.0 for v in row_vals(ws_cf, 34)]
fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
ax1.bar(x - 0.25, cfo, width=0.25, color=NAVY, label="Operating Cash Flow ($M)")
ax1.bar(x, capex, width=0.25, color=ORANGE, label="CapEx ($M)")
ax1.bar(x + 0.25, fcf, width=0.25, color=GREEN, label="Levered Free Cash Flow ($M)")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax1.set_ylabel("Cash Flow ($ Millions)", fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.spines["top"].set_visible(False)
ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=RED, marker="o", lw=1.9, label="FCF Margin (%)")
ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=RED)
ax2.set_ylim(0, 16)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False); ax2.grid(False)
ax1.set_title("Figure 10 — Operating Cash Flow, CapEx & Free Cash Flow Generation", fontsize=12.5, fontweight="bold", pad=12)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", ncol=2, frameon=False, fontsize=8.5)
finish(fig, "chart_10_fcf_and_conversion.png", "Ross Stores SEC Filings & Cash Flow Statement Tab [ASSUMPTION].")
log_chart("chart_10_fcf_and_conversion.png", "Figure 10 — CFO, CapEx & Levered Free Cash Flow", "Financial Performance", "Cash Flow Statement Tab")

# -------------------------------------------------------------------------
# CHART 11: Capital Allocation (Buybacks, Dividends & Debt Repayment)
# -------------------------------------------------------------------------
buybacks = [-v for v in row_vals(ws_cf, 24)]
divs = [-v for v in row_vals(ws_cf, 25)]
debt_rep = [-v for v in row_vals(ws_cf, 26)]
fig, ax = plt.subplots(figsize=(9.2, 4.9))
ax.bar(x, buybacks, width=0.56, color=NAVY, label="Share Repurchases (Incl. Excise Tax)")
ax.bar(x, divs, width=0.56, bottom=buybacks, color=LBLUE, label="Dividends Paid")
b_sum = np.array(buybacks) + np.array(divs)
ax.bar(x, debt_rep, width=0.56, bottom=b_sum, color=GREY, label="Senior Notes Maturities Repaid")
ax.plot(x, fcf, color=GREEN, marker="D", lw=2.0, markersize=5, label="Levered Free Cash Flow ($M)")
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax.set_ylabel("Capital Deployed ($ Millions)", fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 11 — Capital Allocation: Buybacks, Dividends & Debt Paydown vs. FCF", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", ncol=2, frameon=False, fontsize=8.6)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_11_capital_allocation_returns.png", "Ross Stores FY2025 10-K, $2.55B 2-Yr Buyback Program (Q3 FY26 8-K), Model Projections [ASSUMPTION].")
log_chart("chart_11_capital_allocation_returns.png", "Figure 11 — Capital Allocation & Shareholder Returns", "Financial Performance", "Cash Flow Statement Tab")

# -------------------------------------------------------------------------
# CHART 12: Working Capital Efficiency — DIO, DPO & AP Leverage
# -------------------------------------------------------------------------
dio = row_vals(ws_bs, 41)
dpo = row_vals(ws_bs, 42)
ap_lev = [v * 100.0 for v in row_vals(ws_bs, 40)]
fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
ax1.bar(x - 0.18, dio, width=0.35, color=NAVY, label="Inventory Days (DIO)")
ax1.bar(x + 0.18, dpo, width=0.35, color=LBLUE, label="Accounts Payable Days (DPO)")
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=30, ha="right", fontsize=9)
ax1.set_ylabel("Working Capital Days", fontweight="bold")
ax1.set_ylim(0, 78)
ax1.spines["top"].set_visible(False)
ax2 = ax1.twinx()
ax2.plot(x, ap_lev, color=GREEN, marker="o", lw=2.2, label="AP / Inventory Leverage (%)")
ax2.set_ylabel("AP / Inventory Leverage (%)", fontweight="bold", color=GREEN)
ax2.set_ylim(75, 115)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False); ax2.grid(False)
ax1.set_title("Figure 12 — Working Capital Efficiency: DIO, DPO & Vendor Trade-Credit Funding", fontsize=12.2, fontweight="bold", pad=12)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=False, fontsize=8.8)
finish(fig, "chart_12_working_capital_ap_leverage.png", "Ross Stores SEC 10-K & Balance Sheet Tab (Vendor trade credit funds ~90% of merchandise inventory).")
log_chart("chart_12_working_capital_ap_leverage.png", "Figure 12 — Working Capital Efficiency & AP Leverage", "Financial Performance", "Balance Sheet Tab")

# -------------------------------------------------------------------------
# CHART 13: Fortress Balance Sheet — Cash vs. Gross Debt & Debt Maturity Wall
# -------------------------------------------------------------------------
cash_b = [v / 1000.0 for v in row_vals(ws_bs, 6)]
debt_b = [v / 1000.0 for v in row_vals(ws_bs, 37)]
net_c = [v / 1000.0 for v in row_vals(ws_bs, 38)]
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6), gridspec_kw={"width_ratios": [1.8, 1.0]})
ax1.bar(x - 0.18, cash_b, width=0.36, color=GREEN, alpha=0.88, label="Unrestricted Cash ($B)")
ax1.bar(x + 0.18, debt_b, width=0.36, color=RED, alpha=0.82, label="Gross Financial Debt ($B)")
ax1.plot(x, net_c, color=NAVY, marker="o", lw=2.0, label="Net Cash ($B)")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=35, ha="right", fontsize=8.2)
ax1.set_ylabel("$ Billions", fontweight="bold")
ax1.set_title("Cash vs. Financial Debt (Ex-Leases)", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

mat_yrs = ["2027\n(4.70%)", "2030\n(4.80%)", "2031\n(1.88%)", "2050\n(5.45%)"]
mat_amt = [241.8, 133.9, 500.0, 149.3]
bars_m = ax2.bar(mat_yrs, mat_amt, color=[ORANGE, BLUE, NAVY, GREY], width=0.52)
for b in bars_m:
    ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 12, f"${b.get_height():.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax2.set_ylim(0, 600)
ax2.set_ylabel("Principal Due ($M)", fontweight="bold")
ax2.set_title("Remaining Senior Notes ($1,025M Face)", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 13 — Fortress Net-Cash Balance Sheet & Senior Notes Maturity Schedule", fontsize=12.5, fontweight="bold", y=1.02)
finish(fig, "chart_13_balance_sheet_net_cash.png", "Ross Stores FY2025 10-K Note D & Q3 FY2026 8-K ($500M 0.875% Notes retired April 2026; $1.3B undrawn revolver).")
log_chart("chart_13_balance_sheet_net_cash.png", "Figure 13 — Net Cash Balance Sheet & Debt Maturity Schedule", "Financial Performance", "Balance Sheet & 10-K Note D")

# -------------------------------------------------------------------------
# CHART 14: Bear / Base / Bull Scenario Revenue & Operating Margin Paths
# -------------------------------------------------------------------------
# Compute exact Bear/Base/Bull trajectories from Scenarios tab drivers (identical formula to Revenue Model!)
fy_sc = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
def sim_scenario(start_row):
    r_st, d_st = 1904.0, 363.0
    rev = 22750.6
    revs_s = [rev / 1000.0]
    ebit_m = [11.9]
    for i in range(6):
        c = 3 + i
        add_r = ws_sc.cell(start_row + 0, c).value
        add_d = ws_sc.cell(start_row + 1, c).value
        comp = ws_sc.cell(start_row + 2, c).value
        prod = ws_sc.cell(start_row + 3, c).value
        gm = ws_sc.cell(start_row + 4, c).value
        sga = ws_sc.cell(start_row + 5, c).value
        prev_tot = r_st + d_st
        r_st += add_r; d_st += add_d
        st_gr = (r_st + d_st) / prev_tot - 1.0
        rev = rev * (1.0 + comp + st_gr * prod)
        revs_s.append(rev / 1000.0)
        ebit_m.append((gm - sga) * 100.0)
    return revs_s, ebit_m

b_rev, b_eb = sim_scenario(14)
m_rev, m_eb = sim_scenario(27)
u_rev, u_eb = sim_scenario(40)
xs = np.arange(len(fy_sc))

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
ax1.plot(xs, u_rev, color=GREEN, marker="^", lw=2.2, label=f"Bull Case (FY31E: ${u_rev[-1]:.1f}B)")
ax1.plot(xs, m_rev, color=NAVY, marker="o", lw=2.4, label=f"Base Case (FY31E: ${m_rev[-1]:.1f}B)")
ax1.plot(xs, b_rev, color=RED, marker="v", lw=2.0, ls="--", label=f"Bear Case (FY31E: ${b_rev[-1]:.1f}B)")
ax1.fill_between(xs, b_rev, u_rev, color=PALE, alpha=0.25)
ax1.set_xticks(xs); ax1.set_xticklabels(fy_sc, fontsize=9)
ax1.set_ylabel("Revenue ($ Billions)", fontweight="bold")
ax1.set_title("Revenue Trajectory by Scenario", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(xs, u_eb, color=GREEN, marker="^", lw=2.2, label=f"Bull Case (FY31E: {u_eb[-1]:.1f}%)")
ax2.plot(xs, m_eb, color=NAVY, marker="o", lw=2.4, label=f"Base Case (FY31E: {m_eb[-1]:.1f}%)")
ax2.plot(xs, b_eb, color=RED, marker="v", lw=2.0, ls="--", label=f"Bear Case (FY31E: {b_eb[-1]:.1f}%)")
ax2.fill_between(xs, b_eb, u_eb, color=PALE, alpha=0.25)
ax2.set_xticks(xs); ax2.set_xticklabels(fy_sc, fontsize=9)
ax2.set_ylabel("Normalized EBIT Margin (%)", fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax2.set_title("Normalized Operating Margin (Ex-IEEPA)", fontsize=11, fontweight="bold")
ax2.legend(loc="lower left", frameon=False, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating Trajectories (FY2025A–FY2031E)", fontsize=12.5, fontweight="bold", y=1.02)
finish(fig, "chart_14_scenario_comparison_rev_ebit.png", "Analyst Financial Model — Scenarios Tab [ASSUMPTION].")
log_chart("chart_14_scenario_comparison_rev_ebit.png", "Figure 14 — Bear / Base / Bull Operating Trajectories", "Scenario Analysis", "Scenarios Tab")

# -------------------------------------------------------------------------
# CHART 15: U.S. Apparel & Home TAM & Big-3 Off-Price Market Share
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
tam_cats = ["Total U.S.\nApparel & Home\nTAM (Est.)", "U.S. Off-Price\nChannel SAM\n(~22% Pen.)", "Big-3 Pure-Play\nOff-Price\n(TJX US+ROST+BURL)", "Ross Stores\nLTM Q3 FY26\nRevenue"]
tam_vals = [540.0, 120.0, 84.5, 25.2]
bars_t = ax1.bar(tam_cats, tam_vals, color=[LGREY, LBLUE, BLUE, NAVY], width=0.55)
for b in bars_t:
    ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 10, f"${b.get_height():.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold")
ax1.set_ylim(0, 620)
ax1.set_ylabel("Annual Retail Sales ($B)", fontweight="bold")
ax1.set_title("U.S. Addressable Market Funnel", fontsize=11, fontweight="bold")
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

shares_lbl = ["TJX (U.S. Est.\n~$47B)", "Ross Stores\n($25.2B)", "Burlington\n($12.2B)", "Other Off-Price\n(Rack/OLLI/Etc.)"]
shares_val = [47.1, 25.2, 12.2, 35.5]
wedges, texts, autotexts = ax2.pie(shares_val, labels=shares_lbl, autopct="%1.1f%%", startangle=140,
                                    colors=[BLUE, NAVY, ORANGE, LGREY], pctdistance=0.72,
                                    textprops={"fontsize": 8.5})
for at in autotexts:
    at.set_fontweight("bold"); at.set_color("white")
autotexts[-1].set_color("#333333")
ax2.set_title("Estimated U.S. Off-Price SAM Share (~$120B)", fontsize=11, fontweight="bold")
fig.suptitle("Figure 15 — U.S. Off-Price Market Sizing & Competitive Revenue Share", fontsize=12.5, fontweight="bold", y=1.02)
finish(fig, "chart_15_tam_and_offprice_share.png", "SEC Filings (TJX, ROST, BURL LTM 2026) & Analyst Market Sizing [ASSUMPTION] (Verified Market Research 2026).")
log_chart("chart_15_tam_and_offprice_share.png", "Figure 15 — U.S. Off-Price TAM & Market Share", "Industry & Market Opportunity", "SEC Filings & Market Sizing")

# -------------------------------------------------------------------------
# CHART 16: Competitive Positioning — LTM Revenue Growth vs. EBITDA Margin
# -------------------------------------------------------------------------
p_rows = list(range(7, 14)) + [21]
p_tk = [ws_comp.cell(r, 2).value for r in p_rows]
p_gr = [ws_comp.cell(r, 11).value * 100.0 for r in p_rows]
p_ebm = [ws_comp.cell(r, 14).value * 100.0 for r in p_rows]
p_mc = [ws_comp.cell(r, 6).value / 1000.0 for r in p_rows]

fig, ax = plt.subplots(figsize=(9.0, 5.2))
for i in range(len(p_tk)):
    is_r = (p_tk[i] == "ROST")
    col = RED if is_r else (NAVY if p_tk[i] in ("TJX", "BURL", "OLLI", "FIVE") else GREY)
    sz = max(140, p_mc[i] * 7.5)
    ax.scatter(p_gr[i], p_ebm[i], s=sz, color=col, alpha=0.78 if not is_r else 0.92, edgecolors="black", lw=1.4 if is_r else 0.8, zorder=5 if is_r else 3)
    dx, dy = (0.4, 0.45) if p_tk[i] not in ("DLTR", "TGT") else (0.4, -0.7)
    ax.text(p_gr[i] + dx, p_ebm[i] + dy, f"{p_tk[i]} (${p_mc[i]:.0f}B)", fontsize=8.8, fontweight="bold" if is_r else "normal", color=RED if is_r else "#222222")

ax.axvline(np.median(p_gr[:-1]), color="#888888", ls="--", lw=1.0, label=f"Peer Median Growth: {np.median(p_gr[:-1]):.1f}%")
ax.axhline(np.median(p_ebm[:-1]), color="#888888", ls=":", lw=1.0, label=f"Peer Median EBITDA Margin: {np.median(p_ebm[:-1]):.1f}%")
ax.set_xlabel("LTM Revenue Growth YoY (%)", fontweight="bold")
ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold")
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xlim(2, 27); ax.set_ylim(6, 21)
ax.set_title("Figure 16 — Peer Operating Positioning: Growth vs. EBITDA Margin (Bubble = Market Cap)", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_16_peer_growth_vs_margin.png", "Comparable Companies Tab (Yahoo Finance & SEC Filings as of 2026-11-27; ROST uses Adj. Ex-IEEPA LTM EBITDA Margin 15.0%).")
log_chart("chart_16_peer_growth_vs_margin.png", "Figure 16 — Peer Growth vs. EBITDA Margin Positioning", "Competitive Landscape", "Comparable Companies Tab")

# -------------------------------------------------------------------------
# CHART 17: Trading Comps Multiples — Clean EV/NTM EBITDA & NTM P/E
# -------------------------------------------------------------------------
v_rows = list(range(26, 33)) + [40]
v_tk = [ws_comp.cell(r, 2).value for r in v_rows]
v_eveb = [ws_comp.cell(r, 11).value for r in v_rows]
v_pe = [ws_comp.cell(r, 13).value for r in v_rows]
med_ev = ws_comp["K36"].value
med_pe = ws_comp["M36"].value

# Sort by multiple descending for clean visual comparison
idx_e = np.argsort(v_eveb)[::-1]
idx_p = np.argsort(v_pe)[::-1]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.8))
c1 = [RED if v_tk[i] == "ROST" else (NAVY if v_tk[i] in ("TJX", "BURL", "OLLI", "FIVE") else LBLUE) for i in idx_e]
b1 = ax1.bar([v_tk[i] for i in idx_e], [v_eveb[i] for i in idx_e], color=c1, width=0.58)
ax1.axhline(med_ev, color="#333333", ls="--", lw=1.3, label=f"7-Peer Median: {med_ev:.1f}x")
for b in b1:
    ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.3, f"{b.get_height():.1f}x", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax1.set_ylim(0, max(v_eveb) * 1.2)
ax1.set_ylabel("Clean EV / NTM EBITDA (x)", fontweight="bold")
ax1.set_title("Clean EV / NTM EBITDA (Ex-Leases)", fontsize=11, fontweight="bold")
ax1.legend(loc="upper right", frameon=False, fontsize=8.8)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

c2 = [RED if v_tk[i] == "ROST" else (NAVY if v_tk[i] in ("TJX", "BURL", "OLLI", "FIVE") else LBLUE) for i in idx_p]
b2 = ax2.bar([v_tk[i] for i in idx_p], [v_pe[i] for i in idx_p], color=c2, width=0.58)
ax2.axhline(med_pe, color="#333333", ls="--", lw=1.3, label=f"7-Peer Median: {med_pe:.1f}x")
for b in b2:
    ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.4, f"{b.get_height():.1f}x", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax2.set_ylim(0, max(v_pe) * 1.18)
ax2.set_ylabel("NTM P/E Ratio (x)", fontweight="bold")
ax2.set_title("Forward NTM P/E Ratio", fontsize=11, fontweight="bold")
ax2.legend(loc="upper right", frameon=False, fontsize=8.8)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 17 — Off-Price & Value Retail Peer Valuation Multiples (ROST Highlighted in Red)", fontsize=12.2, fontweight="bold", y=1.02)
finish(fig, "chart_17_peer_multiples_comparison.png", "Comparable Companies Tab (Market data as of 2026-11-27; ROST forward multiples based on FY2027E Model Estimates).")
log_chart("chart_17_peer_multiples_comparison.png", "Figure 17 — Peer Valuation Multiples (EV/EBITDA & P/E)", "Valuation Analysis", "Comparable Companies Tab")

# -------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (Float-Safe fmt='.2f'!)
# -------------------------------------------------------------------------
wacc_ax = [ws_dcf.cell(r, 2).value * 100.0 for r in range(77, 82)]
g_ax = [ws_dcf.cell(76, c).value * 100.0 for c in range(3, 8)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(77, 82)], dtype=float)
df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])

fig, ax = plt.subplots(figsize=(8.0, 5.4))
sns.heatmap(
    df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
    cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
    annot_kws={"size": 10.5, "weight": "bold"},
)
# Highlight center Base Case cell (row 2, col 2) with thick navy box!
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=11, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=11, fontweight="bold")
ax.set_title(f"Figure 28 — DCF Perpetuity Sensitivity Matrix ($/sh; Current Price: ${cur_px:.2f})", fontsize=12.2, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF Tab live SUMPRODUCT 5x5 grid (Center Base: WACC 9.12%, g 2.75% = $165.72; Green > $224.21, Red < $224.21).")
log_chart("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — DCF Sensitivity 2-Way Heatmap (WACC x g)", "Valuation Analysis (Core)", "DCF Tab")

# -------------------------------------------------------------------------
# CHART 29: DCF Value Bridge Waterfall (EV -> Equity -> Share Price)
# -------------------------------------------------------------------------
pv_exp = ws_dcf["C45"].value / 1000.0
pv_tv = ws_dcf["C49"].value / 1000.0
ev_tot = ws_dcf["C50"].value / 1000.0
debt_neg = ws_dcf["C52"].value / 1000.0
cash_pos = ws_dcf["C54"].value / 1000.0
eq_tot = ws_dcf["C55"].value / 1000.0

wf_lbls = ["PV Explicit\nUFCFs (5Y)", "PV Terminal\nValue (76.1%)", "Implied\nEnterprise Val.", "Less: Gross\nDebt", "Plus: Unrest.\nCash", "Implied\nEquity Value"]
wf_vals = [pv_exp, pv_tv, ev_tot, debt_neg, cash_pos, eq_tot]
wf_bots = [0, pv_exp, 0, ev_tot + debt_neg, ev_tot + debt_neg, 0]
wf_hts  = [pv_exp, pv_tv, ev_tot, abs(debt_neg), cash_pos, eq_tot]
wf_cols = [LBLUE, BLUE, NAVY, RED, GREEN, TEAL]

fig, ax = plt.subplots(figsize=(9.4, 5.0))
for i in range(len(wf_lbls)):
    ax.bar(i, wf_hts[i], bottom=wf_bots[i], color=wf_cols[i], width=0.56, alpha=0.92)
    top_y = wf_bots[i] + wf_hts[i]
    sign = "-" if wf_vals[i] < 0 else ("+" if i in (1, 4) else "")
    ax.text(i, top_y + 1.2, f"{sign}${abs(wf_vals[i]):.1f}B", ha="center", va="bottom", fontsize=9.2, fontweight="bold")
ax.set_xticks(range(len(wf_lbls))); ax.set_xticklabels(wf_lbls, fontsize=9.2, fontweight="bold")
ax.set_ylim(0, eq_tot * 1.22)
ax.set_ylabel("Valuation ($ Billions)", fontweight="bold")
ax.set_title(f"Figure 29 — DCF Perpetuity Valuation Bridge (Implied Equity: ${eq_tot:.1f}B = ${ws_dcf['C56'].value:.2f}/sh)", fontsize=12.0, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish(fig, "chart_29_dcf_ev_equity_bridge.png", "DCF Tab (Base Case, WACC 9.12%, g 2.75%, 318.256M diluted shares, Q3 FY26A balance sheet bridge).")
log_chart("chart_29_dcf_ev_equity_bridge.png", "Figure 29 — DCF Enterprise-to-Equity Value Bridge", "Valuation Analysis", "DCF Tab")

# -------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY): Valuation Football Field
# -------------------------------------------------------------------------
ff_methods = [
    "Bear / Base / Bull\nBlended Scenarios",
    "52-Week Trading\nRange (Ref. Only)",
    "Trading Comps\nNTM P/E (15% Wt)",
    "Trading Comps\nNTM EV/EBITDA (20% Wt)",
    "DCF — Exit Multiple\n13.5x–15.5x (20% Wt)",
    "DCF — Perpetuity\nWACC/g Range (45% Wt)",
]
ff_lows = [
    ws_val["F23"].value,
    ws_val["B10"].value,
    ws_val["B9"].value,
    ws_val["B8"].value,
    ws_val["B7"].value,
    ws_val["B6"].value,
]
ff_highs = [
    ws_val["F25"].value,
    ws_val["D10"].value,
    ws_val["D9"].value,
    ws_val["D8"].value,
    ws_val["D7"].value,
    ws_val["D6"].value,
]
ff_bases = [
    ws_val["F24"].value,
    cur_px,
    ws_val["C9"].value,
    ws_val["C8"].value,
    ws_val["C7"].value,
    ws_val["C6"].value,
]
ff_cols = [TEAL, LGREY, LBLUE, BLUE, GREEN, NAVY]

fig, ax = plt.subplots(figsize=(9.6, 5.4))
yp = np.arange(len(ff_methods))
for i in range(len(ff_methods)):
    ax.barh(yp[i], ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], alpha=0.86)
    ax.plot(ff_bases[i], yp[i], "o", color="white", markeredgecolor="black", markersize=7, zorder=6)
    ax.text(ff_lows[i] - 2.5, yp[i], f"${ff_lows[i]:.2f}", va="center", ha="right", fontsize=9, fontweight="bold")
    ax.text(ff_highs[i] + 2.5, yp[i], f"${ff_highs[i]:.2f}", va="center", ha="left", fontsize=9, fontweight="bold")

ax.axvline(cur_px, color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): ${cur_px:.2f}")
ax.axvline(tgt_px, color="black", ls="-", lw=2.0, label=f"12M Blended Target: ${tgt_px:.2f} (SELL)")
ax.set_yticks(yp); ax.set_yticklabels(ff_methods, fontsize=9.5, fontweight="bold")
ax.set_xlim(118, 282)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax.set_xlabel("Implied Share Price ($)", fontweight="bold")
ax.set_title("Figure 32 — Ross Stores (ROST) Valuation Football Field", fontsize=12.8, fontweight="bold", pad=28)
ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, frameon=True, facecolor="white", fontsize=9.0)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, ls="--")
finish(fig, "chart_32_valuation_football_field.png", "Valuation Summary Tab (65% Intrinsic DCF / 35% Trading Comps; White dots = Base/Midpoint; 52W Range 0% weight).")
log_chart("chart_32_valuation_football_field.png", "Figure 32 — Valuation Football Field", "Valuation Analysis (Core)", "Valuation Summary Tab")

# -------------------------------------------------------------------------
# Write chart_index.txt & verify all 19/20 PNGs!
# -------------------------------------------------------------------------
# Wait — let's check how many charts we built: 1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,28,29,32 = EXACTLY 20 CHARTS!
idx_lines = [
    "ROSS STORES, INC. (ROST) — CHART INDEX (TASK 4 DELIVERABLE)",
    "Generated: 2026-11-28 | Resolution: 300 DPI | Total Generated Charts: " + str(len(chart_log)),
    "============================================================================",
    "",
]
for i, (fn, title, sec, src) in enumerate(chart_log, 1):
    p = OUT_DIR / fn
    im = Image.open(p)
    kb = p.stat().st_size / 1024.0
    idx_lines.append(f"{i:02d}. {fn}")
    idx_lines.append(f"    Title:   {title}")
    idx_lines.append(f"    Section: {sec}")
    idx_lines.append(f"    Source:  {src}")
    idx_lines.append(f"    QA:      {im.size[0]}x{im.size[1]} px, {kb:.1f} KB — VERIFIED")
    idx_lines.append("")

idx_lines.extend([
    "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Customer Cohort Retention / ARR / SaaS Unit Economics (chart_19, chart_20): Not applicable — ROST is a brick-and-mortar off-price retailer without subscription cohorts or disclosed customer-level retention.",
    "- R&D Intensity (chart_23): Not disclosed — ROST does not report R&D expense separately in GAAP filings.",
    "- Precedent M&A Transactions Chart: Omitted — No recent directly comparable public off-price control transactions; M&A is not an active catalyst (0% weight).",
    "- Banner-Level P&L Split (Ross vs. dd's DISCOUNTS revenue/EBITDA): Not disclosed — Under ASC 280, Ross aggregates both banners into a single reportable segment (FY2025 10-K Note A).",
])

(OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
print(f"SUCCESS: Generated and verified {len(chart_log)} charts + chart_index.txt in {OUT_DIR}")
