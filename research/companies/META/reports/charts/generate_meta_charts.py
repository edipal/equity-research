#!/usr/bin/env python3
"""
Meta Platforms, Inc. (NASDAQ: META) — Task 4 Publication-Grade Chart Generator
Generates 18 300-DPI PNG charts + chart_index.txt directly from recalculated
META_Financial_Model_2026-11-28.xlsx (data_only=True) and Yahoo Finance market data.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

MODEL_PATH = Path("research/companies/META/models/META_Financial_Model_2026-11-28.xlsx")
DATA_DIR   = Path("research/companies/META/data")
OUT_DIR    = Path("research/companies/META/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY   = "#1F4E79"
BLUE   = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN  = "#70AD47"
ORANGE = "#ED7D31"
RED    = "#C00000"
GREY   = "#7F7F7F"
DARK   = "#262626"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
})

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

YEARS = [ws_rev.cell(4, c).value for c in range(2, 12)]
X = np.arange(len(YEARS))
PROJ_SPLIT = 3.5  # Between FY2025A (idx 3) and FY2026E (idx 4)


def row_vals(ws, row, start_c=2, end_c=11, scale=1.0):
    return np.array([float(ws.cell(row, c).value or 0.0) / scale for c in range(start_c, end_c + 1)])


def finish(fig, fname, src_text):
    fig.text(0.06, 0.01, f"Source: {src_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


charts_meta = []

# ---------------------------------------------------------------------------
# Chart 01: 24-Month Stock Price Performance vs S&P 500 + Target Price
# ---------------------------------------------------------------------------
meta_h = pd.read_csv(DATA_DIR / "META_history_2y.csv", parse_dates=["Date"])
spx_h  = pd.read_csv(DATA_DIR / "GSPC_history_2y.csv", parse_dates=["Date"])
meta_h["Date"] = pd.to_datetime(meta_h["Date"], utc=True).dt.tz_localize(None)
spx_h["Date"]  = pd.to_datetime(spx_h["Date"], utc=True).dt.tz_localize(None)
m = pd.merge(meta_h[["Date", "Close"]], spx_h[["Date", "Close"]], on="Date", suffixes=("_META", "_SPX"))
m["SPX_rebased"] = m["Close_SPX"] / m["Close_SPX"].iloc[0] * m["Close_META"].iloc[0]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(m["Date"], m["Close_META"], color=NAVY, lw=2.0, label="META Share Price ($)")
ax.plot(m["Date"], m["SPX_rebased"], color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to META Start)")
curr_px = float(ws_wacc["B6"].value)
tgt_px  = float(ws_val["B16"].value)
ax.axhline(tgt_px, color=GREEN, lw=1.6, ls=":", label=f"12M Target Price: ${tgt_px:.0f} (HOLD)")
ax.scatter([m["Date"].iloc[-1]], [curr_px], color=RED, zorder=5, s=40)
ax.annotate(f"Current: ${curr_px:.2f}\n(2026-11-27)", xy=(m["Date"].iloc[-1], curr_px),
            xytext=(-110, -28), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED,
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
ax.set_title("Figure 1 — META 24-Month Stock Performance vs. S&P 500 & 12M Target Price", fontsize=12.5, fontweight="bold", pad=12)
ax.set_ylabel("Price ($ / Share)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily close data through 2026-11-27; Analyst Model Valuation Summary.")
charts_meta.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "Yahoo Finance 2Y history (2026-11-27) & Valuation Summary"))

# ---------------------------------------------------------------------------
# Chart 02: Consolidated Revenue ($B) & YoY Growth (%)
# ---------------------------------------------------------------------------
rev_b = row_vals(ws_is, 5, scale=1000.0)
rev_g = np.array([np.nan] + [float(ws_is.cell(6, c).value or 0.0) * 100.0 for c in range(3, 12)])

fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
bar_colors = [NAVY]*4 + [BLUE]*6
bars = ax1.bar(X, rev_b, width=0.60, color=bar_colors, alpha=0.9, label="Consolidated Revenue ($B)")
for i, v in enumerate(rev_b):
    ax1.text(i, v + 6, f"${v:.0f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK)
ax1.axvline(PROJ_SPLIT, color="#595959", ls="--", lw=1.1)
ax1.text(PROJ_SPLIT + 0.12, max(rev_b)*1.04, "Projected (E) ->", fontsize=8.5, color="#595959")
ax1.set_xticks(X)
ax1.set_xticklabels(YEARS, rotation=28, ha="right")
ax1.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev_b)*1.16)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))

ax2 = ax1.twinx()
ax2.plot(X[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, ms=5.5, label="YoY Revenue Growth (%)")
for i in range(1, len(YEARS)):
    ax2.text(i, rev_g[i] + 1.4, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8.0, color=ORANGE, fontweight="bold")
ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, max(rev_g[1:]) + 10)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
finish(fig, "chart_02_revenue_and_growth.png", "FY2024–FY2025 Form 10-K, Q3 2026 Form 10-Q, Analyst Estimates [ASSUMPTION].")
charts_meta.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Income Statement tab (FY2022A–FY2031E)"))

# ---------------------------------------------------------------------------
# Chart 03 (CORE PRIORITY): Revenue by Segment / Stream (Stacked Area)
# ---------------------------------------------------------------------------
foa_ad  = row_vals(ws_rev, 6, scale=1000.0)
foa_oth = row_vals(ws_rev, 8, scale=1000.0)
rl_rev  = row_vals(ws_rev, 12, scale=1000.0)

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.stackplot(X, foa_ad, foa_oth, rl_rev,
             labels=["FoA — Advertising", "FoA — Other (WhatsApp Business & Verified)", "Reality Labs (AI Glasses & Quest)"],
             colors=[NAVY, GREEN, ORANGE], alpha=0.88)
ax.axvline(PROJ_SPLIT, color="#404040", ls="--", lw=1.2)
ax.text(PROJ_SPLIT + 0.12, max(rev_b)*0.96, "Projected (E) ->", fontsize=8.5, color="#404040")
ax.set_xticks(X)
ax.set_xticklabels(YEARS, rotation=28, ha="right")
ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Figure 3 — Revenue by Reportable Segment & Stream (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION].")
charts_meta.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Core Priority)", "Revenue Model tab (ASC 280 segments)"))

# ---------------------------------------------------------------------------
# Chart 04 (CORE PRIORITY): Revenue by User Geography (Stacked Bar)
# ---------------------------------------------------------------------------
geo_usc = row_vals(ws_rev, 19, scale=1000.0)
geo_eur = row_vals(ws_rev, 20, scale=1000.0)
geo_apc = row_vals(ws_rev, 21, scale=1000.0)
geo_row = row_vals(ws_rev, 22, scale=1000.0)

fig, ax = plt.subplots(figsize=(9.0, 5.0))
w = 0.62
ax.bar(X, geo_usc, w, label="United States & Canada", color=NAVY)
ax.bar(X, geo_apc, w, bottom=geo_usc, label="Asia-Pacific", color=BLUE)
ax.bar(X, geo_eur, w, bottom=geo_usc+geo_apc, label="Europe", color=LTBLUE)
ax.bar(X, geo_row, w, bottom=geo_usc+geo_apc+geo_eur, label="Rest of World", color=GREEN)
ax.axvline(PROJ_SPLIT, color="#404040", ls="--", lw=1.1)
ax.text(PROJ_SPLIT + 0.12, max(rev_b)*1.02, "Projected (E) ->", fontsize=8.5, color="#404040")
ax.set_xticks(X)
ax.set_xticklabels(YEARS, rotation=28, ha="right")
ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(0, max(rev_b)*1.12)
ax.set_title("Figure 4 — Revenue by User Geography (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5, ncol=2)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION].")
charts_meta.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (Core Priority)", "Revenue Model tab (4 disclosed regions)"))

# ---------------------------------------------------------------------------
# Chart 05: FoA Operating Income vs Reality Labs Operating Loss ($B)
# ---------------------------------------------------------------------------
foa_ebit = row_vals(ws_is, 42, scale=1000.0)
rl_ebit  = row_vals(ws_is, 44, scale=1000.0)
tot_ebit = row_vals(ws_is, 18, scale=1000.0)

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(X, foa_ebit, width=0.58, color=NAVY, label="Family of Apps Operating Income ($B)")
ax.bar(X, rl_ebit, width=0.58, color=RED, alpha=0.85, label="Reality Labs Operating Loss ($B)")
ax.plot(X, tot_ebit, color=GREEN, marker="D", lw=2.2, ms=5.5, label="Consolidated GAAP EBIT ($B)")
ax.axhline(0, color=DARK, lw=0.9)
ax.axvline(PROJ_SPLIT, color="#595959", ls="--", lw=1.0)
for i in range(len(YEARS)):
    ax.text(i, foa_ebit[i] + 3, f"${foa_ebit[i]:.0f}B", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.text(i, rl_ebit[i] - 3, f"-${abs(rl_ebit[i]):.1f}B", ha="center", va="top", fontsize=7.5, color=RED)
ax.set_xticks(X)
ax.set_xticklabels(YEARS, rotation=28, ha="right")
ax.set_ylabel("Operating Income / (Loss) ($ Billions)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(-32, max(foa_ebit)*1.16)
ax.set_title("Figure 5 — Segment Profitability: Family of Apps Cash Cow vs. Reality Labs Drag", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_05_foa_vs_reality_labs_ebit.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].")
charts_meta.append(("chart_05_foa_vs_reality_labs_ebit.png", "Company 101 / Segment Economics", "Income Statement segment memo"))

# ---------------------------------------------------------------------------
# Chart 06: Family DAP (Billions) & Annual ARPP ($)
# ---------------------------------------------------------------------------
dap  = row_vals(ws_rev, 31)
arpp = row_vals(ws_rev, 32)

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
ax1.bar(X, dap, width=0.55, color=LTBLUE, alpha=0.85, label="Family Daily Active People — DAP (B)")
for i, v in enumerate(dap):
    ax1.text(i, v + 0.08, f"{v:.2f}B", ha="center", va="bottom", fontsize=8.0, color=NAVY, fontweight="bold")
ax1.set_xticks(X)
ax1.set_xticklabels(YEARS, rotation=28, ha="right")
ax1.set_ylabel("Daily Active People (Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 4.8)
ax1.axvline(PROJ_SPLIT, color="#595959", ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.plot(X, arpp, color=ORANGE, marker="o", lw=2.4, ms=5.5, label="Annual FoA Revenue per DAP — ARPP ($)")
for i, v in enumerate(arpp):
    ax2.text(i, v + 2.8, f"${v:.0f}", ha="center", va="bottom", fontsize=8.0, color=ORANGE, fontweight="bold")
ax2.set_ylabel("Annual FoA ARPP ($)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, max(arpp)*1.18)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.grid(False)
ax1.set_title("Figure 6 — Global Scale & Monetization: Family DAP (B) vs. Annual ARPP ($)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
finish(fig, "chart_06_dap_and_arpp_trajectory.png", "FY2024–FY2025 10-K, Q3 2026 10-Q (Sep 2026 DAP 3.64B), Revenue Model [ASSUMPTION].")
charts_meta.append(("chart_06_dap_and_arpp_trajectory.png", "Company 101 / Monetization KPIs", "Revenue Model tab KPIs"))

# ---------------------------------------------------------------------------
# Chart 07: Ad Impressions YoY % vs Average Price per Ad YoY %
# ---------------------------------------------------------------------------
impr = row_vals(ws_rev, 33) * 100.0
pxad = row_vals(ws_rev, 34) * 100.0

fig, ax = plt.subplots(figsize=(9.0, 4.8))
w = 0.36
ax.bar(X - w/2, impr, w, color=NAVY, label="Ad Impressions Delivered (YoY %)")
ax.bar(X + w/2, pxad, w, color=ORANGE, label="Average Price per Ad (YoY %)")
ax.axhline(0, color=DARK, lw=0.9)
ax.axvline(PROJ_SPLIT, color="#595959", ls="--", lw=1.0)
for i in range(len(YEARS)):
    ax.text(i - w/2, impr[i] + 0.8, f"{impr[i]:.0f}%", ha="center", va="bottom", fontsize=7.5, color=NAVY)
    va = "bottom" if pxad[i] >= 0 else "top"
    dy = 0.8 if pxad[i] >= 0 else -1.0
    ax.text(i + w/2, pxad[i] + dy, f"{pxad[i]:.0f}%", ha="center", va=va, fontsize=7.5, color=ORANGE, fontweight="bold")
ax.set_xticks(X)
ax.set_xticklabels(YEARS, rotation=28, ha="right")
ax.set_ylabel("Year-over-Year Change (%)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(-22, 34)
ax.set_title("Figure 7 — Advertising Volume vs. Pricing Pivot: Impressions vs. Average Price per Ad", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_07_ad_impressions_vs_price_per_ad.png", "FY2024–FY2025 10-K, Q3 2026 10-Q (Q3 Impr +10%, Price +14%), Analyst Estimates [ASSUMPTION].")
charts_meta.append(("chart_07_ad_impressions_vs_price_per_ad.png", "Company 101 / Ad Pricing Power", "Revenue Model tab KPIs"))

# ---------------------------------------------------------------------------
# Chart 08: Margin Evolution (Gross, GAAP EBIT, GAAP EBITDA)
# ---------------------------------------------------------------------------
gm   = row_vals(ws_is, 10) * 100.0
ebm  = row_vals(ws_is, 19) * 100.0
ebdm = row_vals(ws_is, 22) * 100.0

fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(X, gm,   color=NAVY,  marker="o", lw=2.3, label="Gross Margin (%)")
ax.plot(X, ebdm, color=GREEN, marker="s", lw=2.3, label="GAAP EBITDA Margin (%)")
ax.plot(X, ebm,  color=ORANGE,marker="D", lw=2.3, label="GAAP EBIT Margin (%) — SBC Expensed")
ax.axvline(PROJ_SPLIT, color="#595959", ls="--", lw=1.0)
for i in range(len(YEARS)):
    ax.text(i, gm[i] + 1.5, f"{gm[i]:.1f}%", ha="center", fontsize=7.6, color=NAVY)
    ax.text(i, ebm[i] - 3.6, f"{ebm[i]:.1f}%", ha="center", fontsize=7.6, color=ORANGE, fontweight="bold")
ax.annotate("Q3 2026 $9.89B AG\nCharge + D&A Ramp", xy=(4, ebm[4]), xytext=(3.1, 14),
            fontsize=8.0, color=RED, fontweight="bold", arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
ax.set_xticks(X)
ax.set_xticklabels(YEARS, rotation=28, ha="right")
ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(10, 92)
ax.set_title("Figure 8 — Profitability Trajectory: Gross, GAAP EBITDA & GAAP EBIT Margins", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_08_gross_and_ebit_margin_trajectory.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].")
charts_meta.append(("chart_08_gross_and_ebit_margin_trajectory.png", "Financial Performance / Margins", "Income Statement tab"))

# ---------------------------------------------------------------------------
# Chart 09: Operating Expense & SBC Intensity (% of Revenue)
# ---------------------------------------------------------------------------
rd_p  = row_vals(ws_is, 12) * 100.0
sm_p  = row_vals(ws_is, 14) * 100.0
ga_p  = row_vals(ws_is, 16) * 100.0
sbc_p = row_vals(ws_is, 24) * 100.0

fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(X, rd_p,  color=NAVY,   marker="o", lw=2.2, label="R&D (% of Revenue)")
ax.plot(X, ga_p,  color=RED,    marker="^", lw=2.0, label="G&A (% of Revenue — 2026E incl. $9.89B AG Charge)")
ax.plot(X, sbc_p, color=ORANGE, marker="s", lw=2.0, ls="--", label="Stock-Based Compensation (% of Revenue, Memo)")
ax.plot(X, sm_p,  color=GREEN,  marker="d", lw=2.0, label="Marketing & Sales (% of Revenue)")
ax.axvline(PROJ_SPLIT, color="#595959", ls="--", lw=1.0)
ax.set_xticks(X)
ax.set_xticklabels(YEARS, rotation=28, ha="right")
ax.set_ylabel("% of Consolidated Revenue", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(0, 38)
ax.set_title("Figure 9 — Operating Cost Discipline & Stock-Based Compensation Intensity", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_09_opex_and_sbc_intensity.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].")
charts_meta.append(("chart_09_opex_and_sbc_intensity.png", "Financial Performance / OpEx", "Income Statement tab"))

# ---------------------------------------------------------------------------
# Chart 10: AI CapEx Surge vs. D&A & Levered Free Cash Flow ($B)
# ---------------------------------------------------------------------------
capex_b = -row_vals(ws_cf, 15, scale=1000.0)
da_b    = row_vals(ws_is, 20, scale=1000.0)
fcf_b   = row_vals(ws_cf, 35, scale=1000.0)

fig, ax = plt.subplots(figsize=(9.2, 5.2))
w = 0.28
ax.bar(X - w, capex_b, w, color=RED, alpha=0.85, label="Capital Expenditures — PP&E ($B)")
ax.bar(X,     da_b,    w, color=LTBLUE, label="Depreciation & Amortization ($B)")
ax.bar(X + w, fcf_b,   w, color=GREEN, label="Levered Free Cash Flow ($B)")
ax.axhline(0, color=DARK, lw=0.9)
ax.axvline(PROJ_SPLIT, color="#595959", ls="--", lw=1.0)
for i in range(len(YEARS)):
    ax.text(i - w, capex_b[i] + 3, f"${capex_b[i]:.0f}B", ha="center", va="bottom", fontsize=7.2, color=RED, fontweight="bold")
    y_f = fcf_b[i] + 3 if fcf_b[i] >= 0 else fcf_b[i] - 4
    va_f = "bottom" if fcf_b[i] >= 0 else "top"
    ax.text(i + w, y_f, f"${fcf_b[i]:.0f}B", ha="center", va=va_f, fontsize=7.2, color=GREEN if fcf_b[i]>=0 else RED, fontweight="bold")
ax.set_xticks(X)
ax.set_xticklabels(YEARS, rotation=28, ha="right")
ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(-18, max(max(capex_b), max(fcf_b))*1.18)
ax.set_title("Figure 10 — The AI Investment Cycle: CapEx Surge, D&A Wave & Free Cash Flow Inflection", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_10_ai_capex_vs_da_and_fcf.png", "FY2024–FY2025 10-K, Q3 2026 10-Q ($135B–$145B FY26E CapEx guide), Cash Flow tab [ASSUMPTION].")
charts_meta.append(("chart_10_ai_capex_vs_da_and_fcf.png", "Financial Performance / Cash Flow", "Cash Flow Statement & Income Statement tabs"))

# ---------------------------------------------------------------------------
# Chart 11: Balance Sheet Liquidity vs. Gross Debt & Preferred Stock ($B)
# ---------------------------------------------------------------------------
cash_mkt = row_vals(ws_bs, 38, scale=1000.0)
g_debt   = row_vals(ws_bs, 39, scale=1000.0)
pref_b   = row_vals(ws_bs, 30, scale=1000.0)

fig, ax = plt.subplots(figsize=(9.0, 4.8))
w = 0.36
ax.bar(X - w/2, cash_mkt, w, color=NAVY, label="Cash & Marketable Securities ($B)")
ax.bar(X + w/2, g_debt,   w, color=RED, alpha=0.85, label="Total Gross Debt ($B)")
ax.bar(X + w/2, pref_b,   w, bottom=g_debt, color=ORANGE, label="6.50% Mandatory Conv. Preferred ($B)")
ax.axvline(PROJ_SPLIT, color="#595959", ls="--", lw=1.0)
ax.annotate("Oct–Nov 2026 Capital Blitz:\n+$24.9B Notes + $12.5B Pref", xy=(4 + w/2, g_debt[4]+pref_b[4]),
            xytext=(1.6, 220), fontsize=8.0, color=RED, fontweight="bold",
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
ax.set_xticks(X)
ax.set_xticklabels(YEARS, rotation=28, ha="right")
ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Figure 11 — Balance Sheet Evolution: Liquidity vs. Pro Forma Gross Debt & Preferred Stock", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_11_balance_sheet_capital_structure.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Oct–Nov 2026 Forms 8-K, Balance Sheet tab [ASSUMPTION].")
charts_meta.append(("chart_11_balance_sheet_capital_structure.png", "Financial Performance / Balance Sheet", "Balance Sheet tab"))

# ---------------------------------------------------------------------------
# Chart 12: Bear / Base / Bull Scenario Comparison (FY2031E Rev, EBIT & Target)
# ---------------------------------------------------------------------------
scen_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
scen_rev31 = [370.1, 472.7, 557.1]
scen_ebit31= [103.6, 190.5, 256.8]
scen_px    = [422.43, 687.98, 890.83]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
sx = np.arange(3)
ax1.bar(sx - 0.18, scen_rev31, 0.34, color=NAVY, label="FY2031E Revenue ($B)")
ax1.bar(sx + 0.18, scen_ebit31, 0.34, color=GREEN, label="FY2031E GAAP EBIT ($B)")
for i in range(3):
    ax1.text(i - 0.18, scen_rev31[i] + 10, f"${scen_rev31[i]:.0f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.text(i + 0.18, scen_ebit31[i] + 10, f"${scen_ebit31[i]:.0f}B", ha="center", fontsize=8.2, fontweight="bold", color=GREEN)
ax1.set_xticks(sx)
ax1.set_xticklabels(scen_names)
ax1.set_ylabel("$ Billions", fontsize=10, fontweight="bold")
ax1.set_ylim(0, 640)
ax1.set_title("FY2031E Revenue & EBIT by Scenario", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.2)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

c_scen = [RED, BLUE, GREEN]
ax2.bar(sx, scen_px, 0.50, color=c_scen, alpha=0.88)
ax2.axhline(curr_px, color=DARK, ls="--", lw=1.4, label=f"Current: ${curr_px:.2f}")
for i, v in enumerate(scen_px):
    ret = (v / curr_px - 1) * 100
    ax2.text(i, v + 18, f"${v:.0f}\n({ret:+.0f}%)", ha="center", fontsize=8.5, fontweight="bold", color=c_scen[i])
ax2.set_xticks(sx)
ax2.set_xticklabels(scen_names)
ax2.set_ylabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
ax2.set_ylim(0, 1060)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.set_title("Blended Target Price by Scenario", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.2)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 12 — Bear / Base / Bull Scenario Analysis & Implied Equity Values", fontsize=12.5, fontweight="bold", y=1.01)
finish(fig, "chart_12_scenario_revenue_and_ebit.png", "Scenarios & Valuation Summary tabs [ASSUMPTION]; Current price 2026-11-27.")
charts_meta.append(("chart_12_scenario_revenue_and_ebit.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

# ---------------------------------------------------------------------------
# Chart 13: Peer Trading Multiples Comparison (EV/EBITDA & Forward P/E)
# ---------------------------------------------------------------------------
peer_rows = list(range(5, 13)) + [21]
p_tks, p_evebitda, p_fpe, p_evrev, p_rgr, p_ebm, p_mc = [], [], [], [], [], [], []
for r in peer_rows:
    p_tks.append(ws_comp.cell(r, 2).value)
    v_eb = ws_comp.cell(r, 13).value
    p_evebitda.append(float(v_eb) if isinstance(v_eb, (int, float)) else np.nan)
    p_fpe.append(float(ws_comp.cell(r, 14).value))
    p_evrev.append(float(ws_comp.cell(r, 12).value))
    p_rgr.append(float(ws_comp.cell(r, 10).value) * 100.0)
    p_ebm.append(float(ws_comp.cell(r, 11).value) * 100.0)
    p_mc.append(float(ws_comp.cell(r, 4).value))

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))
# Panel 1: EV/EBITDA (exclude NM rows)
valid_eb = [(tk, val) for tk, val in zip(p_tks, p_evebitda) if not np.isnan(val)]
valid_eb.sort(key=lambda x: x[1])
y1 = np.arange(len(valid_eb))
c1 = [ORANGE if tk == "META" else NAVY for tk, _ in valid_eb]
ax1.barh(y1, [v for _, v in valid_eb], color=c1, height=0.58)
med_eb = float(ws_comp["M19"].value)
ax1.axvline(med_eb, color=RED, ls="--", lw=1.4, label=f"Mega-Cap Median: {med_eb:.1f}x")
for i, (_, v) in enumerate(valid_eb):
    ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
ax1.set_yticks(y1)
ax1.set_yticklabels([tk for tk, _ in valid_eb], fontweight="bold")
ax1.set_xlim(0, 36)
ax1.set_xlabel("EV / EBITDA (x)", fontsize=10, fontweight="bold")
ax1.set_title("EV / EBITDA (SNAP & PINS NM)", fontsize=11, fontweight="bold")
ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

# Panel 2: Forward P/E
pe_pairs = sorted(zip(p_tks, p_fpe), key=lambda x: x[1])
y2 = np.arange(len(pe_pairs))
c2 = [ORANGE if tk == "META" else BLUE for tk, _ in pe_pairs]
ax2.barh(y2, [v for _, v in pe_pairs], color=c2, height=0.58)
med_pe = float(ws_comp["N19"].value)
ax2.axvline(med_pe, color=RED, ls="--", lw=1.4, label=f"Mega-Cap Median: {med_pe:.1f}x")
for i, (_, v) in enumerate(pe_pairs):
    ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
ax2.set_yticks(y2)
ax2.set_yticklabels([tk for tk, _ in pe_pairs], fontweight="bold")
ax2.set_xlim(0, 39)
ax2.set_xlabel("Forward P/E (x)", fontsize=10, fontweight="bold")
ax2.set_title("Forward P/E Multiple", fontsize=11, fontweight="bold")
ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 13 — Relative Valuation: META vs. Mega-Cap & Social Media Peers", fontsize=12.5, fontweight="bold", y=1.01)
finish(fig, "chart_13_peer_ev_ebitda_and_pe_bars.png", "Yahoo Finance market close 2026-11-27; Comparable Companies tab.")
charts_meta.append(("chart_13_peer_ev_ebitda_and_pe_bars.png", "Valuation / Trading Comps", "Comparable Companies tab"))

# ---------------------------------------------------------------------------
# Chart 14: Peer Growth vs. EV/Revenue Scatter (Sized by EBITDA Margin)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.0))
for tk, rgr, evr, ebm in zip(p_tks, p_rgr, p_evrev, p_ebm):
    col = ORANGE if tk == "META" else (NAVY if tk in ("GOOGL","AMZN","MSFT","AAPL","NFLX") else LTBLUE)
    sz  = max(ebm * 9.0, 60)
    ax.scatter(rgr, evr, s=sz, color=col, alpha=0.82, edgecolors=DARK, lw=1.0)
    dy = 0.35 if tk not in ("AAPL", "NFLX") else -0.55
    ax.text(rgr + 0.7, evr + dy, f"{tk} ({ebm:.0f}% Mgn)", fontsize=8.3, fontweight="bold" if tk=="META" else "normal", color=DARK)
ax.set_xlabel("Revenue Growth YoY (%)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("EV / Revenue (x)", fontsize=10.5, fontweight="bold")
ax.set_xlim(5, 62)
ax.set_ylim(0, 13.0)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 14 — Growth vs. Valuation Multiple (Bubble Size = EBITDA Margin %)", fontsize=12.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_14_peer_growth_vs_multiple_scatter.png", "Yahoo Finance market close 2026-11-27; Comparable Companies tab.")
charts_meta.append(("chart_14_peer_growth_vs_multiple_scatter.png", "Valuation / Trading Comps", "Comparable Companies tab"))

# ---------------------------------------------------------------------------
# Chart 15: DCF Enterprise-to-Equity Value Bridge Waterfall (Perpetuity Base)
# ---------------------------------------------------------------------------
pv_exp = float(ws_dcf["B31"].value) / 1000.0
pv_tv  = float(ws_dcf["B34"].value) / 1000.0
ev_val = float(ws_dcf["B35"].value) / 1000.0
debt_v = float(ws_dcf["B38"].value) / 1000.0  # negative
pref_v = float(ws_dcf["B39"].value) / 1000.0  # negative
cash_v = float(ws_dcf["B41"].value) / 1000.0
inv_v  = float(ws_dcf["B42"].value) / 1000.0
eq_val = float(ws_dcf["B44"].value) / 1000.0

steps = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Enterprise\nValue", "Less:\nGross Debt", "Less:\nPreferred", "Plus:\nCash & Sec.", "Plus:\nEq. Inv.", "Implied\nEquity Value"]
vals  = [pv_exp, pv_tv, ev_val, debt_v, pref_v, cash_v, inv_v, eq_val]
bottoms = [0, pv_exp, 0, ev_val + debt_v, ev_val + debt_v + pref_v, ev_val + debt_v + pref_v, ev_val + debt_v + pref_v + cash_v, 0]
heights = [pv_exp, pv_tv, ev_val, abs(debt_v), abs(pref_v), cash_v, inv_v, eq_val]
colors_w = [BLUE, LTBLUE, NAVY, RED, ORANGE, GREEN, GREEN, NAVY]

fig, ax = plt.subplots(figsize=(9.4, 5.0))
wx = np.arange(len(steps))
ax.bar(wx, heights, bottom=bottoms, width=0.58, color=colors_w, alpha=0.9, edgecolor=DARK, lw=0.6)
for i, (h, b, v) in enumerate(zip(heights, bottoms, vals)):
    top = b + h
    lbl = f"${v:,.0f}B" if v >= 0 else f"-${abs(v):,.0f}B"
    ax.text(i, top + 28, lbl, ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK)
ax.set_xticks(wx)
ax.set_xticklabels(steps, fontsize=8.8)
ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(ev_val, eq_val) * 1.18)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Figure 15 — DCF Perpetuity Enterprise-to-Equity Value Bridge ($B; Implied $579.62/sh)", fontsize=12.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_15_dcf_value_bridge_waterfall.png", "DCF & Balance Sheet tabs (Pro Forma FY2026E bridge incl. Oct–Nov 2026 financings).")
charts_meta.append(("chart_15_dcf_value_bridge_waterfall.png", "Valuation / DCF Bridge", "DCF tab"))

# ---------------------------------------------------------------------------
# Chart 28 (CORE PRIORITY): DCF Sensitivity Heatmap — WACC vs Terminal Growth (g)
# ---------------------------------------------------------------------------
w_vals = [float(ws_dcf.cell(r, 1).value) * 100.0 for r in range(53, 58)]
g_vals = [float(ws_dcf.cell(52, c).value) * 100.0 for c in range(2, 7)]
mat_perp = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(53, 58)], dtype=float)

df_p = pd.DataFrame(mat_perp, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(df_p, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax)
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("WACC", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 16 (Chart 28) — DCF Perpetuity Sensitivity: WACC vs. Terminal Growth ($/sh)", fontsize=12.0, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF tab (live SUMPRODUCT 5×5 sensitivity table; Base center = $579.62 at 10.92% WACC / 3.25% g).")
charts_meta.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation / DCF Sensitivity (Core Priority)", "DCF tab Table A"))

# ---------------------------------------------------------------------------
# Chart 29: DCF Sensitivity Heatmap — WACC vs Exit EV/EBITDA Multiple
# ---------------------------------------------------------------------------
m_vals = [float(ws_dcf.cell(60, c).value) for c in range(2, 7)]
mat_exit = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(61, 66)], dtype=float)

df_e = pd.DataFrame(mat_exit, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{m:.1f}x" for m in m_vals])
fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(df_e, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax)
ax.set_xlabel("Exit EV / FY2031E EBITDA Multiple", fontsize=10.5, fontweight="bold")
ax.set_ylabel("WACC", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 17 (Chart 29) — DCF Exit Multiple Sensitivity: WACC vs. Exit EV/EBITDA ($/sh)", fontsize=12.0, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish(fig, "chart_29_dcf_exit_multiple_heatmap.png", "DCF tab (live SUMPRODUCT 5×5 exit-multiple table; Base center = $793.39 at 10.92% WACC / 11.0x).")
charts_meta.append(("chart_29_dcf_exit_multiple_heatmap.png", "Valuation / DCF Sensitivity", "DCF tab Table B"))

# ---------------------------------------------------------------------------
# Chart 32 (CORE PRIORITY): Valuation Football Field
# ---------------------------------------------------------------------------
ff_rows = [11, 10, 9, 8, 7, 6]  # bottom to top
ff_lbls = [
    "52-Week Trading Range (Ref.)",
    "EV / FY27E Revenue (Memo)",
    "Trading Comps: Forward P/E",
    "Trading Comps: EV / FY27E EBITDA",
    "DCF: Exit Multiple (11.0x FY31E)",
    "DCF: Perpetuity Growth (g = 3.25%)",
]
ff_lows  = [float(ws_val.cell(r, 2).value) for r in ff_rows]
ff_bases = [float(ws_val.cell(r, 3).value) for r in ff_rows]
ff_highs = [float(ws_val.cell(r, 4).value) for r in ff_rows]
ff_cols  = [GREY, LTBLUE, GREEN, BLUE, NAVY, "#163A59"]

fig, ax = plt.subplots(figsize=(9.2, 5.0))
y_pos = np.arange(len(ff_lbls))
for i, (lo, ba, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
    ax.scatter([ba], [i], color="white", edgecolors=DARK, s=45, zorder=5)
    ax.text(lo - 10, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
    ax.text(hi + 10, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)

ax.axvline(curr_px, color=RED, ls="--", lw=1.8, label=f"Current Price: ${curr_px:.2f}")
ax.axvline(tgt_px,  color=DARK, ls="-", lw=2.0, label=f"12M Blended Target: ${tgt_px:.0f} (HOLD)")
ax.set_xlim(390, 1040)
ax.set_yticks(y_pos)
ax.set_yticklabels(ff_lbls, fontsize=9.8, fontweight="bold")
ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 18 (Chart 32) — Valuation Football Field & 12-Month Target Price ($690)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.spines["left"].set_visible(False)
finish(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab; Current price as of 2026-11-27 (Yahoo Finance).")
charts_meta.append(("chart_32_valuation_football_field.png", "Valuation / Summary (Core Priority)", "Valuation Summary tab"))

# ---------------------------------------------------------------------------
# Verify every generated PNG via PIL & write chart_index.txt
# ---------------------------------------------------------------------------
lines = [
    "META PLATFORMS, INC. (NASDAQ: META) — CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 92,
    f"Total Generated Charts: {len(charts_meta)}",
    "",
]
for idx, (fname, section, source) in enumerate(charts_meta, 1):
    p = OUT_DIR / fname
    with Image.open(p) as im:
        w_px, h_px = im.size
    kb = p.stat().st_size / 1024.0
    lines.append(f"{idx:02d}. {fname} | {w_px}x{h_px} px ({kb:.0f} KB) | Section: {section} | Source: {source}")

lines += [
    "",
    "=" * 92,
    "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Customer Cohort / Retention / Net Dollar Retention charts: Omitted because Meta Platforms does not",
    "  disclose advertiser cohort retention or NDR tables in its Form 10-K / Form 10-Q filings.",
    "- Private Funding Rounds / Precedent M&A Transaction Multiples chart: Omitted because Meta is a",
    "  $1.62T mega-cap public issuer with 60.8% founder voting control where M&A is not an active catalyst.",
    "- Individual App DAU/MAU Split (Facebook vs. Instagram vs. WhatsApp vs. Threads): Omitted because",
    "  Meta consolidated user reporting to Family Daily Active People (DAP) starting FY2024.",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"Generated & verified {len(charts_meta)} 300-DPI PNG charts + chart_index.txt in {OUT_DIR}")
for line in lines[4:4+len(charts_meta)]:
    print(" ", line)
