#!/usr/bin/env python3
"""
Fortinet, Inc. (NASDAQ: FTNT) — Task 4 Publication-Grade 300 DPI Chart Generator
Generates 18 institutional PNG charts + chart_index.txt directly from:
  - Audited Excel workbook: research/companies/FTNT/models/FTNT_Financial_Model_2026-11-28.xlsx (data_only=True)
  - Verified Digrin/StockAnalysis monthly price history (Nov 2024 – Nov 27, 2026)
"""

from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl
from PIL import Image

OUT_DIR = Path("research/companies/FTNT/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = Path("research/companies/FTNT/models/FTNT_Financial_Model_2026-11-28.xlsx")

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LT_GREY = "#BFBFBF"
GOLD = "#BF9000"
TEAL = "#2F8F9D"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is  = wb["Income Statement"]
ws_cf  = wb["Cash Flow Statement"]
ws_bs  = wb["Balance Sheet"]
ws_sc  = wb["Scenarios"]
ws_dcf = wb["DCF"]
ws_cc  = wb["Comparable Companies"]
ws_vs  = wb["Valuation Summary"]

# Annual columns ONLY (exclude LTM col G=7 for clean annual time series FY22A..FY31E):
ANN_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
ANN_LABELS = [ws_is.cell(7, c).value for c in ANN_COLS]  # FY2022A..FY2025A, FY2026E..FY2031E
LAST_ACT_IDX = 3  # FY2025A index in ANN_LABELS

def get_row(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value) for c in cols]

def finish_fig(fig, ax_list, filename, source_text):
    if not isinstance(ax_list, (list, tuple)):
        ax_list = [ax_list]
    for ax in ax_list:
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8, style="italic", color="#595959")
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

index_entries = []
def log_chart(fname, title, section, source):
    index_entries.append((fname, title, section, source))


# ==============================================================================
# CHART 01: 24-Month Indexed Stock Price Performance (FTNT vs. SPY)
# ==============================================================================
dates_24m = [
    "Nov 24","Dec 24","Jan 25","Feb 25","Mar 25","Apr 25","May 25","Jun 25",
    "Jul 25","Aug 25","Sep 25","Oct 25","Nov 25","Dec 25","Jan 26","Feb 26",
    "Mar 26","Apr 26","May 26","Jun 26","Jul 26","Aug 26","Sep 26","Oct 26","Nov 26*"
]
# Exact verified monthly closes from Digrin + Nov 27, 2026 close ($139.48 FTNT, ~$724 SPY proxy; Nov 26 Digrin SPY $718.78)
ftnt_px = [
    95.05, 94.48, 100.88, 108.01, 96.26, 103.76, 101.78, 105.72,
    99.90, 78.77, 84.08, 86.43, 81.13, 79.41, 81.26, 79.03,
    81.72, 84.31, 137.97, 153.62, 161.95, 170.93, 178.76, 136.08, 139.48
]
spy_px = [
    588.96, 574.79, 590.22, 582.73, 550.26, 545.49, 579.77, 609.57,
    623.60, 636.40, 659.07, 674.78, 676.10, 676.64, 686.61, 680.67,
    647.06, 715.04, 752.67, 744.92, 745.18, 765.15, 762.63, 755.72, 718.78
]
ftnt_idx = [p / ftnt_px[0] * 100 for p in ftnt_px]
spy_idx  = [p / spy_px[0] * 100 for p in spy_px]

fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
x = np.arange(len(dates_24m))
l1, = ax1.plot(x, ftnt_px, color=NAVY, linewidth=2.4, marker="o", markersize=3.5, label="FTNT Share Price ($ — Left Axis)")
ax1.axhline(131.0, color=GREEN, linestyle="--", linewidth=1.3, label="12M Target Price: $131.00 (HOLD)")
ax1.fill_between(x, ftnt_px, min(ftnt_px)*0.9, color=LT_BLUE, alpha=0.10)
ax1.set_ylabel("FTNT Share Price ($)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(60, 215)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

ax2 = ax1.twinx()
spy_rebased = [p / spy_px[0] * ftnt_px[0] for p in spy_px]
l2, = ax2.plot(x, spy_rebased, color=ORANGE, linewidth=1.8, linestyle="-.", label="S&P 500 (SPY, Rebased to FTNT Nov'24)")
ax2.set_ylabel("S&P 500 Rebased Equivalent ($)", fontsize=10, color=ORANGE)
ax2.set_ylim(60, 215)
ax2.spines["top"].set_visible(False)

ax1.annotate("52W High: $197.13\n(Oct 13, 2026)", xy=(22.4, 197.13), xytext=(15.5, 196),
             arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.5, fontweight="bold", color=RED)
ax1.annotate("Post-Q3 Earnings\nPullback (-20%)", xy=(23, 136.08), xytext=(17.0, 112),
             arrowprops=dict(arrowstyle="->", color="#444444", lw=1.1), fontsize=8.5, color="#333333")
ax1.annotate("Current: $139.48\n(Nov 27, 2026)", xy=(24, 139.48), xytext=(20.2, 152),
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.2), fontsize=8.5, fontweight="bold", color=NAVY)

ax1.set_xticks(x[::2])
ax1.set_xticklabels(dates_24m[::2], rotation=35, ha="right", fontsize=8.5)
ax1.set_title("Figure 1 — Fortinet (FTNT) 24-Month Stock Price Performance vs. S&P 500 (Nov 2024 – Nov 2026)", fontsize=12, fontweight="bold", pad=12)
lines = [l1, l2, ax1.lines[1]]
ax1.legend(lines, [l.get_label() for l in lines], loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
finish_fig(fig, [ax1], "chart_01_stock_price_performance.png", "Digrin.com monthly closes, StockAnalysis/NASDAQ (*Nov 27, 2026 close $139.48; 52W range $73.55–$197.13).")
log_chart("chart_01_stock_price_performance.png", "Figure 1 — 24-Month Stock Price Performance vs. S&P 500", "Page 1 Summary", "Digrin / StockAnalysis / NASDAQ (Nov 27, 2026)")


# ==============================================================================
# CHART 02: Total Revenue ($M) & YoY Growth (%)
# ==============================================================================
rev_tot = get_row(ws_is, 8)
rev_gr  = [v * 100 for v in get_row(ws_is, 9)]

fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
x = np.arange(len(ANN_LABELS))
colors = [NAVY if i <= LAST_ACT_IDX else LT_BLUE for i in range(len(ANN_LABELS))]
bars = ax1.bar(x, rev_tot, width=0.58, color=colors, alpha=0.92, label="Total Revenue ($M)")
for i, v in enumerate(rev_tot):
    ax1.text(i, v + 220, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222222")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax1.text(LAST_ACT_IDX + 0.65, max(rev_tot)*0.96, "Projected (Base Case) →", fontsize=8.5, color="#595959", fontweight="bold")
ax1.set_ylabel("Total Revenue ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev_tot)*1.18)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

ax2 = ax1.twinx()
ax2.plot(x, rev_gr, color=ORANGE, marker="o", lw=2.2, markersize=5.5, label="YoY Revenue Growth (%)")
for i, g in enumerate(rev_gr):
    ax2.text(i, g + 1.5, f"{g:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=ORANGE)
ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 42)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)

ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax1.set_title("Figure 2 — Fortinet Total Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
h1, lb1 = ax1.get_legend_handles_labels()
h2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, lb1+lb2, loc="upper left", frameon=False, fontsize=9)
finish_fig(fig, [ax1], "chart_02_revenue_and_growth.png", "FTNT FY2023/FY2025 10-K, Q3 2026 10-Q/Guidance, Internal Draft Model [ASSUMPTION].")
log_chart("chart_02_revenue_and_growth.png", "Figure 2 — Total Revenue & YoY Growth (FY2022A–FY2031E)", "Financial Performance", "SEC Filings & Draft Model")


# ==============================================================================
# CHART 03: Revenue by Product & Service Line — Stacked Area (CORE PRIORITY)
# ==============================================================================
rev_prod = get_row(ws_rev, 8)
rev_sub  = get_row(ws_rev, 10)
rev_sup  = get_row(ws_rev, 12)

fig, ax = plt.subplots(figsize=(9.2, 5.2))
x = np.arange(len(ANN_LABELS))
ax.stackplot(x, rev_prod, rev_sub, rev_sup,
             labels=["Product (FortiGate, Networking, Term SW)", "Security Subscription (FortiGuard, SASE, AI)", "Technical Support & Other (FortiCare)"],
             colors=[NAVY, BLUE, GREEN], alpha=0.88)
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", linestyle="--", lw=1.2)
ax.text(LAST_ACT_IDX + 0.65, max(rev_tot)*0.95, "Projected →", fontsize=9, fontweight="bold", color="#333333")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 3 — Revenue Mix by Product & Service Line (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
finish_fig(fig, ax, "chart_03_revenue_by_product_stacked_area.png", "FTNT SEC Form 10-K/10-Q Note 2 (Disaggregation of Revenue) & Internal Draft Model [ASSUMPTION].")
log_chart("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Product & Service Line (Stacked Area)", "Financial Performance", "Revenue Model Tab")


# ==============================================================================
# CHART 04: Revenue by Geography — Stacked Bar (CORE PRIORITY)
# ==============================================================================
g_us   = get_row(ws_rev, 25)
g_oam  = get_row(ws_rev, 26)
g_emea = get_row(ws_rev, 28)
g_apac = get_row(ws_rev, 29)

fig, ax = plt.subplots(figsize=(9.2, 5.2))
x = np.arange(len(ANN_LABELS))
w = 0.60
b1 = np.array(g_us)
b2 = b1 + np.array(g_oam)
b3 = b2 + np.array(g_emea)
ax.bar(x, g_us, w, label="United States", color=NAVY)
ax.bar(x, g_oam, w, bottom=b1, label="Other Americas", color=LT_BLUE)
ax.bar(x, g_emea, w, bottom=b2, label="EMEA", color=TEAL)
ax.bar(x, g_apac, w, bottom=b3, label="APAC", color=ORANGE)
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", linestyle="--", lw=1.2)
ax.text(LAST_ACT_IDX + 0.65, max(rev_tot)*0.96, "Projected →", fontsize=9, fontweight="bold", color="#333333")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 4 — Global Revenue Diversification by Geography (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
finish_fig(fig, ax, "chart_04_revenue_by_geography_stacked_bar.png", "FTNT SEC Form 10-K/10-Q Geographic Footnote & Internal Draft Model [ASSUMPTION].")
log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography (Stacked Bar)", "Financial Performance", "Revenue Model Tab")


# ==============================================================================
# CHART 05: Total Billings & Ending Deferred Revenue
# ==============================================================================
billings = get_row(ws_rev, 38)
def_rev  = get_row(ws_rev, 40)

fig, ax = plt.subplots(figsize=(9.2, 5.0))
x = np.arange(len(ANN_LABELS))
w = 0.38
ax.bar(x - w/2, billings, w, color=NAVY, label="Total Billings (Non-GAAP, $M)")
ax.bar(x + w/2, def_rev,  w, color=GREEN, alpha=0.88, label="Ending Total Deferred Revenue ($M)")
for i in range(len(x)):
    ax.text(x[i] - w/2, billings[i] + 180, f"${billings[i]/1000:.1f}B", ha="center", va="bottom", fontsize=7.5, color=NAVY, fontweight="bold")
    ax.text(x[i] + w/2, def_rev[i] + 180, f"${def_rev[i]/1000:.1f}B", ha="center", va="bottom", fontsize=7.5, color=GREEN, fontweight="bold")
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("USD Millions ($M)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(max(billings), max(def_rev)) * 1.16)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 5 — Total Billings & Prepaid Deferred Revenue Backlog (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
finish_fig(fig, ax, "chart_05_billings_and_deferred_revenue.png", "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
log_chart("chart_05_billings_and_deferred_revenue.png", "Figure 5 — Total Billings & Deferred Revenue", "Financial Performance", "Revenue Model & Balance Sheet Tabs")


# ==============================================================================
# CHART 06: Rule of 45 Discipline (GAAP Rev Growth + Non-GAAP EBIT Margin)
# ==============================================================================
ng_ebit_m = [v * 100 for v in get_row(ws_is, 44)]
rule45    = [v * 100 for v in get_row(ws_rev, 42)]

fig, ax = plt.subplots(figsize=(9.2, 4.9))
x = np.arange(len(ANN_LABELS))
w = 0.56
ax.bar(x, rev_gr, w, color=LT_BLUE, label="GAAP Revenue Growth (%)")
ax.bar(x, ng_ebit_m, w, bottom=rev_gr, color=NAVY, label="Non-GAAP Operating Margin (%)")
ax.axhline(45.0, color=RED, linestyle="--", lw=1.6, label="Management 'Rule of 45' Benchmark (45%)")
for i, tot in enumerate(rule45):
    ax.text(i, tot + 1.0, f"{tot:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("Combined Percentage Points (%)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 72)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 6 — Consistent 'Rule of 45' Execution (GAAP Rev Growth + Non-GAAP EBIT Margin)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
finish_fig(fig, ax, "chart_06_rule_of_45_discipline.png", "FTNT SEC Filings, Q3 2026 Presentation Definition & Internal Draft Model [ASSUMPTION].")
log_chart("chart_06_rule_of_45_discipline.png", "Figure 6 — Rule of 45 Discipline Track Record", "Financial Performance", "Revenue Model & Income Statement Tabs")


# ==============================================================================
# CHART 07: Gross Margin by Segment (Product vs Service vs Consolidated)
# ==============================================================================
gm_p = [v * 100 for v in get_row(ws_is, 15)]
gm_s = [v * 100 for v in get_row(ws_is, 16)]
gm_t = [v * 100 for v in get_row(ws_is, 19)]

fig, ax = plt.subplots(figsize=(9.2, 4.9))
x = np.arange(len(ANN_LABELS))
ax.plot(x, gm_s, color=GREEN, marker="s", lw=2.2, label="Service Gross Margin (%)")
ax.plot(x, gm_t, color=NAVY, marker="o", lw=2.5, label="Consolidated GAAP Gross Margin (%)")
ax.plot(x, gm_p, color=ORANGE, marker="^", lw=2.2, label="Product Gross Margin (%)")
for i in [0, 3, 4, 9]:
    ax.text(i, gm_s[i] + 1.2, f"{gm_s[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.text(i, gm_t[i] + 1.2, f"{gm_t[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(i, gm_p[i] - 2.6, f"{gm_p[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("GAAP Gross Margin (%)", fontsize=10.5, fontweight="bold")
ax.set_ylim(55, 95)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 7 — Gross Margin Profile: FortiASIC Hardware vs. Recurring Services (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
finish_fig(fig, ax, "chart_07_gross_margin_by_segment.png", "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
log_chart("chart_07_gross_margin_by_segment.png", "Figure 7 — Gross Margin by Segment", "Financial Performance", "Income Statement Tab")


# ==============================================================================
# CHART 08: GAAP vs Non-GAAP Operating Margin & Disciplined SBC %
# ==============================================================================
gaap_ebit_m = [v * 100 for v in get_row(ws_is, 27)]
sbc_pct     = [ws_is.cell(42, c).value / ws_is.cell(8, c).value * 100 for c in ANN_COLS]

fig, ax = plt.subplots(figsize=(9.2, 5.0))
x = np.arange(len(ANN_LABELS))
ax.plot(x, ng_ebit_m, color=LT_BLUE, marker="s", lw=2.2, linestyle="--", label="Non-GAAP Operating Margin (%)")
ax.plot(x, gaap_ebit_m, color=NAVY, marker="o", lw=2.6, label="GAAP Operating Margin (%, SBC Expensed)")
ax.bar(x, sbc_pct, width=0.45, color=ORANGE, alpha=0.55, label="Stock-Based Compensation (% of Revenue)")
for i in range(len(x)):
    ax.text(i, gaap_ebit_m[i] - 2.6, f"{gaap_ebit_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i, ng_ebit_m[i] + 1.1, f"{ng_ebit_m[i]:.1f}%", ha="center", fontsize=7.8, color=BLUE)
    ax.text(i, sbc_pct[i] + 0.6, f"{sbc_pct[i]:.1f}%", ha="center", fontsize=7.5, color=ORANGE, fontweight="bold")
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("% of Revenue", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 48)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 8 — GAAP vs. Non-GAAP Operating Margin & Best-in-Class SBC Discipline", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="center left", bbox_to_anchor=(0.01, 0.35), frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
finish_fig(fig, ax, "chart_08_operating_leverage_and_gaap_vs_nongaap.png", "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
log_chart("chart_08_operating_leverage_and_gaap_vs_nongaap.png", "Figure 8 — GAAP vs. Non-GAAP EBIT Margin & SBC %", "Financial Performance", "Income Statement Tab")


# ==============================================================================
# CHART 09: Operating Expense Structure (% of Revenue)
# ==============================================================================
rd_pct = [ws_is.cell(20, c).value / ws_is.cell(8, c).value * 100 for c in ANN_COLS]
sm_pct = [ws_is.cell(21, c).value / ws_is.cell(8, c).value * 100 for c in ANN_COLS]
ga_pct = [ws_is.cell(22, c).value / ws_is.cell(8, c).value * 100 for c in ANN_COLS]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
x = np.arange(len(ANN_LABELS))
w = 0.56
ax.bar(x, sm_pct, w, label="Sales & Marketing (%)", color=NAVY)
ax.bar(x, rd_pct, w, bottom=sm_pct, label="Research & Development (%)", color=BLUE)
ax.bar(x, ga_pct, w, bottom=np.array(sm_pct)+np.array(rd_pct), label="General & Administrative (%)", color=LT_GREY)
tot_opx = np.array(sm_pct) + np.array(rd_pct) + np.array(ga_pct)
for i, v in enumerate(tot_opx):
    ax.text(i, v + 0.8, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#222222")
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("GAAP OpEx (% of Revenue)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 62)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 9 — Operating Expense Leverage Driven by Channel Efficiency & Single-OS R&D", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
finish_fig(fig, ax, "chart_09_opex_structure.png", "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
log_chart("chart_09_opex_structure.png", "Figure 9 — Operating Expense Structure (% of Revenue)", "Financial Performance", "Income Statement Tab")


# ==============================================================================
# CHART 10: Levered Free Cash Flow ($M) & FCF Margin (%)
# ==============================================================================
fcf_vals = get_row(ws_cf, 29)
fcf_m    = [v * 100 for v in get_row(ws_cf, 30)]

fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
x = np.arange(len(ANN_LABELS))
colors = [GREEN if i <= LAST_ACT_IDX else TEAL for i in range(len(ANN_LABELS))]
ax1.bar(x, fcf_vals, width=0.56, color=colors, alpha=0.9, label="Levered Free Cash Flow ($M)")
for i, v in enumerate(fcf_vals):
    ax1.text(i, v + 100, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#222222")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax1.set_ylabel("Free Cash Flow ($M)", fontsize=10.5, fontweight="bold", color=GREEN)
ax1.set_ylim(0, max(fcf_vals)*1.18)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=NAVY, marker="o", lw=2.2, label="FCF Margin (% of Revenue)")
for i, m in enumerate(fcf_m):
    ax2.text(i, m + 1.2, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2.set_ylabel("FCF Margin (%)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.set_ylim(15, 55)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)

ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax1.set_title("Figure 10 — Levered Free Cash Flow Generation ($M) & FCF Margin (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
h1, lb1 = ax1.get_legend_handles_labels()
h2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, lb1+lb2, loc="upper left", frameon=False, fontsize=9)
finish_fig(fig, [ax1], "chart_10_fcf_and_conversion.png", "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
log_chart("chart_10_fcf_and_conversion.png", "Figure 10 — Levered Free Cash Flow & Margin", "Financial Performance", "Cash Flow Statement Tab")


# ==============================================================================
# CHART 11: Capital Allocation (Buybacks, CapEx & Net Cash Position)
# ==============================================================================
buybacks = [-v for v in get_row(ws_cf, 34)]
capex_abs = [-v for v in get_row(ws_cf, 22)]
net_cash = get_row(ws_bs, 47)

fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
x = np.arange(len(ANN_LABELS))
w = 0.36
ax1.bar(x - w/2, buybacks, w, color=NAVY, label="Share Repurchases ($M)")
ax1.bar(x + w/2, capex_abs, w, color=ORANGE, label="Infrastructure & Owned Real Estate CapEx ($M)")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax1.set_ylabel("Annual Cash Deployed ($M)", fontsize=10.5, fontweight="bold")
ax1.set_ylim(0, max(buybacks)*1.25)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

ax2 = ax1.twinx()
ax2.plot(x, net_cash, color=GREEN, marker="D", lw=2.3, label="Ending Net Cash & Investments ($M — Right Axis)")
ax2.set_ylabel("Ending Net Cash & Investments ($M)", fontsize=10.5, fontweight="bold", color=GREEN)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.spines["top"].set_visible(False)

ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax1.set_title("Figure 11 — Capital Allocation: Share Repurchases, Owned PoP CapEx & Net Cash Build", fontsize=12, fontweight="bold", pad=12)
h1, lb1 = ax1.get_legend_handles_labels()
h2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, lb1+lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
finish_fig(fig, [ax1], "chart_11_capital_allocation_buybacks_capex.png", "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
log_chart("chart_11_capital_allocation_buybacks_capex.png", "Figure 11 — Capital Allocation & Net Cash Build", "Financial Performance", "Cash Flow & Balance Sheet Tabs")


# ==============================================================================
# CHART 12: GAAP vs Non-GAAP Diluted EPS Trajectory
# ==============================================================================
gaap_eps = get_row(ws_is, 39)
ng_eps   = get_row(ws_is, 49)

fig, ax = plt.subplots(figsize=(9.2, 4.8))
x = np.arange(len(ANN_LABELS))
w = 0.38
ax.bar(x - w/2, gaap_eps, w, color=NAVY, label="GAAP Diluted EPS ($)")
ax.bar(x + w/2, ng_eps,   w, color=LT_BLUE, label="Non-GAAP Diluted EPS ($)")
for i in range(len(x)):
    ax.text(x[i] - w/2, gaap_eps[i] + 0.12, f"${gaap_eps[i]:.2f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.text(x[i] + w/2, ng_eps[i] + 0.12, f"${ng_eps[i]:.2f}", ha="center", fontsize=7.5, color=BLUE)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("Diluted EPS ($/share)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(ng_eps)*1.18)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
ax.set_title("Figure 12 — GAAP vs. Non-GAAP Diluted EPS Compounding (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
finish_fig(fig, ax, "chart_12_eps_trajectory.png", "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
log_chart("chart_12_eps_trajectory.png", "Figure 12 — GAAP vs. Non-GAAP Diluted EPS", "Financial Performance", "Income Statement Tab")


# ==============================================================================
# CHART 13: Bear / Base / Bull Scenario Implied Prices & Fundamentals
# ==============================================================================
sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)", "Prob-Weighted\nExpected"]
sc_prices = [ws_vs["F24"].value, ws_vs["F25"].value, ws_vs["F26"].value, ws_vs["F27"].value]
sc_cagrs  = [ws_vs["D24"].value*100, ws_vs["D25"].value*100, ws_vs["D26"].value*100, ws_vs["D27"].value*100]
sc_ebits  = [ws_vs["E24"].value*100, ws_vs["E25"].value*100, ws_vs["E26"].value*100, ws_vs["E27"].value*100]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
x = np.arange(4)
c_sc = [RED, NAVY, GREEN, GOLD]
ax1.bar(x, sc_prices, width=0.55, color=c_sc, alpha=0.9)
ax1.axhline(139.48, color="#222222", linestyle="--", lw=1.5, label="Current Price: $139.48")
for i, p in enumerate(sc_prices):
    diff = (p / 139.48 - 1) * 100
    ax1.text(i, p + 3, f"${p:.2f}\n({diff:+.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax1.set_xticks(x)
ax1.set_xticklabels(sc_names, fontsize=8.5)
ax1.set_ylabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, 195)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax1.set_title("Implied Target Price by Scenario", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.5)

w = 0.35
ax2.bar(x[:3] - w/2, sc_cagrs[:3], w, color=LT_BLUE, label="FY26–31E Rev CAGR (%)")
ax2.bar(x[:3] + w/2, sc_ebits[:3], w, color=NAVY, label="FY31E GAAP EBIT Margin (%)")
for i in range(3):
    ax2.text(x[i] - w/2, sc_cagrs[i] + 0.8, f"{sc_cagrs[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax2.text(x[i] + w/2, sc_ebits[i] + 0.8, f"{sc_ebits[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.set_xticks(x[:3])
ax2.set_xticklabels(["Bear Case", "Base Case", "Bull Case"], fontsize=9)
ax2.set_ylabel("Percentage (%)", fontsize=10, fontweight="bold")
ax2.set_ylim(0, 48)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_title("Key Operating Drivers by Scenario", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.5)

fig.suptitle("Figure 13 — Bear / Base / Bull Scenario Analysis & Probability-Weighted Expected Value", fontsize=12, fontweight="bold", y=1.01)
finish_fig(fig, [ax1, ax2], "chart_13_scenario_comparison.png", "FTNT Internal Draft Model (Scenarios & Valuation Summary Tabs) [ASSUMPTION].")
log_chart("chart_13_scenario_comparison.png", "Figure 13 — Bear / Base / Bull Scenario Comparison", "Scenario Analysis", "Scenarios & Valuation Summary Tabs")


# ==============================================================================
# CHART 14: Peer Competitive Quality Matrix (3Y Growth vs GAAP EBIT Margin)
# ==============================================================================
peer_rows = list(range(7, 15)) + [22]
p_tickers, p_gr, p_ebit, p_mcap, p_ntm_evs, p_fwd_pe, p_ev_fcf = [], [], [], [], [], [], []
for r in peer_rows:
    nm = ws_cc.cell(r, 2).value
    tk = nm.split("(")[1].split(")")[0].replace(" — Subject Co., Live Model", "")
    if "FTNT" in tk:
        tk = "FTNT"
    p_tickers.append(tk)
    p_gr.append(ws_cc.cell(r, 9).value * 100)
    p_ebit.append(ws_cc.cell(r, 11).value * 100)
    p_mcap.append(ws_cc.cell(r, 4).value / 1000.0)
    p_ntm_evs.append(ws_cc.cell(r, 15).value)
    p_fwd_pe.append(ws_cc.cell(r, 16).value)
    p_ev_fcf.append(ws_cc.cell(r, 17).value)

fig, ax = plt.subplots(figsize=(9.2, 5.2))
for i, tk in enumerate(p_tickers):
    is_ft = (tk == "FTNT")
    sz = max(90, p_mcap[i] * 3.2)
    ax.scatter(p_gr[i], p_ebit[i], s=sz, color=RED if is_ft else NAVY, alpha=0.88 if is_ft else 0.60, edgecolors="white", linewidth=1.4, zorder=5 if is_ft else 3)
    dx = 0.8 if tk not in ("CSCO", "OKTA") else -1.8
    dy = 2.0 if tk not in ("CRWD", "ZS") else -3.0
    ax.annotate(f"{tk}\n(${p_mcap[i]:.0f}B)", (p_gr[i], p_ebit[i]), xytext=(p_gr[i]+dx, p_ebit[i]+dy),
                fontsize=8.5, fontweight="bold" if is_ft else "normal", color=RED if is_ft else "#222222")

ax.axhline(0, color="#666666", linestyle="--", lw=1.0)
ax.axvline(np.median(p_gr[:-1]), color=LT_GREY, linestyle=":", lw=1.1, label=f"Peer Median 3Y Rev CAGR ({np.median(p_gr[:-1]):.1f}%)")
ax.set_xlabel("Consensus 3-Year Revenue Growth Forecast (%)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("LTM GAAP Operating Margin (EBIT %, SBC Expensed)", fontsize=10.5, fontweight="bold")
ax.set_xlim(2, 38)
ax.set_ylim(-33, 42)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 14 — Cybersecurity Peer Quality Matrix: Growth vs. GAAP Profitability (Bubble = Market Cap)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
finish_fig(fig, ax, "chart_14_peer_quality_scatter.png", "StockAnalysis / S&P Global Market Intelligence (Nov 26–28, 2026) & FTNT Draft Model.")
log_chart("chart_14_peer_quality_scatter.png", "Figure 14 — Peer Quality Matrix (Growth vs. GAAP EBIT Margin)", "Competitive & Comps Analysis", "Comparable Companies Tab")


# ==============================================================================
# CHART 15: Peer Valuation Multiples Comparison (NTM EV/Sales & EV/LTM FCF)
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.9))
order1 = np.argsort(p_ntm_evs)[::-1]
tks1 = [p_tickers[i] for i in order1]
v1   = [p_ntm_evs[i] for i in order1]
c1   = [RED if t == "FTNT" else NAVY for t in tks1]
ax1.barh(np.arange(len(tks1)), v1, color=c1, alpha=0.88)
ax1.axvline(ws_cc["O18"].value, color=ORANGE, linestyle="--", lw=1.5, label=f"Peer Median: {ws_cc['O18'].value:.1f}x")
for i, v in enumerate(v1):
    ax1.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if tks1[i]=="FTNT" else "normal")
ax1.set_yticks(np.arange(len(tks1)))
ax1.set_yticklabels(tks1, fontsize=9, fontweight="bold")
ax1.invert_yaxis()
ax1.set_xlabel("NTM EV / Sales (x)", fontsize=10, fontweight="bold")
ax1.set_xlim(0, max(v1)*1.18)
ax1.set_title("NTM EV / Sales", fontsize=11, fontweight="bold")
ax1.legend(loc="lower right", frameon=False, fontsize=8.5)

# Cap NET's extreme 300x EV/FCF visually? No, show actual values cleanly with horizontal axis!
order2 = np.argsort(p_ev_fcf)[::-1]
tks2 = [p_tickers[i] for i in order2]
v2   = [p_ev_fcf[i] for i in order2]
c2   = [RED if t == "FTNT" else TEAL for t in tks2]
ax2.barh(np.arange(len(tks2)), v2, color=c2, alpha=0.88)
ax2.axvline(ws_cc["Q18"].value, color=ORANGE, linestyle="--", lw=1.5, label=f"Peer Median: {ws_cc['Q18'].value:.1f}x")
for i, v in enumerate(v2):
    ax2.text(v + 4, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if tks2[i]=="FTNT" else "normal")
ax2.set_yticks(np.arange(len(tks2)))
ax2.set_yticklabels(tks2, fontsize=9, fontweight="bold")
ax2.invert_yaxis()
ax2.set_xlabel("EV / LTM Free Cash Flow (x)", fontsize=10, fontweight="bold")
ax2.set_xlim(0, max(v2)*1.18)
ax2.set_title("EV / LTM Free Cash Flow", fontsize=11, fontweight="bold")
ax2.legend(loc="lower right", frameon=False, fontsize=8.5)

fig.suptitle("Figure 15 — Public Cybersecurity Peer Trading Multiples (As of November 27, 2026)", fontsize=12, fontweight="bold", y=1.01)
finish_fig(fig, [ax1, ax2], "chart_15_peer_valuation_multiples.png", "StockAnalysis / S&P Global Market Intelligence (Nov 26–28, 2026) & FTNT Draft Model.")
log_chart("chart_15_peer_valuation_multiples.png", "Figure 15 — Peer Valuation Multiples Comparison", "Valuation Analysis", "Comparable Companies Tab")


# ==============================================================================
# CHART 28: DCF Sensitivity 5x5 Heatmap (CORE PRIORITY — Float-Safe fmt='.2f')
# ==============================================================================
wacc_axis = [ws_dcf.cell(r, 2).value * 100 for r in range(66, 71)]
tg_axis   = [ws_dcf.cell(65, c).value * 100 for c in range(3, 8)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)], dtype=float)

df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_axis], columns=[f"{g:.2f}%" for g in tg_axis])
fig, ax = plt.subplots(figsize=(7.8, 5.4))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", cbar_kws={"label": "Implied Share Price ($)"},
            linewidths=0.8, linecolor="white", annot_kws={"size": 10, "weight": "bold"}, ax=ax)
# Highlight center cell (Base WACC 10.11%, Base g 3.00%)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 16 — Perpetuity DCF Sensitivity Heatmap ($/share): WACC vs. Terminal Growth", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_fig(fig, ax, "chart_28_dcf_sensitivity_heatmap.png", "FTNT Internal Draft Model (DCF Tab Live SUMPRODUCT Grid; Base Center = $91.55) [ASSUMPTION].")
log_chart("chart_28_dcf_sensitivity_heatmap.png", "Figure 16 — DCF Sensitivity 5x5 Heatmap (WACC vs. Terminal g)", "Valuation Analysis", "DCF Tab (Rows 65–70)")


# ==============================================================================
# CHART 29: DCF Value Bridge Waterfall (Enterprise Value -> Equity Value)
# ==============================================================================
pv_ufcf = ws_dcf["C48"].value / 1000.0
pv_tv   = ws_dcf["C49"].value / 1000.0
ev_val  = ws_dcf["C50"].value / 1000.0
debt_v  = -ws_dcf["C16"].value / 1000.0
cash_v  = (ws_dcf["C19"].value + ws_dcf["C20"].value) / 1000.0
eq_val  = ws_dcf["C56"].value / 1000.0

wf_labels = ["PV of 5Y\nExplicit UFCF", "PV of Perpetuity\nTerminal Value", "Implied\nEnterprise Value", "Less: Gross\nDebt (2031)", "Plus: Cash &\nInvestments", "Implied\nEquity Value"]
wf_vals   = [pv_ufcf, pv_tv, ev_val, debt_v, cash_v, eq_val]
wf_bots   = [0.0, pv_ufcf, 0.0, ev_val + debt_v, ev_val + debt_v, 0.0]
wf_hgts   = [pv_ufcf, pv_tv, ev_val, abs(debt_v), cash_v, eq_val]
wf_cols   = [LT_BLUE, BLUE, NAVY, RED, GREEN, GOLD]

fig, ax = plt.subplots(figsize=(9.2, 5.0))
x = np.arange(len(wf_labels))
ax.bar(x, wf_hgts, bottom=wf_bots, width=0.55, color=wf_cols, alpha=0.9)
for i, v in enumerate(wf_vals):
    y_txt = wf_bots[i] + wf_hgts[i] + 1.5
    sign = "+" if i == 4 else ""
    ax.text(i, y_txt, f"{sign}${v:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color="#222222")
ax.text(5, eq_val/2, f"${ws_dcf['C58'].value:.2f}/sh\n(745.6M sh)", ha="center", va="center", fontsize=9, fontweight="bold", color="white")
ax.set_xticks(x)
ax.set_xticklabels(wf_labels, fontsize=9, fontweight="bold")
ax.set_ylabel("Valuation ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(ev_val, eq_val) * 1.22)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Figure 17 — Perpetuity DCF Enterprise-to-Equity Valuation Bridge ($B, Base Case)", fontsize=12, fontweight="bold", pad=12)
finish_fig(fig, ax, "chart_29_dcf_value_bridge.png", "FTNT Q3 2026 10-Q Bridge & Internal Draft Model (DCF Tab; WACC 10.11%, g 3.00%) [ASSUMPTION].")
log_chart("chart_29_dcf_value_bridge.png", "Figure 17 — DCF Enterprise-to-Equity Bridge Waterfall", "Valuation Analysis", "DCF Tab (Rows 48–58)")


# ==============================================================================
# CHART 32: Valuation Football Field (CORE PRIORITY)
# ==============================================================================
ff_rows = [12, 13, 14, 15, 16, 17, 18]
ff_names = [
    "DCF — Perpetuity Growth (25% Wt)",
    "DCF — Exit EV/EBITDA (25% Wt)",
    "Comps — NTM EV/Sales (20% Wt)",
    "Comps — NTM P/E (15% Wt)",
    "Comps — Forward EV/FCF (15% Wt)",
    "Precedent M&A Cross-Check (0% Wt)",
    "52-Week Trading Range (Memo)",
]
ff_lows  = [ws_vs.cell(r, 3).value for r in ff_rows]
ff_bases = [ws_vs.cell(r, 4).value for r in ff_rows]
ff_highs = [ws_vs.cell(r, 5).value for r in ff_rows]
curr_p   = ws_vs["C5"].value
targ_p   = ws_vs["C6"].value

fig, ax = plt.subplots(figsize=(9.5, 5.4))
y = np.arange(len(ff_names))
bar_cols = [NAVY, BLUE, TEAL, GREEN, "#70AD47", LT_GREY, "#D9D9D9"]
for i, (lo, ba, hi) in enumerate(zip(ff_lows, ff_bases, ff_highs)):
    ax.barh(i, hi - lo, left=lo, height=0.54, color=bar_cols[i], alpha=0.86, edgecolor="#333333", linewidth=0.5)
    ax.plot(ba, i, marker="D", color="white", markeredgecolor="#111111", markersize=6, zorder=5)
    ax.text(lo - 2.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#222222")
    ax.text(hi + 2.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#222222")

ax.axvline(curr_p, color=RED, linestyle="--", lw=1.9, label=f"Current Price (Nov 27, 2026): ${curr_p:.2f}")
ax.axvline(targ_p, color="#000000", linestyle="-", lw=2.0, label=f"12M Blended Target Price: ${targ_p:.2f} (HOLD)")

ax.set_yticks(y)
ax.set_yticklabels(ff_names, fontsize=9.5, fontweight="bold")
ax.invert_yaxis()
ax.set_xlim(55, 220)
ax.set_xlabel("Implied Equity Value per Share ($)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax.set_title("Figure 18 — Fortinet (FTNT) Valuation Football Field ($/share)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=9)
ax.grid(axis="x", alpha=0.35, linestyle="--")
finish_fig(fig, ax, "chart_32_valuation_football_field.png", "FTNT Internal Draft Model (Valuation Summary Tab), StockAnalysis & SEC Filings [ASSUMPTION].")
log_chart("chart_32_valuation_football_field.png", "Figure 18 — Valuation Football Field", "Valuation Analysis", "Valuation Summary Tab")


# ==============================================================================
# VERIFY ALL PNGs & WRITE chart_index.txt
# ==============================================================================
lines = [
    "FORTINET, INC. (NASDAQ: FTNT) — INITIATING COVERAGE CHART INDEX",
    "Generated: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — INTERNAL ANALYST REVIEW ONLY",
    "=" * 95,
    f"Total Generated Charts: {len(index_entries)}",
    "",
]
for idx, (fname, title, section, source) in enumerate(index_entries, start=1):
    p = OUT_DIR / fname
    with Image.open(p) as im:
        w_px, h_px = im.size
    kb = p.stat().st_size / 1024.0
    assert kb > 30, f"Chart {fname} suspiciously small ({kb:.1f} KB)"
    lines.append(f"{idx:02d}. {fname} | {title} | Section: {section} | {w_px}x{h_px}px ({kb:.0f} KB) | Source: {source}")

lines += [
    "",
    "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Customer Cohort Retention / NDR Waterfall: Fortinet does not disclose net dollar retention (NDR) or annual customer cohorts in SEC 10-K/10-Q filings.",
    "- Private Funding Rounds / Pre-IPO Cap Table: Not applicable (FTNT has been public since November 2009).",
    "- Street Consensus Target Distribution Histogram: Individual broker distribution data not available in free primary feeds (aggregate consensus mean $144.68 / 43 analysts cited in prose).",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"SUCCESS: Generated and verified {len(index_entries)} publication-grade 300 DPI charts + chart_index.txt")
