#!/usr/bin/env python3
"""
Task 4: Generate 20 institutional-grade 300 DPI PNG charts + chart_index.txt
for Regeneron Pharmaceuticals, Inc. (NASDAQ: REGN).

Every data point is extracted directly from:
  - research/companies/REGN/models/REGN_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/REGN/data/market_data.json (Yahoo Finance as of 2026-11-27)
  - Primary SEC filings (FY2025 10-K, Q3 2026 10-Q / 8-K)
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
from datetime import datetime
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/REGN/models/REGN_Financial_Model_2026-11-30.xlsx"
MKT_PATH = REPO_ROOT / "research/companies/REGN/data/market_data.json"
OUT_DIR = REPO_ROOT / "research/companies/REGN/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Blue/Slate Palette (Calibri / DejaVu Sans fallback, clean 300 DPI)
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "font.size": 9.5,
    "axes.titlesize": 11.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
})

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
SKY = "#9DC3E6"
TEAL = "#2A9D8F"
GOLD = "#D99B26"
CORAL = "#C0504D"
SLATE = "#595959"
GREY = "#A6A6A6"
DARK = "#172538"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

with open(MKT_PATH) as f:
    mkt = json.load(f)

YEARS_8 = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
COLS_8 = [2, 3, 4, 6, 7, 8, 9, 10]  # skip LTM col 5 for annual time-series
YEARS_FC = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
COLS_FC = [6, 7, 8, 9, 10]

def get_series(ws, row, cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def add_footer(fig, source_text: str):
    fig.text(0.01, -0.02, f"Source: {source_text} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color="#666666", style="italic")

def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.6)
    ax.set_axisbelow(True)

chart_log: list[tuple[str, str, str]] = []

def save_chart(fig, fname: str, title: str, section: str):
    out = OUT_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18)
    plt.close(fig)
    chart_log.append((fname, title, section))
    print(f"Generated {fname}")


# ==============================================================================
# CHART 01: 1-Year Stock Price & Volume + Target Price Overlay (Tear Sheet Fig 1)
# ==============================================================================
regn_1y = [x for x in mkt["REGN_1Y_history"] if x["date"] <= "2026-11-27"]
dates_1y = [datetime.strptime(x["date"], "%Y-%m-%d") for x in regn_1y]
px_1y = [x["close"] for x in regn_1y]
vol_1y = [x["volume"] / 1e6 for x in regn_1y]
tgt_px = float(ws_val["B15"].value)
cur_px = float(ws_val["B7"].value)

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(7.6, 4.4), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
ax1.plot(dates_1y, px_1y, color=NAVY, lw=2.0, label="REGN Closing Price")
ax1.fill_between(dates_1y, px_1y, min(px_1y) * 0.96, color=LTBLUE, alpha=0.15)
ax1.axhline(tgt_px, color=TEAL, ls="--", lw=1.4, label=f"12M Price Target: ${tgt_px:,.0f} (+{(tgt_px/cur_px-1)*100:.1f}%)")
ax1.scatter([dates_1y[-1]], [cur_px], color=CORAL, zorder=5, s=40)
ax1.annotate(f"Close: ${cur_px:,.2f}\n(2026-11-27)", xy=(dates_1y[-1], cur_px),
             xytext=(-90, -28), textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK,
             arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.0),
             bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=CORAL, lw=0.8))
ax1.set_title("Regeneron (NASDAQ: REGN) — 1-Year Share Price vs. 12M Target ($1,280)", color=DARK, pad=10)
ax1.set_ylabel("Share Price (USD)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylim(540, 1360)
ax1.legend(loc="upper left", frameon=True, fontsize=8.5)
clean_ax(ax1)

ax2.bar(dates_1y, vol_1y, color=LTBLUE, alpha=0.65, width=1.4)
ax2.set_ylabel("Vol (M)")
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
clean_ax(ax2)
add_footer(fig, "Yahoo Finance (as of 2026-11-27); REGN Financial Model")
save_chart(fig, "chart_01_stock_price_1y.png", "REGN 1-Year Share Price & Volume vs. 12M Price Target", "Executive Summary / Tear Sheet")

# ==============================================================================
# CHART 02: 1-Year Relative Performance (REGN vs. S&P 500 & IBB Biotech ETF)
# ==============================================================================
sp_map = {x["date"]: x["close"] for x in mkt["^GSPC_1Y_history"]}
ibb_map = {x["date"]: x["close"] for x in mkt["IBB_1Y_history"]}
common_dates = [x["date"] for x in regn_1y if x["date"] in sp_map and x["date"] in ibb_map]
cd_dt = [datetime.strptime(d, "%Y-%m-%d") for d in common_dates]
r_map = {x["date"]: x["close"] for x in regn_1y}
r_idx = [100 * r_map[d] / r_map[common_dates[0]] for d in common_dates]
sp_idx = [100 * sp_map[d] / sp_map[common_dates[0]] for d in common_dates]
ibb_idx = [100 * ibb_map[d] / ibb_map[common_dates[0]] for d in common_dates]

fig, ax = plt.subplots(figsize=(7.6, 4.0))
ax.plot(cd_dt, r_idx, color=NAVY, lw=2.2, label=f"REGN ({r_idx[-1]-100:+.1f}%)")
ax.plot(cd_dt, ibb_idx, color=TEAL, lw=1.6, ls="--", label=f"IBB Biotech ETF ({ibb_idx[-1]-100:+.1f}%)")
ax.plot(cd_dt, sp_idx, color=GREY, lw=1.5, ls=":", label=f"S&P 500 ({sp_idx[-1]-100:+.1f}%)")
ax.axhline(100, color="#999999", lw=0.8)
ax.set_title("1-Year Indexed Price Performance: REGN vs. IBB & S&P 500 (Base = 100)", color=DARK)
ax.set_ylabel("Indexed Performance (Base = 100)")
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.legend(loc="upper left", frameon=True, fontsize=8.5)
clean_ax(ax)
add_footer(fig, "Yahoo Finance daily closes through 2026-11-27")
save_chart(fig, "chart_02_relative_performance_1y.png", "1-Year Relative Performance: REGN vs. IBB & S&P 500", "Executive Summary / Market Context")

# ==============================================================================
# CHART 03 (CORE PRIORITY ⭐): Revenue by Product/Collaboration Line (Stacked Area)
# ==============================================================================
s_sanofi = [v / 1000 for v in get_series(ws_rev, 30, COLS_8)]
s_eylea_us = [(a + b) / 1000 for a, b in zip(get_series(ws_rev, 21, COLS_8), get_series(ws_rev, 22, COLS_8))]
s_libtayo = [(a + b) / 1000 for a, b in zip(get_series(ws_rev, 24, COLS_8), get_series(ws_rev, 25, COLS_8))]
s_bayer = [v / 1000 for v in get_series(ws_rev, 31, COLS_8)]
s_other = [(a + b + c + d + e) / 1000 for a, b, c, d, e in zip(
    get_series(ws_rev, 26, COLS_8), get_series(ws_rev, 27, COLS_8),
    get_series(ws_rev, 28, COLS_8), get_series(ws_rev, 32, COLS_8), get_series(ws_rev, 34, COLS_8))]
tot_rev_b = [v / 1000 for v in get_series(ws_rev, 35, COLS_8)]

fig, ax = plt.subplots(figsize=(7.8, 4.4))
x = np.arange(len(YEARS_8))
ax.stackplot(
    x, s_sanofi, s_eylea_us, s_libtayo, s_bayer, s_other,
    labels=["Sanofi Collab. (Dupixent/Kevzara + FY26 $1B Upfront)", "U.S. EYLEA Franchise (HD + 2mg)",
            "Libtayo (Global PD-1)", "Bayer Collab. (Ex-U.S. EYLEA)", "Other Products, Launches & Other Rev."],
    colors=[NAVY, BLUE, TEAL, GOLD, SKY], alpha=0.92
)
ax.axvline(2.5, color=DARK, ls="--", lw=1.0, alpha=0.7)
ax.text(2.55, 25.2, "Forecast [ASSUMPTION] →", fontsize=8, color=DARK, style="italic")
for xi, tv in zip(x, tot_rev_b):
    ax.text(xi, tv + 0.55, f"${tv:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
ax.set_xticks(x)
ax.set_xticklabels(YEARS_8)
ax.set_ylabel("Consolidated GAAP Revenue ($ Billions)")
ax.set_ylim(0, 29.5)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Regeneron Consolidated GAAP Revenue Mix by Franchise (FY2023A–FY2030E)", color=DARK)
ax.legend(loc="upper left", fontsize=7.8, frameon=True)
clean_ax(ax)
add_footer(fig, "FY2025 10-K, Q3 2026 10-Q, REGN Financial Model (Base Case [ASSUMPTION])")
save_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "Consolidated GAAP Revenue by Product & Collaboration (Stacked Area)", "Revenue Model & Forecasts")

# ==============================================================================
# CHART 04 (CORE PRIORITY ⭐): Revenue by Geography (Stacked Bar, U.S. vs ROW)
# ==============================================================================
geo_us = [v / 1000 for v in get_series(ws_rev, 40, COLS_8)]
geo_row = [v / 1000 for v in get_series(ws_rev, 41, COLS_8)]

fig, ax = plt.subplots(figsize=(7.6, 4.3))
w = 0.58
ax.bar(x, geo_us, width=w, color=NAVY, label="United States — Attributed Revenue")
ax.bar(x, geo_row, width=w, bottom=geo_us, color=LTBLUE, label="Rest of World (ROW) — Attributed Revenue")
ax.axvline(2.5, color=DARK, ls="--", lw=1.0, alpha=0.7)
for xi, u, r_v in zip(x, geo_us, geo_row):
    tot = u + r_v
    ax.text(xi, u / 2, f"{u/tot*100:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
    ax.text(xi, u + r_v / 2, f"{r_v/tot*100:.0f}%", ha="center", va="center", color=DARK, fontsize=7.8, fontweight="bold")
    ax.text(xi, tot + 0.45, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
ax.set_xticks(x)
ax.set_xticklabels(YEARS_8)
ax.set_ylabel("Consolidated GAAP Revenue ($ Billions)")
ax.set_ylim(0, 29.5)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Consolidated GAAP Revenue by Geographic Attribution: U.S. vs. ROW (FY2023A–FY2030E)", color=DARK)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)
clean_ax(ax)
add_footer(fig, "FY2025 10-K/Q3 2026 10-Q Table 5 Geographic Mix & REGN Financial Model [ASSUMPTION]")
save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Consolidated Revenue by Geographic Attribution (U.S. vs. ROW)", "Revenue Model & Forecasts")

# ==============================================================================
# CHART 05: Global Dupixent End-Market Sales vs. REGN Sanofi Collaboration Rev
# ==============================================================================
dupi_g = [v / 1000 for v in get_series(ws_rev, 5, COLS_8)]
san_net_pct = [v * 100 for v in get_series(ws_rev, 17, COLS_8)]
san_col_b = [v / 1000 for v in get_series(ws_rev, 16, COLS_8)]

fig, ax1 = plt.subplots(figsize=(7.6, 4.3))
w = 0.36
ax1.bar(x - w/2, dupi_g, width=w, color=NAVY, label="Global Dupixent Net Sales (Sanofi Recorded, $B)")
ax1.bar(x + w/2, san_col_b, width=w, color=TEAL, label="REGN Sanofi Collaboration Revenue ($B)")
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_8)
ax1.set_ylabel("USD Billions")
ax1.set_ylim(0, 40)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax2 = ax1.twinx()
ax2.plot(x, san_net_pct, color=GOLD, marker="o", lw=2.2, label="Net Profit Share % of Dupixent+Kevzara")
ax2.set_ylabel("REGN Net Profit Share (%)")
ax2.set_ylim(20, 48)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)
for xi, pct in zip(x, san_net_pct):
    ax2.text(xi, pct + 1.1, f"{pct:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color="#9A6B00")
ax1.annotate("Dev. Balance\nRepaid Q2 '26!", xy=(3, 35.8), xytext=(1.7, 34.5),
             fontsize=8, fontweight="bold", color=CORAL,
             arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.2))
ax1.set_title("Dupixent Global Scale & Post-Development-Balance Sanofi Profit Inflection", color=DARK)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=7.8, frameon=True)
clean_ax(ax1)
add_footer(fig, "FY2025 10-K, Q3 2026 8-K Table 4–5, REGN Financial Model [ASSUMPTION]")
save_chart(fig, "chart_05_dupixent_sanofi_bridge.png", "Global Dupixent Sales vs. REGN Sanofi Collaboration Profit Share", "Franchise Deep Dive")

# ==============================================================================
# CHART 06: U.S. EYLEA Franchise Transition (EYLEA HD 8mg vs. Legacy EYLEA 2mg)
# ==============================================================================
ehd = [v / 1000 for v in get_series(ws_rev, 21, COLS_8)]
e2 = [v / 1000 for v in get_series(ws_rev, 22, COLS_8)]
etot = [a + b for a, b in zip(ehd, e2)]
hd_share = [a / t * 100 for a, t in zip(ehd, etot)]

fig, ax1 = plt.subplots(figsize=(7.6, 4.2))
ax1.bar(x, ehd, width=0.55, color=NAVY, label="EYLEA HD (8 mg) — U.S.")
ax1.bar(x, e2, width=0.55, bottom=ehd, color=SKY, label="EYLEA (2 mg) — U.S. (Biosimilar/Vabysmo Erosion)")
for xi, tv in zip(x, etot):
    ax1.text(xi, tv + 0.14, f"${tv:.2f}B", ha="center", fontsize=8, fontweight="bold", color=DARK)
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_8)
ax1.set_ylabel("U.S. Net Product Sales ($ Billions)")
ax1.set_ylim(0, 7.0)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
ax2 = ax1.twinx()
ax2.plot(x, hd_share, color=CORAL, marker="s", lw=2.0, label="EYLEA HD Share of U.S. Franchise (%)")
ax2.set_ylabel("EYLEA HD Mix (%)")
ax2.set_ylim(0, 110)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)
ax1.set_title("U.S. EYLEA Franchise Crossover: EYLEA HD (8 mg) Stabilizes Franchise Near ~$4.1B", color=DARK)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8, frameon=True)
clean_ax(ax1)
add_footer(fig, "FY2025 10-K, Q3 2026 10-Q MD&A, REGN Financial Model [ASSUMPTION]")
save_chart(fig, "chart_06_eylea_hd_transition.png", "U.S. EYLEA HD (8 mg) vs. Legacy EYLEA (2 mg) Franchise Crossover", "Franchise Deep Dive")

# ==============================================================================
# CHART 07: Libtayo Global Growth & New Commercial Launches (Oncology / Rare)
# ==============================================================================
lib_us = [v / 1000 for v in get_series(ws_rev, 24, COLS_8)]
lib_row = [v / 1000 for v in get_series(ws_rev, 25, COLS_8)]
new_l = [v / 1000 for v in get_series(ws_rev, 28, COLS_8)]

fig, ax = plt.subplots(figsize=(7.6, 4.2))
ax.bar(x, lib_us, width=0.55, color=NAVY, label="Libtayo — U.S.")
ax.bar(x, lib_row, width=0.55, bottom=lib_us, color=LTBLUE, label="Libtayo — ROW")
ax.bar(x, new_l, width=0.55, bottom=[a + b for a, b in zip(lib_us, lib_row)], color=TEAL,
       label="New Launches (Lynozyfic, Pasatru, Cemdisiran, Ordspono)")
for xi, a, b, c in zip(x, lib_us, lib_row, new_l):
    tot = a + b + c
    ax.text(xi, tot + 0.12, f"${tot:.2f}B", ha="center", fontsize=8, fontweight="bold", color=DARK)
ax.set_xticks(x)
ax.set_xticklabels(YEARS_8)
ax.set_ylabel("Net Product Sales ($ Billions)")
ax.set_ylim(0, 6.2)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
ax.set_title("Diversification Engine: Libtayo & New Commercial Launches Scale Past $5B by FY30E", color=DARK)
ax.legend(loc="upper left", fontsize=8, frameon=True)
clean_ax(ax)
add_footer(fig, "FY2025 10-K, Q3 2026 10-Q, REGN Financial Model [ASSUMPTION]")
save_chart(fig, "chart_07_libtayo_new_launches.png", "Libtayo Global Expansion & New Commercial Launches Trajectory", "Franchise Deep Dive")

# ==============================================================================
# CHART 08: Consolidated Revenue Growth & Profitability Margin Expansion
# ==============================================================================
gm_s = [v * 100 for v in get_series(ws_is, 13, COLS_8)]
ebit_m = [v * 100 for v in get_series(ws_is, 21, COLS_8)]
ebitda_m = [v * 100 for v in get_series(ws_is, 38, COLS_8)]
ni_m = [v * 100 for v in get_series(ws_is, 30, COLS_8)]

fig, ax = plt.subplots(figsize=(7.6, 4.2))
ax.plot(x, gm_s, color=NAVY, marker="o", lw=2.0, label="Consolidated Gross Margin %")
ax.plot(x, ebitda_m, color=TEAL, marker="s", lw=2.2, label="GAAP EBITDA Margin % (SBC Expensed)")
ax.plot(x, ebit_m, color=BLUE, marker="^", lw=2.2, label="GAAP EBIT Margin % (SBC Expensed)")
ax.plot(x, ni_m, color=GOLD, marker="D", lw=1.8, ls="--", label="GAAP Net Margin %")
ax.axvline(2.5, color=SLATE, ls="--", lw=1.0, alpha=0.6)
for xi, em in zip(x, ebit_m):
    ax.text(xi, em - 4.2, f"{em:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
ax.set_xticks(x)
ax.set_xticklabels(YEARS_8)
ax.set_ylabel("Margin (% of Total Revenue)")
ax.set_ylim(15, 98)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Regeneron GAAP Profitability Inflection: +1,890 bps EBIT Margin Expansion (FY25A–FY30E)", color=DARK)
ax.legend(loc="center left", fontsize=8, frameon=True)
clean_ax(ax)
add_footer(fig, "FY2025 10-K, REGN Financial Model (Base Case [ASSUMPTION])")
save_chart(fig, "chart_08_margin_expansion.png", "GAAP Margin Trajectory: Gross, EBITDA, EBIT & Net Margins", "Financial Analysis")

# ==============================================================================
# CHART 09: R&D Investment Intensity & Stock-Based Compensation Discipline
# ==============================================================================
rd_b = [v / 1000 for v in get_series(ws_is, 15, COLS_8)]
sbc_b = [v / 1000 for v in get_series(ws_is, 39, COLS_8)]
rd_pct = [r / t * 100 for r, t in zip(rd_b, tot_rev_b)]
sbc_pct = [s / t * 100 for s, t in zip(sbc_b, tot_rev_b)]

fig, ax1 = plt.subplots(figsize=(7.6, 4.2))
w = 0.36
ax1.bar(x - w/2, rd_b, width=w, color=NAVY, label="GAAP R&D Expense ($B)")
ax1.bar(x + w/2, sbc_b, width=w, color=CORAL, label="Total SBC Expense ($B, Expensed in EBIT)")
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_8)
ax1.set_ylabel("Expense ($ Billions)")
ax1.set_ylim(0, 10.2)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax2 = ax1.twinx()
ax2.plot(x, rd_pct, color=BLUE, marker="o", lw=2.0, label="R&D % of Revenue")
ax2.plot(x, sbc_pct, color=GOLD, marker="s", lw=1.8, ls="--", label="SBC % of Revenue")
ax2.set_ylabel("% of Total Revenue")
ax2.set_ylim(0, 52)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)
for xi, rp in zip(x, rd_pct):
    ax2.text(xi, rp + 1.5, f"{rp:.1f}%", ha="center", fontsize=7.8, color=BLUE, fontweight="bold")
ax1.set_title("Sustained Organic R&D Engine (~$7B–$8.3B/yr) & SBC Operating Leverage", color=DARK)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=7.8, frameon=True)
clean_ax(ax1)
add_footer(fig, "FY2025 10-K, Q3 2026 8-K Guidance, REGN Financial Model [ASSUMPTION]")
save_chart(fig, "chart_09_rd_and_sbc_intensity.png", "R&D Intensity & Stock-Based Compensation as % of Revenue", "Financial Analysis")

# ==============================================================================
# CHART 10: GAAP vs. Non-GAAP Diluted EPS Trajectory (Reconciled Explicitly)
# ==============================================================================
eps_g = get_series(ws_is, 34, COLS_8)
eps_ng = get_series(ws_is, 43, COLS_8)

fig, ax = plt.subplots(figsize=(7.6, 4.2))
w = 0.36
ax.bar(x - w/2, eps_g, width=w, color=NAVY, label="GAAP Diluted EPS (SBC Strictly Expensed)")
ax.bar(x + w/2, eps_ng, width=w, color=LTBLUE, label="Non-GAAP Diluted EPS (Memo: Ex-SBC/Amort/EqGain)")
for xi, g, ng in zip(x, eps_g, eps_ng):
    ax.text(xi - w/2, g + 1.8, f"${g:.1f}", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)
    ax.text(xi + w/2, ng + 1.8, f"${ng:.1f}", ha="center", fontsize=7.2, color=SLATE)
ax.set_xticks(x)
ax.set_xticklabels(YEARS_8)
ax.set_ylabel("Diluted EPS (USD / Share)")
ax.set_ylim(0, 140)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax.set_title("GAAP vs. Non-GAAP Diluted EPS Trajectory (FY25A–FY30E GAAP EPS CAGR: +21.6%)", color=DARK)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
clean_ax(ax)
add_footer(fig, "FY2025 10-K, Q3 2026 8-K Table 3, REGN Financial Model [ASSUMPTION]")
save_chart(fig, "chart_10_gaap_vs_nongaap_eps.png", "GAAP vs. Non-GAAP Diluted EPS Trajectory", "Financial Analysis")

# ==============================================================================
# CHART 11: Operating Cash Flow, CapEx & Free Cash Flow Conversion
# ==============================================================================
cfo_b = [v / 1000 for v in get_series(ws_cf, 16, COLS_8)]
capex_b = [abs(v) / 1000 for v in get_series(ws_cf, 20, COLS_8)]
fcf_b = [v / 1000 for v in get_series(ws_cf, 36, COLS_8)]
fcf_m = [f / t * 100 for f, t in zip(fcf_b, tot_rev_b)]

fig, ax1 = plt.subplots(figsize=(7.6, 4.2))
w = 0.28
ax1.bar(x - w, cfo_b, width=w, color=NAVY, label="Operating Cash Flow (CFO, $B)")
ax1.bar(x, fcf_b, width=w, color=TEAL, label="Levered Free Cash Flow ($B)")
ax1.bar(x + w, capex_b, width=w, color=GREY, label="Capital Expenditures ($B)")
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_8)
ax1.set_ylabel("USD Billions")
ax1.set_ylim(0, 14.5)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=GOLD, marker="o", lw=2.0, label="Levered FCF Margin (%)")
ax2.set_ylabel("FCF Margin (%)")
ax2.set_ylim(0, 55)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)
for xi, fm in zip(x, fcf_m):
    ax2.text(xi, fm + 1.8, f"{fm:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color="#9A6B00")
ax1.set_title("Cash Generation Machine: Levered FCF Scales from $4.1B (FY25A) to $10.8B (FY30E)", color=DARK)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=7.8, frameon=True)
clean_ax(ax1)
add_footer(fig, "FY2025 10-K Cash Flows, REGN Financial Model [ASSUMPTION]")
save_chart(fig, "chart_11_cash_flow_and_fcf.png", "Operating Cash Flow, CapEx & Levered Free Cash Flow", "Cash Flow & Capital Allocation")

# ==============================================================================
# CHART 12: Capital Allocation — Share Repurchases, Dividends & Diluted Share Count
# ==============================================================================
buyb_b = [abs(v) / 1000 for v in get_series(ws_cf, 27, COLS_8)]
div_b = [abs(v) / 1000 for v in get_series(ws_cf, 28, COLS_8)]
sh_d = get_series(ws_is, 32, COLS_8)

fig, ax1 = plt.subplots(figsize=(7.6, 4.2))
ax1.bar(x, buyb_b, width=0.52, color=NAVY, label="Share Repurchases ($B)")
ax1.bar(x, div_b, width=0.52, bottom=buyb_b, color=TEAL, label="Cash Dividends Paid ($B)")
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_8)
ax1.set_ylabel("Capital Returned ($ Billions)")
ax1.set_ylim(0, 5.8)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
ax2 = ax1.twinx()
ax2.plot(x, sh_d, color=CORAL, marker="o", lw=2.2, label="GAAP Weighted-Avg Diluted Shares (M)")
ax2.set_ylabel("Diluted Shares (Millions)")
ax2.set_ylim(90, 120)
ax2.spines["top"].set_visible(False)
for xi, sh in zip(x, sh_d):
    ax2.text(xi, sh + 1.0, f"{sh:.1f}M", ha="center", fontsize=7.8, fontweight="bold", color=CORAL)
ax1.set_title("Shareholder Capital Returns: ~$20.5B Cumulative Buybacks & Dividends (FY26E–FY30E)", color=DARK)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8, frameon=True)
clean_ax(ax1)
add_footer(fig, "FY2025 10-K, Q3 2026 10-Q Note 9, REGN Financial Model [ASSUMPTION]")
save_chart(fig, "chart_12_capital_allocation_buybacks.png", "Share Repurchases, Dividends & Diluted Share Count Reduction", "Cash Flow & Capital Allocation")

# ==============================================================================
# CHART 13: Fortress Balance Sheet — Cash & Marketable Securities vs. Gross Debt
# ==============================================================================
bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
bs_lbls = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
xb = np.arange(len(bs_lbls))
tot_cash_b = [v / 1000 for v in get_series(ws_bs, 39, bs_cols)]
tot_debt_b = [v / 1000 for v in get_series(ws_bs, 40, bs_cols)]
net_cash_b = [v / 1000 for v in get_series(ws_bs, 41, bs_cols)]

fig, ax = plt.subplots(figsize=(7.8, 4.2))
w = 0.36
ax.bar(xb - w/2, tot_cash_b, width=w, color=NAVY, label="Total Cash & Marketable Securities ($B)")
ax.bar(xb + w/2, tot_debt_b, width=w, color=CORAL, label="Total Gross Debt (Notes + Finance Lease, $B)")
ax.plot(xb, net_cash_b, color=TEAL, marker="D", lw=2.2, label="Net Cash ($B)")
for xi, nc in zip(xb, net_cash_b):
    ax.text(xi, nc + 1.2, f"${nc:.1f}B", ha="center", fontsize=7.6, fontweight="bold", color=TEAL)
ax.set_xticks(xb)
ax.set_xticklabels(bs_lbls)
ax.set_ylabel("USD Billions")
ax.set_ylim(0, 48)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Fortress Balance Sheet: $16.2B Net Cash Today Expanding Past $40B by FY30E", color=DARK)
ax.legend(loc="upper left", fontsize=8, frameon=True)
clean_ax(ax)
add_footer(fig, "FY2025 10-K, Q3 2026 10-Q Balance Sheet (Excludes $814.6M Private/Fund Equity Inv.)")
save_chart(fig, "chart_13_balance_sheet_net_cash.png", "Fortress Balance Sheet: Cash & Marketable Securities vs. Gross Debt", "Balance Sheet & Liquidity")

# ==============================================================================
# CHART 14: Quarterly Momentum — Q3 2025A vs. Q3 2026A Revenue & Profit Step-Up
# ==============================================================================
q_cats = ["Total Revenue", "Sanofi Collab.", "EYLEA HD (US)", "EYLEA 2mg (US)", "Libtayo (Global)", "GAAP EBIT"]
q3_25 = [3754.3, 1617.0, 430.6, 680.6, 365.2, 1026.8]
q3_26 = [5115.8, 2724.0, 698.8, 399.7, 550.0, 2048.2]
xq = np.arange(len(q_cats))

fig, ax = plt.subplots(figsize=(7.6, 4.1))
w = 0.36
ax.bar(xq - w/2, q3_25, width=w, color=SKY, label="Q3 2025A ($M)")
ax.bar(xq + w/2, q3_26, width=w, color=NAVY, label="Q3 2026A ($M)")
for xi, v5, v6 in zip(xq, q3_25, q3_26):
    chg = (v6 / v5 - 1) * 100
    clr = TEAL if chg >= 0 else CORAL
    ax.text(xi + w/2, v6 + 110, f"{chg:+.0f}%", ha="center", fontsize=8.2, fontweight="bold", color=clr)
ax.set_xticks(xq)
ax.set_xticklabels(q_cats, fontsize=8.5)
ax.set_ylabel("USD Millions")
ax.set_ylim(0, 5900)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax.set_title("Q3 2026 Inflection Snapshot: First Full Quarter Post-Development Balance Payoff", color=DARK)
ax.legend(loc="upper right", fontsize=8.5, frameon=True)
clean_ax(ax)
add_footer(fig, "Regeneron Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed 2026-10-30)")
save_chart(fig, "chart_14_q3_2026_inflection.png", "Q3 2026 vs. Q3 2025 Operating Inflection Snapshot", "Recent Performance")

# ==============================================================================
# CHART 15: Peer Comparison — LTM EV/EBITDA vs. YoY Revenue Growth Scatter
# ==============================================================================
peer_tks = ["VRTX", "AMGN", "GILD", "BIIB", "ABBV", "LLY", "MRK", "BMY", "SNY"]
p_gr, p_eveb, p_fpe, p_em = [], [], [], []
for idx in range(9):
    r = 5 + idx
    p_gr.append(float(ws_comp.cell(r, 8).value) * 100)
    p_eveb.append(float(ws_comp.cell(r, 13).value))
    p_fpe.append(float(ws_comp.cell(r, 14).value))
    p_em.append(float(ws_comp.cell(r, 11).value) * 100)

regn_fy27_eveb = float(ws_dcf["C18"].value) / float(ws_is["G37"].value)  # 88325.4 / 9408.3 = 9.39x
regn_ltm_gr = float(ws_is["E8"].value) * 100  # 17.8%
regn_ltm_eveb = float(ws_comp["M21"].value)   # 16.4x

fig, ax = plt.subplots(figsize=(7.6, 4.3))
ax.scatter(p_gr, p_eveb, s=90, color=LTBLUE, edgecolors=NAVY, lw=1.2, zorder=4, label="Large-Cap Biopharma Peers (LTM)")
for tk, gx, ey in zip(peer_tks, p_gr, p_eveb):
    ax.annotate(tk, (gx, ey), xytext=(5, 4), textcoords="offset points", fontsize=8.5, color=DARK)
ax.scatter([regn_ltm_gr], [regn_ltm_eveb], s=140, color=GOLD, edgecolors=DARK, lw=1.5, marker="D", zorder=5,
           label=f"REGN LTM ({regn_ltm_eveb:.1f}x EV/EBITDA)")
ax.scatter([regn_ltm_gr], [regn_fy27_eveb], s=160, color=CORAL, edgecolors=DARK, lw=1.5, marker="*", zorder=6,
           label=f"REGN FY27E Normalized ({regn_fy27_eveb:.1f}x EV/EBITDA)")
ax.annotate("REGN (LTM)", (regn_ltm_gr, regn_ltm_eveb), xytext=(7, -4), textcoords="offset points", fontsize=8.5, fontweight="bold", color="#8A5A00")
ax.annotate("REGN (FY27E: 9.4x!)", (regn_ltm_gr, regn_fy27_eveb), xytext=(7, -3), textcoords="offset points", fontsize=8.8, fontweight="bold", color=CORAL)
ax.axhline(float(ws_comp["M17"].value), color=SLATE, ls="--", lw=1.0, alpha=0.6, label=f"Peer Median EV/EBITDA ({ws_comp['M17'].value:.1f}x)")
ax.set_xlabel("YoY Revenue Growth (%)")
ax.set_ylabel("EV / EBITDA Multiple (x)")
ax.set_xlim(0, 44)
ax.set_ylim(5, 31)
ax.set_title("Valuation vs. Growth: REGN Trades at 9.4x FY27E EV/EBITDA Despite Top-Tier Growth", color=DARK)
ax.legend(loc="upper left", fontsize=7.8, frameon=True)
clean_ax(ax)
add_footer(fig, "Yahoo Finance (2026-11-27) & REGN Financial Model (EV = $88.3B)")
save_chart(fig, "chart_15_comps_growth_vs_multiple.png", "Peer Valuation vs. Growth: EV/EBITDA vs. Revenue Growth", "Comparable Companies")

# ==============================================================================
# CHART 16: Peer Valuation Multiples Bar Chart (Forward P/E Comparison)
# ==============================================================================
all_tks = peer_tks + ["REGN (FY27E)"]
all_fpe = p_fpe + [float(ws_comp["N21"].value)]
order = np.argsort(all_fpe)
s_tks = [all_tks[i] for i in order]
s_vals = [all_fpe[i] for i in order]
colors_bar = [CORAL if "REGN" in t else (NAVY if t in ("LLY", "VRTX", "ABBV") else LTBLUE) for t in s_tks]

fig, ax = plt.subplots(figsize=(7.6, 4.2))
yb = np.arange(len(s_tks))
ax.barh(yb, s_vals, color=colors_bar, height=0.62)
med_pe = float(ws_comp["N17"].value)
ax.axvline(med_pe, color=DARK, ls="--", lw=1.2, label=f"Peer Median Forward P/E: {med_pe:.1f}x")
for yi, v in zip(yb, s_vals):
    ax.text(v + 0.35, yi, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if "REGN" in s_tks[yi] else "normal", color=DARK)
ax.set_yticks(yb)
ax.set_yticklabels(s_tks, fontsize=8.8)
ax.set_xlabel("Forward P/E Multiple (x)")
ax.set_xlim(0, 31)
ax.set_title("Large-Cap Biopharma Forward P/E Ranking: REGN at 12.9x FY27E GAAP EPS (-26% vs. Median)", color=DARK)
ax.legend(loc="lower right", fontsize=8.5, frameon=True)
clean_ax(ax)
ax.grid(axis="x", alpha=0.6)
ax.grid(axis="y", alpha=0.0)
add_footer(fig, "Yahoo Finance (2026-11-27); REGN FY27E GAAP EPS $76.92 (SBC expensed)")
save_chart(fig, "chart_16_peer_forward_pe_bars.png", "Large-Cap Biopharma Forward P/E Multiple Comparison", "Comparable Companies")

# ==============================================================================
# CHART 17: DCF Unlevered Free Cash Flow & Enterprise-to-Equity Value Bridge
# ==============================================================================
pv_ufcf = float(ws_dcf["C44"].value) / 1000
pv_tv = float(ws_dcf["C48"].value) / 1000
imp_ev = float(ws_dcf["C49"].value) / 1000
debt_d = -float(ws_dcf["C13"].value) / 1000
cash_d = (float(ws_dcf["C16"].value) + float(ws_dcf["C17"].value)) / 1000
imp_eq = float(ws_dcf["C55"].value) / 1000

steps = ["PV of 5Y\nUFCFs", "PV of\nTerminal Val.", "Implied\nEV", "Less:\nGross Debt", "Plus: Cash &\nInvestments", "Implied\nEquity Val."]
vals_w = [pv_ufcf, pv_tv, imp_ev, debt_d, cash_d, imp_eq]
bots_w = [0, pv_ufcf, 0, imp_ev + debt_d, imp_ev + debt_d, 0]
hts_w = [pv_ufcf, pv_tv, imp_ev, abs(debt_d), cash_d, imp_eq]
clrs_w = [BLUE, LTBLUE, NAVY, CORAL, TEAL, DARK]

fig, ax = plt.subplots(figsize=(7.6, 4.3))
xw = np.arange(len(steps))
ax.bar(xw, hts_w, bottom=bots_w, color=clrs_w, width=0.55)
for xi, val, b, h in zip(xw, vals_w, bots_w, hts_w):
    top = b + h
    lbl = f"${val:.1f}B" if val >= 0 else f"-${abs(val):.1f}B"
    ax.text(xi, top + 2.5, lbl, ha="center", fontsize=8.5, fontweight="bold", color=DARK)
ax.annotate(f"= $1,268.05 / sh\n(106.13M dil. sh)", xy=(5, imp_eq * 0.5), ha="center", va="center",
            fontsize=8.2, fontweight="bold", color="white")
ax.set_xticks(xw)
ax.set_xticklabels(steps, fontsize=8.5)
ax.set_ylabel("USD Billions")
ax.set_ylim(0, 152)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Base Case DCF Valuation Bridge: Enterprise Value ($117.6B) to Equity Value ($134.6B)", color=DARK)
clean_ax(ax)
add_footer(fig, "REGN Financial Model (DCF Tab: WACC 8.82%, g 2.00%, Mid-Year t=4.5; Cash incl. $814.6M Eq. Inv.)")
save_chart(fig, "chart_17_dcf_valuation_bridge.png", "Base Case DCF Enterprise-to-Equity Valuation Waterfall", "Valuation Analysis")

# ==============================================================================
# CHART 28 (CORE PRIORITY ⭐): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
# ==============================================================================
wacc_ax = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(64, 69)]
g_ax = [float(ws_dcf.cell(63, c).value) * 100 for c in range(3, 8)]
grid_g = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(64, 69)])

fig, ax = plt.subplots(figsize=(7.4, 4.4))
im = ax.imshow(grid_g, cmap="RdYlGn", aspect="auto", vmin=950, vmax=1650)
ax.set_xticks(np.arange(5))
ax.set_yticks(np.arange(5))
ax.set_xticklabels([f"{g:.2f}%" for g in g_ax], fontsize=9)
ax.set_yticklabels([f"{w:.2f}%" for w in wacc_ax], fontsize=9)
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold")
for i in range(5):
    for j in range(5):
        v = grid_g[i, j]
        is_c = (i == 2 and j == 2)
        ax.text(j, i, f"${v:,.1f}", ha="center", va="center",
                fontsize=9.5 if is_c else 8.8,
                fontweight="bold" if is_c else "normal",
                color="black",
                bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=NAVY, lw=2.0) if is_c else None)
cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
cbar.ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
cbar.set_label("Implied Share Price ($)")
ax.set_title("DCF 5×5 Sensitivity Heatmap: Implied Share Price ($) — WACC vs. Terminal Growth (g)", color=DARK, pad=10)
add_footer(fig, "REGN Financial Model (DCF Tab Rows 63–68; Center = $1,268.1; Current Price = $992.14)")
save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate)", "Valuation Sensitivity")

# ==============================================================================
# CHART 29: Secondary 5x5 Sensitivity Heatmap (WACC x FY30E Exit EV/EBITDA)
# ==============================================================================
m_ax = [float(ws_dcf.cell(72, c).value) for c in range(3, 8)]
grid_m = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(73, 78)])

fig, ax = plt.subplots(figsize=(7.4, 4.4))
im = ax.imshow(grid_m, cmap="RdYlGn", aspect="auto", vmin=1050, vmax=1580)
ax.set_xticks(np.arange(5))
ax.set_yticks(np.arange(5))
ax.set_xticklabels([f"{m:.1f}x" for m in m_ax], fontsize=9)
ax.set_yticklabels([f"{w:.2f}%" for w in wacc_ax], fontsize=9)
ax.set_xlabel("FY2030E Terminal Exit EV / EBITDA Multiple", fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold")
for i in range(5):
    for j in range(5):
        v = grid_m[i, j]
        is_c = (i == 2 and j == 2)
        ax.text(j, i, f"${v:,.1f}", ha="center", va="center",
                fontsize=9.5 if is_c else 8.8,
                fontweight="bold" if is_c else "normal",
                color="black",
                bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=NAVY, lw=2.0) if is_c else None)
cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
cbar.ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
cbar.set_label("Implied Share Price ($)")
ax.set_title("DCF 5×5 Sensitivity Heatmap: Implied Share Price ($) — WACC vs. FY30E Exit Multiple", color=DARK, pad=10)
add_footer(fig, "REGN Financial Model (DCF Tab Rows 72–77; Strict EOY t=5.0; Center = $1,348.1)")
save_chart(fig, "chart_29_dcf_exit_mult_heatmap.png", "DCF 5x5 Sensitivity Heatmap (WACC vs. Exit EV/EBITDA Multiple)", "Valuation Sensitivity")

# ==============================================================================
# CHART 30: Bear / Base / Bull Scenario Comparison & Risk/Reward Asymmetry
# ==============================================================================
scen_names = ["Bear Case\n(20% Prob.)", "Current Price\n(2026-11-27)", "Base Case\n(60% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
scen_vals = [895.0, cur_px, 1280.0, 1307.0, 1800.0]
scen_clrs = [CORAL, GREY, NAVY, BLUE, TEAL]

fig, ax = plt.subplots(figsize=(7.6, 4.2))
xs = np.arange(len(scen_names))
bars = ax.bar(xs, scen_vals, width=0.52, color=scen_clrs)
ax.axhline(cur_px, color=DARK, ls="--", lw=1.1, alpha=0.7)
for xi, v in zip(xs, scen_vals):
    chg = (v / cur_px - 1) * 100
    lbl = f"${v:,.0f}\n({chg:+.1f}%)" if xi != 1 else f"${v:,.2f}"
    ax.text(xi, v + 30, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
ax.set_xticks(xs)
ax.set_xticklabels(scen_names, fontsize=8.5)
ax.set_ylabel("Implied Share Price (USD)")
ax.set_ylim(0, 2080)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Scenario Valuation Payoff: Asymmetric ~3.2:1 Bull-to-Bear Risk/Reward Profile", color=DARK)
clean_ax(ax)
add_footer(fig, "REGN Financial Model (Scenarios & Valuation Summary Tabs; Live Case 1/2/3 Toggle)")
save_chart(fig, "chart_30_scenario_payoff.png", "Bear / Base / Bull Scenario Valuation Payoff & Expected Value", "Scenario Analysis")

# ==============================================================================
# CHART 32 (CORE PRIORITY ⭐): Valuation Football Field (Horizontal Range Chart)
# ==============================================================================
ff_labels = [
    "DCF — Perpetuity Growth (50% wt)",
    "DCF — Exit EV/EBITDA (25% wt)",
    "Trading Comps — FY27E EV/EBITDA (15%)",
    "Trading Comps — FY27E GAAP P/E (10%)",
    "Street Consensus Targets (0% ref.)",
    "52-Week Trading Range (0% ref.)",
]
ff_rows = [22, 23, 24, 25, 27, 26]
ff_low = [float(ws_val.cell(r, 2).value) for r in ff_rows]
ff_base = [float(ws_val.cell(r, 3).value) for r in ff_rows]
ff_high = [float(ws_val.cell(r, 4).value) for r in ff_rows]

fig, ax = plt.subplots(figsize=(7.8, 4.5))
yff = np.arange(len(ff_labels))[::-1]
bar_clrs = [NAVY, BLUE, TEAL, LTBLUE, GREY, "#BFBFBF"]
for yi, lo, bs, hi, clr in zip(yff, ff_low, ff_base, ff_high, bar_clrs):
    ax.barh(yi, hi - lo, left=lo, height=0.52, color=clr, alpha=0.88, edgecolor=DARK, lw=0.6)
    ax.scatter([bs], [yi], color="white", edgecolors=DARK, s=45, zorder=5, lw=1.2)
    ax.text(lo - 15, yi, f"${lo:,.0f}", ha="right", va="center", fontsize=8, color=DARK)
    ax.text(hi + 15, yi, f"${hi:,.0f}", ha="left", va="center", fontsize=8, color=DARK)
ax.axvline(cur_px, color=CORAL, ls="--", lw=1.6, label=f"Current Price: ${cur_px:,.2f}")
ax.axvline(tgt_px, color=TEAL, ls="-", lw=1.8, label=f"12M Price Target: ${tgt_px:,.0f} (+29.0%)")
ax.set_yticks(yff)
ax.set_yticklabels(ff_labels, fontsize=8.5)
ax.set_xlabel("Implied Share Price (USD)")
ax.set_xlim(460, 1620)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Regeneron (REGN) — Valuation Football Field & 12-Month Target Reconciliation", color=DARK)
ax.legend(loc="lower right", fontsize=8.5, frameon=True)
clean_ax(ax)
ax.grid(axis="x", alpha=0.6)
ax.grid(axis="y", alpha=0.0)
add_footer(fig, "REGN Financial Model (Valuation Summary Tab; Blended Unrounded = $1,277.56 -> Target $1,280)")
save_chart(fig, "chart_32_valuation_football_field.png", "Valuation Football Field Across All Methodologies", "Valuation Summary")

# ==============================================================================
# Write chart_index.txt documenting all 20 charts + justified omissions
# ==============================================================================
idx_lines = [
    "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — CHART INDEX",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 | DPI: 300 | Status: DRAFT",
    "=" * 86,
    f"Total Charts Generated: {len(chart_log)} (All 4 Core Priority Charts Included: chart_03, chart_04, chart_28, chart_32)",
    "",
]
for i, (fn, ttl, sec) in enumerate(chart_log, start=1):
    idx_lines.append(f"{i:2d}. {fn:<46s} | {sec:<30s} | {ttl}")

idx_lines.extend([
    "",
    "Documented Omissions (No-Fabrication Compliance per initiating-coverage Task 4):",
    "- Customer/Patient Cohort Retention Curves: Not disclosed in primary SEC 10-K/10-Q filings; omitted rather than estimated.",
    "- Private Venture Funding History: Regeneron has been public since 1991 (NASDAQ: REGN); N/A.",
    "- Precedent M&A Transaction Multiples Chart: Assigned 0% valuation weight (mega-cap founder-led standalone thesis); omitted.",
])
(OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
print(f"\nWrote {OUT_DIR / 'chart_index.txt'} ({len(chart_log)} charts logged).")
