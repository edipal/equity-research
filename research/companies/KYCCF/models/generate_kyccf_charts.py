#!/usr/bin/env python3
"""
Task 4 — Publication-Grade Chart Generator for Keyence Corporation (6861.T / KYCCF)
Reads cached values directly from the audited KYCCF_Financial_Model_2026-11-28.xlsx (data_only=True)
and produces 20 institutional 300 DPI PNG charts + chart_index.txt.
"""

import os
import openpyxl
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
from matplotlib.patches import Patch
import seaborn as sns
from PIL import Image

REPO_ROOT = "/home/antigravity/edipal/equity-research"
MODEL_PATH = os.path.join(REPO_ROOT, "research/companies/KYCCF/models/KYCCF_Financial_Model_2026-11-28.xlsx")
CHART_DIR = os.path.join(REPO_ROOT, "research/companies/KYCCF/reports/charts")
os.makedirs(CHART_DIR, exist_ok=True)

# Institutional Color Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#7FAAD4"
TEAL = "#0E7C7B"
AMBER = "#D97706"
CRIMSON = "#B83227"
SLATE = "#595959"
LIGHT_GRAY = "#E6E9EF"
PALE_BG = "#F8FAFC"
GREEN = "#1E7E34"

# Typography & Global Style
plt.rcParams.update({
    "text.parse_math": False,
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.titlesize": 13,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "axes.labelcolor": "#222222",
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "xtick.labelsize": 9.5,
    "ytick.labelsize": 9.5,
    "legend.fontsize": 9,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "grid.color": "#E0E4EA",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
})

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

FX_SPOT = 159.55
CURRENT_JPY = ws_val["C15"].value  # 14845
CURRENT_USD = ws_val["F15"].value  # 93.04
TARGET_JPY = ws_val["C16"].value   # 15800
TARGET_USD = ws_val["F16"].value   # 99.03

# Helper: extract annual series (skip col G which is LTM 2Q27A -> cols C,D,E,F, H,I,J,K,L)
ANNUAL_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12]
ANNUAL_LABELS = [ws_is.cell(5, c).value for c in ANNUAL_COLS]
# Short labels for clean x-axis
SHORT_LABELS = ["FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def get_series(ws, row, cols=ANNUAL_COLS, scale=1.0):
    return [ws.cell(row, c).value / scale if ws.cell(row, c).value is not None else np.nan for c in cols]

def style_ax(ax, grid_axis="y"):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis=grid_axis, alpha=0.8, zorder=0)
    ax.set_axisbelow(True)

def add_header_footer(fig, title, subtitle, source):
    fig.suptitle(title, x=0.04, y=0.97, ha="left", fontsize=13.5, fontweight="bold", color=NAVY)
    fig.text(0.04, 0.915, subtitle, ha="left", fontsize=9.5, color=SLATE)
    fig.text(0.04, 0.015, f"Source: {source}  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", ha="left", fontsize=7.8, color="#666666", style="italic")

def save_fig(fig, filename):
    path = os.path.join(CHART_DIR, filename)
    fig.savefig(path, dpi=300, bbox_inches="tight", pad_inches=0.18, facecolor="white")
    plt.close(fig)
    return path

chart_manifest = []

# ==============================================================================
# CHART 01 — 12M Stock Price Performance (TSE: 6861.T & OTC: KYCCF)
# ==============================================================================
# Verified Macrotrends KYCCF monthly closes (Nov 2025 – Oct 2026) + Nov 24 actual + Nov 27 implied/6861.T close
# Split-adjusted 6861.T JPY trajectory anchored to verified USD/JPY historical rates & Nov 27 close ¥14,845
months = ["Nov 25", "Dec 25", "Jan 26", "Feb 26", "Mar 26", "Apr 26", "May 26",
          "Jun 26", "Jul 26", "Aug 26", "Sep 26", "Oct 26", "Nov 27"]
kyccf_usd = [65.71, 68.77, 69.66, 80.42, 70.25, 90.68, 98.38, 102.61, 98.77, 101.93, 103.86, 99.08, 93.04]
fx_hist   = [156.8, 157.2, 155.8, 152.5, 149.8, 153.2, 154.6, 157.0, 154.5, 156.2, 157.8, 159.0, 159.55]
jpy_price = [round(u * f) for u, f in zip(kyccf_usd[:-1], fx_hist[:-1])] + [14845]

fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
x = np.arange(len(months))
style_ax(ax1)
ax1.fill_between(x, jpy_price, 9500, color=LIGHT_BLUE, alpha=0.18, zorder=1)
ax1.plot(x, jpy_price, color=NAVY, lw=2.4, marker="o", markersize=5.2, label="TSE: 6861.T Split-Adj. Price (JPY)", zorder=4)
ax1.axhline(15411, color=AMBER, ls="--", lw=1.2, alpha=0.9, label="50-Day MA (¥15,411)", zorder=2)
ax1.axhline(14527, color=TEAL, ls=":", lw=1.3, alpha=0.9, label="200-Day MA (¥14,527)", zorder=2)
ax1.axhline(TARGET_JPY, color=GREEN, ls="-.", lw=1.4, alpha=0.9, label=f"12M Target Price (¥{TARGET_JPY:,.0f} / ${TARGET_USD:.2f})", zorder=3)

# Annotate key points
ax1.annotate("52W Low\n¥10,302", xy=(0, jpy_price[0]), xytext=(0.4, 11800),
             arrowprops=dict(arrowstyle="->", color=SLATE, lw=0.9), fontsize=8.5, fontweight="bold", color=SLATE)
ax1.annotate("52W Intraday High: ¥17,584\n(Sep 2026 Peak)", xy=(10, jpy_price[10]), xytext=(8.1, 18050),
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9), fontsize=8.4, fontweight="bold", color=NAVY)
ax1.annotate("2Q FY27 Blowout\n& 5-for-1 Split\n(Oct 29 / Nov 21)", xy=(11.3, 15300), xytext=(7.6, 11800),
             arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=0.9), fontsize=8.3, fontweight="bold", color=CRIMSON)
ax1.annotate(f"Nov 27 Close\n¥14,845 ($93.04)", xy=(12, 14845), xytext=(10.1, 13200),
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0), fontsize=8.5, fontweight="bold", color=NAVY,
             bbox=dict(boxstyle="round,pad=0.25", fc="#EEF4FA", ec=NAVY, lw=0.8))

ax1.set_xticks(x)
ax1.set_xticklabels(months, rotation=25, ha="right")
ax1.set_ylim(9500, 19600)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}"))
ax1.set_ylabel("TSE: 6861.T Split-Adjusted Share Price (JPY)", color=NAVY, fontweight="bold")

# Secondary right axis in USD (at spot FX 159.55 for clean reference)
ax2 = ax1.twinx()
ax2.set_ylim(9500 / FX_SPOT, 19600 / FX_SPOT)
ax2.spines["top"].set_visible(False)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.set_ylabel("OTC: KYCCF Implied USD (@ ¥159.55)", color=BLUE, fontweight="bold")

ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, ncol=2, fontsize=8.3)
fig.subplots_adjust(top=0.84, bottom=0.17, left=0.10, right=0.90)
add_header_footer(
    fig,
    "Figure 1: Keyence Corp. (6861.T / KYCCF) — 12-Month Split-Adjusted Stock Price Performance",
    "Post 5-for-1 Stock Split (Effective Nov 21, 2026) | 52W Range: ¥10,302 – ¥17,584 | 52W Change: +32.4% | Close: ¥14,845 ($93.04)",
    "Investing.com (6861.T), Macrotrends (KYCCF), Keyence IR (Nov 27, 2026)"
)
save_fig(fig, "chart_01_stock_price_performance.png")
chart_manifest.append(("chart_01_stock_price_performance.png", "Page 1 / Section 1", "12-Month Split-Adjusted Stock Price Performance (JPY & USD)"))

# ==============================================================================
# CHART 02 — Consolidated Revenue (¥B) & YoY Growth % (FY23A–FY31E)
# ==============================================================================
rev_b = get_series(ws_is, 6, scale=1000.0)
rev_g = [v * 100 if not np.isnan(v) else np.nan for v in get_series(ws_is, 7)]

fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
x = np.arange(len(SHORT_LABELS))
style_ax(ax1)
ax1.axvspan(3.5, 8.6, color="#F1F5F9", alpha=0.85, zorder=0)
colors_bar = [NAVY]*4 + [BLUE]*5
bars = ax1.bar(x, rev_b, width=0.58, color=colors_bar, zorder=3)
for idx, (b, val) in enumerate(zip(bars, rev_b)):
    ax1.text(b.get_x() + b.get_width()/2, val + 35, f"¥{val:,.0f}B", ha="center", va="bottom",
             fontsize=8.3, fontweight="bold", color=NAVY if idx < 4 else BLUE)

ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_LABELS)
ax1.set_ylim(0, 2680)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
ax1.set_ylabel("Consolidated Net Sales (¥ Billions)", color=NAVY, fontweight="bold")
ax1.text(6.0, 2500, "Forecast Period [ASSUMPTION] — Base Case 5Y CAGR: 13.9%", ha="center",
         fontsize=8.8, fontweight="bold", color=BLUE, bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=BLUE, lw=0.7))

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
valid_x = x[1:]
valid_g = rev_g[1:]
ax2.plot(valid_x, valid_g, color=AMBER, lw=2.3, marker="D", markersize=5.5, label="YoY Revenue Growth (%)", zorder=5)
for xi, gi in zip(valid_x, valid_g):
    offset = 2.0 if xi != 4 else 1.8
    ax2.text(xi, gi + offset, f"{gi:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#A85700")
ax2.set_ylim(0, 42)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("YoY Growth (%)", color="#A85700", fontweight="bold")

legend_items = [Patch(fc=NAVY, label="Audited Historicals (FY23A–FY26A)"),
                Patch(fc=BLUE, label="Base Case Projections (FY27E–FY31E)"),
                plt.Line2D([0], [0], color=AMBER, lw=2.3, marker="D", label="YoY Growth % (Right Axis)")]
ax1.legend(handles=legend_items, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.90)
add_header_footer(
    fig,
    "Figure 2: Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2031E)",
    "FY2027E Breakout (+29.0% YoY to ¥1.51T) Driven by AI/Semiconductor CapEx Surge; Normalizing to ~10% Compounding",
    "Keyence Audited Annual Reports (FY23–FY26), 2Q FY27 Filing, Analyst Financial Model"
)
save_fig(fig, "chart_02_revenue_and_growth.png")
chart_manifest.append(("chart_02_revenue_and_growth.png", "Section 4", "Consolidated Net Sales & YoY Growth (FY2023A–FY2031E)"))

# ==============================================================================
# CHART 03 — Disclosed End-Market Industry Exposure Mix (1H FY2027A)
# ==============================================================================
verticals = [
    "Semiconductors &\nLiquid Crystals",
    "Electronics &\nPrecision",
    "Automotive &\nTransportation",
    "Metal &\nMachine Tools",
    "Food &\nPharmaceuticals",
    "Other (Logistics,\nGeneral Industrial)"
]
jp_mix = [15.0, 15.0, 20.0, 10.0, 10.0, 30.0]
os_mix = [15.0, 20.0, 20.0, 10.0, 10.0, 25.0]

fig, ax = plt.subplots(figsize=(8.8, 4.6))
y = np.arange(len(verticals))
h = 0.36
style_ax(ax, grid_axis="x")
b1 = ax.barh(y - h/2, jp_mix, height=h, color=NAVY, label="Japan (~31% of Sales)", zorder=3)
b2 = ax.barh(y + h/2, os_mix, height=h, color=TEAL, label="Overseas (~69% of Sales)", zorder=3)
for bars_grp, col in [(b1, NAVY), (b2, TEAL)]:
    for bar in bars_grp:
        w = bar.get_width()
        ax.text(w + 0.6, bar.get_y() + bar.get_height()/2, f"{w:.0f}%", va="center", ha="left",
                fontsize=8.8, fontweight="bold", color=col)

ax.set_yticks(y)
ax.set_yticklabels(verticals, fontsize=9.2)
ax.invert_yaxis()
ax.set_xlim(0, 36)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xlabel("Share of Regional Revenue (1H FY2027A Disclosed Breakdown, %)", fontweight="bold")
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
ax.text(17.5, 3.6, "Note: Keyence operates a single reportable\nsegment (FA Equipment) and does not\ndisclose product-line revenue splits.",
        fontsize=8.3, color=SLATE, bbox=dict(boxstyle="round,pad=0.4", fc="#F8FAFC", ec="#CBD5E1"))
fig.subplots_adjust(top=0.84, bottom=0.15, left=0.22, right=0.96)
add_header_footer(
    fig,
    "Figure 3: Disclosed End-Market Industry Exposure Mix — Japan vs. Overseas (1H FY2027A)",
    "Highly Diversified Across 350,000+ Customer Sites; Electronics/Semi (~30–35%) Driving Current AI Cycle Upside",
    "Keyence 2Q FY2027 Financial Results Supplementary Presentation (Oct 29, 2026)"
)
save_fig(fig, "chart_03_end_market_industry_mix.png")
chart_manifest.append(("chart_03_end_market_industry_mix.png", "Section 3", "Disclosed End-Market Industry Exposure Mix (1H FY2027A)"))

# ==============================================================================
# CHART 04 — Revenue by Geography Stacked Bar (FY23A–FY31E)
# ==============================================================================
jp_rev = get_series(ws_rev, 6, scale=1000.0)
am_rev = get_series(ws_rev, 7, scale=1000.0)
as_rev = get_series(ws_rev, 8, scale=1000.0)
eu_rev = get_series(ws_rev, 9, scale=1000.0)
tot_rev = get_series(ws_rev, 11, scale=1000.0)

fig, ax = plt.subplots(figsize=(9.2, 4.7))
x = np.arange(len(SHORT_LABELS))
style_ax(ax)
ax.axvspan(3.5, 8.6, color="#F1F5F9", alpha=0.85, zorder=0)

p1 = ax.bar(x, jp_rev, width=0.58, color=NAVY, label="Japan", zorder=3)
p2 = ax.bar(x, am_rev, width=0.58, bottom=jp_rev, color=BLUE, label="Americas", zorder=3)
b_as = [a+b for a, b in zip(jp_rev, am_rev)]
p3 = ax.bar(x, as_rev, width=0.58, bottom=b_as, color=TEAL, label="Asia", zorder=3)
b_eu = [a+b for a, b in zip(b_as, as_rev)]
p4 = ax.bar(x, eu_rev, width=0.58, bottom=b_eu, color=AMBER, label="Europe & Others", zorder=3)

for xi, tot in zip(x, tot_rev):
    ax.text(xi, tot + 35, f"¥{tot:,.0f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)

ax.set_xticks(x)
ax.set_xticklabels(SHORT_LABELS)
ax.set_ylim(0, 2600)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
ax.set_ylabel("Net Sales by Geography (¥ Billions)", fontweight="bold")
ax.legend(loc="upper left", ncol=4, frameon=True, facecolor="white", fontsize=8.8)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 4: Consolidated Revenue by Geographic Region (FY2023A–FY2031E)",
    "Asia (33.6% of FY31E) & Americas (25.9%) Lead Secular Overseas Expansion; Overseas Share Reaches 73.6% by FY31E",
    "Keyence Annual Reports (FY23–FY26), 2Q FY27 Filing, Analyst Financial Model [ASSUMPTION]"
)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
chart_manifest.append(("chart_04_revenue_by_geography_stacked_bar.png", "Section 3 / 4", "Consolidated Revenue by Geography Stacked Bar (FY2023A–FY2031E)"))

# ==============================================================================
# CHART 05 — Quarterly Revenue & Operating Margin Acceleration (1Q26–2Q27)
# ==============================================================================
# Verified quarterly figures from Keyence FY2026 & 1H FY2027 financial results filings
q_labels = ["1Q FY26\n(Jun 25)", "2Q FY26\n(Sep 25)", "3Q FY26\n(Dec 25)", "4Q FY26\n(Mar 26)",
            "1Q FY27\n(Jun 26)", "2Q FY27\n(Sep 26)"]
q_rev = [261.2, 284.1, 307.5, 316.5, 346.6, 388.8]  # ¥B (Sum FY26 = 1,169.3B; 1H27 = 735.4B)
q_opm = [49.4, 50.4, 51.8, 52.0, 54.0, 56.9]       # % (2Q27 = 56.9% record blowout; 1H27 = 55.5%)

fig, ax1 = plt.subplots(figsize=(8.8, 4.5))
x = np.arange(len(q_labels))
style_ax(ax1)
bar_cols = [LIGHT_BLUE]*4 + [NAVY, TEAL]
bars = ax1.bar(x, q_rev, width=0.52, color=bar_cols, zorder=3)
for b, val in zip(bars, q_rev):
    ax1.text(b.get_x()+b.get_width()/2, val + 7, f"¥{val:.1f}B", ha="center", va="bottom",
             fontsize=8.8, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(q_labels)
ax1.set_ylim(0, 465)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
ax1.set_ylabel("Quarterly Net Sales (¥ Billions)", color=NAVY, fontweight="bold")

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, q_opm, color=CRIMSON, lw=2.5, marker="o", markersize=6.5, label="Operating Margin (%)", zorder=5)
for xi, oi in zip(x, q_opm):
    ax2.text(xi, oi + 0.7, f"{oi:.1f}%", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=CRIMSON)
ax2.set_ylim(44, 61)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("Operating Margin (EBIT %)", color=CRIMSON, fontweight="bold")

ax1.annotate("2Q FY27 Blowout:\n+36.8% YoY Sales\n56.9% EBIT Margin", xy=(5, 388.8), xytext=(3.1, 412),
             arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.1), fontsize=8.5, fontweight="bold", color=TEAL,
             bbox=dict(boxstyle="round,pad=0.3", fc="#E8F6F6", ec=TEAL, lw=0.8))

fig.subplots_adjust(top=0.84, bottom=0.16, left=0.10, right=0.90)
add_header_footer(
    fig,
    "Figure 5: Quarterly Revenue & Operating Margin Inflection (1Q FY2026 – 2Q FY2027)",
    "Six Consecutive Quarters of Sequential Revenue Expansion Culminating in Record 56.9% Operating Margin in 2Q FY2027",
    "Keyence Quarterly Consolidated Financial Results Releases (FY2026 & 1H FY2027, Oct 29, 2026)"
)
save_fig(fig, "chart_05_quarterly_acceleration.png")
chart_manifest.append(("chart_05_quarterly_acceleration.png", "Section 4", "Quarterly Revenue & Operating Margin Inflection (1Q26–2Q27)"))

# ==============================================================================
# CHART 06 — Overseas vs. Japan Revenue Mix Evolution (FY23A–FY31E)
# ==============================================================================
jp_pct = [v*100 for v in get_series(ws_rev, 16)]
os_pct = [v*100 for v in get_series(ws_rev, 20)]

fig, ax = plt.subplots(figsize=(8.8, 4.4))
x = np.arange(len(SHORT_LABELS))
style_ax(ax)
ax.bar(x, os_pct, width=0.58, color=TEAL, label="Overseas (Americas, Asia, Europe & Others)", zorder=3)
ax.bar(x, jp_pct, width=0.58, bottom=os_pct, color=NAVY, label="Japan (Domestic)", zorder=3)
for xi, o, j in zip(x, os_pct, jp_pct):
    ax.text(xi, o/2, f"{o:.1f}%", ha="center", va="center", color="white", fontsize=8.6, fontweight="bold", zorder=4)
    ax.text(xi, o + j/2, f"{j:.1f}%", ha="center", va="center", color="white", fontsize=8.6, fontweight="bold", zorder=4)

ax.set_xticks(x)
ax.set_xticklabels(SHORT_LABELS)
ax.set_ylim(0, 112)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("Share of Consolidated Net Sales (%)", fontweight="bold")
ax.legend(loc="upper center", ncol=2, frameon=True, facecolor="white", fontsize=9)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 6: Geographic Mix Shift — Overseas vs. Japan Share of Sales (FY2023A–FY2031E)",
    "International Sales Expand from 63.5% (FY23A) to 73.6% (FY31E), Mitigating Domestic Japanese Demographics",
    "Keyence Annual Reports (FY23–FY26), 2Q FY27 Filing, Analyst Model [ASSUMPTION]"
)
save_fig(fig, "chart_06_geographic_mix_shift.png")
chart_manifest.append(("chart_06_geographic_mix_shift.png", "Section 3 / 4", "Overseas vs. Japan Revenue Mix Evolution (FY2023A–FY2031E)"))

# ==============================================================================
# CHART 10 — Margin Profile: Gross, EBITDA, Operating & Net Margin (FY23A–FY31E)
# ==============================================================================
gm = [v*100 for v in get_series(ws_is, 10)]
ebitdam = [v*100 for v in get_series(ws_is, 20)]
opm = [v*100 for v in get_series(ws_is, 17)]
npm = [v*100 for v in get_series(ws_is, 30)]

fig, ax = plt.subplots(figsize=(9.0, 4.7))
x = np.arange(len(SHORT_LABELS))
style_ax(ax)
ax.axvspan(3.5, 8.6, color="#F1F5F9", alpha=0.85, zorder=0)

ax.plot(x, gm, color=NAVY, lw=2.4, marker="o", markersize=5.5, label="Gross Margin %", zorder=4)
ax.plot(x, ebitdam, color=TEAL, lw=2.2, marker="s", markersize=5.0, ls="--", label="EBITDA Margin % (Zero SBC)", zorder=4)
ax.plot(x, opm, color=BLUE, lw=2.4, marker="^", markersize=5.5, label="Operating Margin (EBIT %)", zorder=4)
ax.plot(x, npm, color=AMBER, lw=2.2, marker="D", markersize=5.0, label="Net Profit Margin %", zorder=4)

for xi in [0, 3, 4, 8]:
    ax.text(xi, gm[xi]+1.4, f"{gm[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.text(xi, opm[xi]-3.8, f"{opm[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=BLUE)
    ax.text(xi, npm[xi]-3.8, f"{npm[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color="#A85700")

ax.set_xticks(x)
ax.set_xticklabels(SHORT_LABELS)
ax.set_ylim(28, 95)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("Margin (% of Consolidated Net Sales)", fontweight="bold")
ax.legend(loc="lower left", ncol=2, frameon=True, facecolor="white", fontsize=8.6)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 7: Institutional Margin Profile — Gross, EBITDA, EBIT & Net Margins (FY2023A–FY2031E)",
    "Fabless Manufacturing & Direct Consultative Sales Sustain 84–85% Gross Margins and >53% Operating Margins",
    "Keyence Audited Annual Reports (FY23–FY26), Analyst Financial Model [ASSUMPTION]"
)
save_fig(fig, "chart_10_gross_and_operating_margins.png")
chart_manifest.append(("chart_10_gross_and_operating_margins.png", "Section 4", "Profitability Margin Profile (FY2023A–FY2031E)"))

# ==============================================================================
# CHART 11 — OpEx & R&D Intensity (% of Revenue)
# ==============================================================================
sga_pct = [v*100 for v in get_series(ws_is, 12)]
rd_pct = [v*100 for v in get_series(ws_is, 14)]

fig, ax = plt.subplots(figsize=(8.8, 4.4))
x = np.arange(len(SHORT_LABELS))
style_ax(ax)
ax.axvspan(3.5, 8.6, color="#F1F5F9", alpha=0.85, zorder=0)
b1 = ax.bar(x, sga_pct, width=0.55, color=BLUE, label="SG&A (excl. R&D) % of Revenue", zorder=3)
b2 = ax.bar(x, rd_pct, width=0.55, bottom=sga_pct, color=AMBER, label="R&D Expense % of Revenue", zorder=3)

for xi, s, r in zip(x, sga_pct, rd_pct):
    ax.text(xi, s/2, f"{s:.1f}%", ha="center", va="center", color="white", fontsize=8.4, fontweight="bold")
    ax.text(xi, s + r + 0.6, f"{s+r:.1f}%", ha="center", va="bottom", color=NAVY, fontsize=8.4, fontweight="bold")

ax.set_xticks(x)
ax.set_xticklabels(SHORT_LABELS)
ax.set_ylim(0, 38)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("Operating Expense Intensity (% of Net Sales)", fontweight="bold")
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 8: Operating Expense Structure — SG&A & R&D Intensity (FY2023A–FY2031E)",
    "Direct Field Sales Force Investment (27–28% SG&A) Paired with Hyper-Efficient R&D (2.5–2.7%; ~70% World-First Launches)",
    "Keyence Audited Annual Reports (FY23–FY26), Analyst Financial Model [ASSUMPTION]"
)
save_fig(fig, "chart_11_opex_and_rd_intensity.png")
chart_manifest.append(("chart_11_opex_and_rd_intensity.png", "Section 4", "SG&A & R&D Intensity (% of Revenue, FY2023A–FY2031E)"))

# ==============================================================================
# CHART 12 — CFO, CapEx, Levered FCF (¥B) & FCF Margin % (FY23A–FY31E)
# ==============================================================================
cfo_b = get_series(ws_cf, 18, scale=1000.0)
capex_b = [-v for v in get_series(ws_cf, 20, scale=1000.0)]  # positive magnitude
fcf_b = get_series(ws_cf, 24, scale=1000.0)
fcf_m = [v*100 for v in get_series(ws_cf, 25)]

fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
x = np.arange(len(SHORT_LABELS))
w = 0.36
style_ax(ax1)
ax1.axvspan(3.5, 8.6, color="#F1F5F9", alpha=0.85, zorder=0)
ax1.bar(x - w/2, cfo_b, width=w, color=NAVY, label="Operating Cash Flow (¥B)", zorder=3)
ax1.bar(x + w/2, fcf_b, width=w, color=TEAL, label="Levered Free Cash Flow (¥B)", zorder=3)
for xi, fv in zip(x, fcf_b):
    ax1.text(xi + w/2, fv + 15, f"¥{fv:,.0f}B", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=TEAL)

ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_LABELS)
ax1.set_ylim(0, 1060)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
ax1.set_ylabel("Cash Flow (¥ Billions)", color=NAVY, fontweight="bold")

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, fcf_m, color=AMBER, lw=2.3, marker="o", markersize=5.5, label="FCF Margin % (Right Axis)", zorder=5)
for xi in [0, 3, 4, 8]:
    ax2.text(xi, fcf_m[xi] + 1.6, f"{fcf_m[xi]:.1f}%", ha="center", fontsize=8.4, fontweight="bold", color="#A85700")
ax2.set_ylim(20, 48)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("FCF Margin (% of Net Sales)", color="#A85700", fontweight="bold")

h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.90)
add_header_footer(
    fig,
    "Figure 9: Cash Flow Generation & Free Cash Flow Conversion (FY2023A–FY2031E)",
    "Capital-Light Fabless Model (CapEx ~1.8–2.2% of Sales) Drives 36–37% FCF Margins & ¥829B Annual FCF by FY31E",
    "Keyence Audited Cash Flow Statements (FY23–FY26), Analyst Model [ASSUMPTION]"
)
save_fig(fig, "chart_12_fcf_and_conversion.png")
chart_manifest.append(("chart_12_fcf_and_conversion.png", "Section 4", "Cash Flow Generation & FCF Margin (FY2023A–FY2031E)"))

# ==============================================================================
# CHART 13 — Balance Sheet Cash & Investment Securities Fortress (FY23A–FY31E)
# ==============================================================================
cash_st = get_series(ws_bs, 40, scale=1000.0)
lt_sec = get_series(ws_bs, 41, scale=1000.0)
tot_cash_sec = get_series(ws_bs, 42, scale=1000.0)

fig, ax = plt.subplots(figsize=(9.0, 4.6))
x = np.arange(len(SHORT_LABELS))
style_ax(ax)
ax.axvspan(3.5, 8.6, color="#F1F5F9", alpha=0.85, zorder=0)
ax.bar(x, cash_st, width=0.56, color=NAVY, label="Cash, Time Deposits & ST Marketable Securities (¥B)", zorder=3)
ax.bar(x, lt_sec, width=0.56, bottom=cash_st, color=TEAL, label="LT Investment Securities, Associates & LT Deposits (¥B)", zorder=3)
for xi, tv in zip(x, tot_cash_sec):
    ax.text(xi, tv + 90, f"¥{tv/1000:.2f}T", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=NAVY)

ax.set_xticks(x)
ax.set_xticklabels(SHORT_LABELS)
ax.set_ylim(0, 6200)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
ax.set_ylabel("Total Cash & Investment Securities (¥ Billions)", fontweight="bold")
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
ax.text(1.5, 4500, "Zero Financial Debt (¥0)\n93.7% Equity Ratio (2Q27A)\n¥3.21T ($20.15B) Liquid Hoard\nas of Sep 20, 2026",
        fontsize=8.6, fontweight="bold", color=NAVY, bbox=dict(boxstyle="round,pad=0.35", fc="#EEF4FA", ec=NAVY, lw=0.8))
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 10: Fortress Balance Sheet — Cash & Investment Securities Hoard (FY2023A–FY2031E)",
    "Debt-Free Liquid Reserves Exceed ¥3.21T (17.9% of Market Cap) in 2Q FY27A and Compound Beyond ¥5.3T by FY31E Absent Buybacks",
    "Keyence Audited Balance Sheets (FY23–FY26), 2Q FY27 Filing, Analyst Model [ASSUMPTION]"
)
save_fig(fig, "chart_13_cash_securities_fortress.png")
chart_manifest.append(("chart_13_cash_securities_fortress.png", "Section 4 / 5", "Cash & Investment Securities Hoard (FY2023A–FY2031E)"))

# ==============================================================================
# CHART 14 — Bear / Base / Bull Revenue & EBIT Trajectories (FY26A–FY31E)
# ==============================================================================
# Recompute Bear/Base/Bull trajectories cleanly from Scenarios sheet assumptions
sc_years = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
# Base Revenue & EBIT from model
base_rev = [ws_is.cell(6, c).value / 1000.0 for c in [6, 8, 9, 10, 11, 12]]
base_ebit = [ws_is.cell(16, c).value / 1000.0 for c in [6, 8, 9, 10, 11, 12]]

# Read exact regional growth & OPM assumptions from Scenarios tab for Bear (col C/D/E rows)
# Let's compute Bear and Bull directly from Scenarios sheet rows so it's 100% synced!
# Regions FY26A (¥B): Japan=390.066, Americas=283.340, Asia=321.065, Europe=174.818
reg_26 = [ws_rev.cell(r, 6).value / 1000.0 for r in [6, 7, 8, 9]]

def calc_scenario_paths(start_row):
    # start_row: 9=Bear, 23=Base, 37=Bull; cols 8..12 = FY27E..FY31E
    cols = [8, 9, 10, 11, 12]
    jp_g  = [ws_sc.cell(start_row + 0, c).value for c in cols]
    am_g  = [ws_sc.cell(start_row + 1, c).value for c in cols]
    as_g  = [ws_sc.cell(start_row + 2, c).value for c in cols]
    eu_g  = [ws_sc.cell(start_row + 3, c).value for c in cols]
    gm_s  = [ws_sc.cell(start_row + 4, c).value for c in cols]
    sga_s = [ws_sc.cell(start_row + 5, c).value for c in cols]
    rd_s  = [ws_sc.cell(start_row + 6, c).value for c in cols]
    regs = list(reg_26)
    revs = [sum(regs)]
    ebits = [ws_is.cell(16, 6).value / 1000.0]
    for i in range(5):
        regs = [regs[0]*(1+jp_g[i]), regs[1]*(1+am_g[i]), regs[2]*(1+as_g[i]), regs[3]*(1+eu_g[i])]
        tot_r = sum(regs)
        opm_i = gm_s[i] - sga_s[i] - rd_s[i]
        revs.append(tot_r)
        ebits.append(tot_r * opm_i)
    return revs, ebits

bear_rev, bear_ebit = calc_scenario_paths(9)
bull_rev, bull_ebit = calc_scenario_paths(37)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.4))
xs = np.arange(len(sc_years))

for ax, b_d, bs_d, bl_d, ylab, title_sub in [
    (ax1, bear_rev, base_rev, bull_rev, "Net Sales (¥ Billions)", "Consolidated Revenue Scenarios"),
    (ax2, bear_ebit, base_ebit, bull_ebit, "Operating Income / EBIT (¥ Billions)", "Operating Income (EBIT) Scenarios")
]:
    style_ax(ax)
    ax.fill_between(xs, b_d, bl_d, color=LIGHT_BLUE, alpha=0.16, zorder=1)
    ax.plot(xs, bl_d, color=GREEN, lw=2.3, marker="^", markersize=5.5, label="Bull Case (20% Prob)", zorder=4)
    ax.plot(xs, bs_d, color=NAVY, lw=2.6, marker="o", markersize=5.8, label="Base Case (55% Prob)", zorder=5)
    ax.plot(xs, b_d, color=CRIMSON, lw=2.3, marker="v", markersize=5.5, ls="--", label="Bear Case (25% Prob)", zorder=4)
    ax.text(5.1, bl_d[-1], f"¥{bl_d[-1]:,.0f}B", va="center", ha="left", fontsize=8.4, fontweight="bold", color=GREEN)
    ax.text(5.1, bs_d[-1], f"¥{bs_d[-1]:,.0f}B", va="center", ha="left", fontsize=8.4, fontweight="bold", color=NAVY)
    ax.text(5.1, b_d[-1], f"¥{b_d[-1]:,.0f}B", va="center", ha="left", fontsize=8.4, fontweight="bold", color=CRIMSON)
    ax.set_xticks(xs)
    ax.set_xticklabels(sc_years)
    ax.set_xlim(-0.2, 5.95)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}B"))
    ax.set_ylabel(ylab, fontweight="bold")
    ax.set_title(title_sub, fontsize=11, fontweight="bold", color=NAVY, pad=8)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)

fig.subplots_adjust(top=0.80, bottom=0.15, left=0.09, right=0.97, wspace=0.28)
add_header_footer(
    fig,
    "Figure 11: Bear / Base / Bull Scenario Trajectories — Revenue & Operating Income (FY2026A–FY2031E)",
    "5Y Revenue CAGRs: Bear 7.8% (¥12,494/sh) | Base 13.9% (¥15,780/sh) | Bull 17.8% (¥18,898/sh)",
    "Keyence Audited FY26A Results & Analyst Scenarios Model [ASSUMPTION]"
)
save_fig(fig, "chart_14_scenario_revenue_ebitda.png")
chart_manifest.append(("chart_14_scenario_revenue_ebitda.png", "Section 4 / 5", "Bear / Base / Bull Revenue & EBIT Trajectories (FY2026A–FY2031E)"))

# ==============================================================================
# CHART 15 — Global TAM Growth Opportunity (2025–2031E)
# ==============================================================================
tam_yrs = ["2025E", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
# Synthesized from Grand View Research, Fortune Business Insights, Mordor Intelligence (cited in Task 1)
tam_sensors = [26.8, 28.9, 31.2, 33.8, 36.5, 39.5, 42.7]       # Industrial FA Sensors (~8.1% CAGR)
tam_vision  = [16.5, 18.2, 20.1, 22.3, 24.7, 27.4, 30.4]       # Machine Vision & 3D Metrology (~10.7% CAGR)
tam_other   = [10.7, 11.4, 12.2, 13.0, 13.9, 14.9, 15.9]       # Laser Markers, Microscopes, Auto-ID (~6.8% CAGR)
tam_tot     = [a+b+c for a, b, c in zip(tam_sensors, tam_vision, tam_other)]

fig, ax = plt.subplots(figsize=(8.8, 4.5))
xt = np.arange(len(tam_yrs))
style_ax(ax)
ax.bar(xt, tam_sensors, width=0.56, color=NAVY, label="Industrial FA Sensors (~8.1% CAGR)", zorder=3)
ax.bar(xt, tam_vision, width=0.56, bottom=tam_sensors, color=TEAL, label="Machine Vision & 3D Metrology (~10.7% CAGR)", zorder=3)
b_oth = [a+b for a, b in zip(tam_sensors, tam_vision)]
ax.bar(xt, tam_other, width=0.56, bottom=b_oth, color=LIGHT_BLUE, label="Laser Markers, Microscopes & Auto-ID (~6.8% CAGR)", zorder=3)
for xi, tv in zip(xt, tam_tot):
    ax.text(xi, tv + 1.5, f"${tv:.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)

ax.set_xticks(xt)
ax.set_xticklabels(tam_yrs)
ax.set_ylim(0, 105)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylabel("Global Addressable Market ($ Billions)", fontweight="bold")
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 12: Global Factory Automation Sensors, Machine Vision & Metrology TAM (2025E–2031E)",
    "Core Addressable Market Expands from ~$54B to ~$89B (~8.7% CAGR); Keyence Holds ~14–16% Implied Value Share",
    "Grand View Research, Fortune Business Insights, Mordor Intelligence, Analyst Estimates [ASSUMPTION]"
)
save_fig(fig, "chart_15_tam_growth_opportunity.png")
chart_manifest.append(("chart_15_tam_growth_opportunity.png", "Section 3", "Global FA Sensors & Machine Vision TAM (2025E–2031E)"))

# ==============================================================================
# CHART 16 — Peer Margin Benchmarking (Gross, EBIT, FCF Margins)
# ==============================================================================
peer_names = []
peer_gm, peer_ebit, peer_fcf = [], [], []
# Keyence first (row 22), then 8 peers (rows 8-15)
for r in [22, 8, 14, 11, 10, 9, 13, 15, 12]:
    raw_name = ws_comp.cell(r, 2).value
    short = raw_name.split("(")[0].replace("Corp.", "").replace("Ltd", "").replace("AG", "").replace("AB", "").replace("— LTM 2Q27A", "").strip()
    if "Keyence" in short: short = "KEYENCE (LTM 2Q27)"
    peer_names.append(short)
    peer_gm.append(ws_comp.cell(r, 6).value * 100)
    peer_ebit.append(ws_comp.cell(r, 10).value * 100)
    peer_fcf.append(ws_comp.cell(r, 11).value * 100)

fig, ax = plt.subplots(figsize=(9.6, 5.0))
yp = np.arange(len(peer_names))
h = 0.26
style_ax(ax, grid_axis="x")
b1 = ax.barh(yp - h, peer_gm, height=h, color=NAVY, label="Gross Margin %", zorder=3)
b2 = ax.barh(yp, peer_ebit, height=h, color=TEAL, label="Operating (EBIT) Margin %", zorder=3)
b3 = ax.barh(yp + h, peer_fcf, height=h, color=AMBER, label="Free Cash Flow Margin %", zorder=3)

# Highlight Keyence row background
ax.axhspan(-0.48, 0.48, color="#EEF4FA", zorder=1)
for idx in range(len(peer_names)):
    ax.text(peer_gm[idx] + 0.8, yp[idx] - h, f"{peer_gm[idx]:.1f}%", va="center", fontsize=7.6, fontweight="bold" if idx==0 else "normal", color=NAVY)
    ax.text(peer_ebit[idx] + 0.8, yp[idx], f"{peer_ebit[idx]:.1f}%", va="center", fontsize=7.6, fontweight="bold" if idx==0 else "normal", color=TEAL)
    ax.text(peer_fcf[idx] + 0.8, yp[idx] + h, f"{peer_fcf[idx]:.1f}%", va="center", fontsize=7.6, fontweight="bold" if idx==0 else "normal", color="#A85700")

ax.set_yticks(yp)
ax.set_yticklabels(peer_names, fontsize=9.2)
ax.get_yticklabels()[0].set_fontweight("bold")
ax.get_yticklabels()[0].set_color(NAVY)
ax.invert_yaxis()
ax.set_xlim(0, 96)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xlabel("LTM Profitability Margin (% of Revenue)", fontweight="bold")
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
fig.subplots_adjust(top=0.85, bottom=0.13, left=0.22, right=0.96)
add_header_footer(
    fig,
    "Figure 13: Global Factory Automation & Machine Vision Peer Profitability Benchmark (LTM)",
    "Keyence Outperforms Peer Median by +3,820 bps on Gross Margin (84.6% vs. 46.4%) and +3,270 bps on EBIT Margin (53.8% vs. 21.1%)",
    "Keyence 2Q FY27 Filing, S&P Global Market Intelligence Peer Data (Nov 26–27, 2026)"
)
save_fig(fig, "chart_16_competitive_margin_benchmark.png")
chart_manifest.append(("chart_16_competitive_margin_benchmark.png", "Section 3 / 5", "Peer Profitability Margin Benchmark (LTM)"))

# ==============================================================================
# CHART 18 — Working Capital Days & Cash Conversion Cycle (FY23A–FY31E)
# ==============================================================================
dso = get_series(ws_bs, 45)
dio = get_series(ws_bs, 46)
dpo = get_series(ws_bs, 47)
ccc = get_series(ws_bs, 48)

fig, ax = plt.subplots(figsize=(8.8, 4.5))
x = np.arange(len(SHORT_LABELS))
style_ax(ax)
ax.axvspan(3.5, 8.6, color="#F1F5F9", alpha=0.85, zorder=0)
ax.plot(x, ccc, color=NAVY, lw=2.6, marker="o", markersize=6, label="Cash Conversion Cycle (CCC)", zorder=5)
ax.plot(x, dio, color=TEAL, lw=2.1, marker="s", markersize=5, label="Inventory Days (DIO — Same-Day Shipping Buffer)", zorder=4)
ax.plot(x, dso, color=BLUE, lw=2.1, marker="^", markersize=5, label="Receivables Days (DSO)", zorder=4)
ax.plot(x, dpo, color=AMBER, lw=2.0, marker="D", markersize=4.8, ls="--", label="Payables Days (DPO)", zorder=4)

for xi in [0, 3, 4, 8]:
    ax.text(xi, ccc[xi] + 8, f"{ccc[xi]:.0f}d", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.text(xi, dio[xi] + 7, f"{dio[xi]:.0f}d", ha="center", fontsize=8.0, color=TEAL)

ax.set_xticks(x)
ax.set_xticklabels(SHORT_LABELS)
ax.set_ylim(0, 315)
ax.set_ylabel("Working Capital Days", fontweight="bold")
ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8.1)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 14: Working Capital Efficiency — DSO, DIO, DPO & Cash Conversion Cycle (FY2023A–FY2031E)",
    "Deliberate ~150–160 Day Finished-Goods Inventory Buffer Powers Keyence's Same-Day Global Shipping Moat",
    "Keyence Audited Balance Sheets (FY23–FY26), Analyst Financial Model [ASSUMPTION]"
)
save_fig(fig, "chart_18_working_capital_cycle.png")
chart_manifest.append(("chart_18_working_capital_cycle.png", "Section 4", "Working Capital Days & Cash Conversion Cycle (FY2023A–FY2031E)"))

# ==============================================================================
# CHART 27 — Split-Adjusted DPS (¥) & Dividend Payout Ratio (FY23A–FY31E)
# ==============================================================================
dps = get_series(ws_is, 34)
payout = [v*100 for v in get_series(ws_is, 35)]

fig, ax1 = plt.subplots(figsize=(8.8, 4.4))
x = np.arange(len(SHORT_LABELS))
style_ax(ax1)
ax1.axvspan(3.5, 8.6, color="#F1F5F9", alpha=0.85, zorder=0)
bars = ax1.bar(x, dps, width=0.55, color=[NAVY]*4 + [TEAL]*5, zorder=3)
for b, dv in zip(bars, dps):
    ax1.text(b.get_x()+b.get_width()/2, dv + 5, f"¥{dv:,.0f}", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_LABELS)
ax1.set_ylim(0, 290)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}"))
ax1.set_ylabel("Split-Adjusted Annual DPS (JPY)", color=NAVY, fontweight="bold")

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, payout, color=AMBER, lw=2.4, marker="o", markersize=5.5, label="Dividend Payout Ratio (%)", zorder=5)
for xi, pv in zip(x, payout):
    ax2.text(xi, pv + 1.2, f"{pv:.0f}%", ha="center", fontsize=8.2, fontweight="bold", color="#A85700")
ax2.set_ylim(10, 44)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("Payout Ratio (% of Net Income)", color="#A85700", fontweight="bold")

legend_items = [Patch(fc=NAVY, label="Historical Split-Adj. DPS (FY23A–FY26A)"),
                Patch(fc=TEAL, label="Projected DPS (FY27E–FY31E)"),
                plt.Line2D([0], [0], color=AMBER, lw=2.4, marker="o", label="Payout Ratio % (Right Axis)")]
ax1.legend(handles=legend_items, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.90)
add_header_footer(
    fig,
    "Figure 15: Shareholder Return Evolution — Split-Adjusted Annual DPS & Payout Ratio (FY2023A–FY2031E)",
    "FY2027E Dividend Raised to ¥130/sh (+18.2% YoY); June 2026 AGM Buyback Charter Amendment Adds Optionality",
    "Keyence Dividend Notices, 2Q FY27 Filing (Oct 29, 2026), Analyst Model [ASSUMPTION]"
)
save_fig(fig, "chart_27_dividend_and_payout.png")
chart_manifest.append(("chart_27_dividend_and_payout.png", "Section 4 / 5", "Split-Adjusted DPS & Payout Ratio Evolution (FY2023A–FY2031E)"))

# ==============================================================================
# CHART 28 — DCF Perpetuity 5x5 Sensitivity Heatmap (WACC x Terminal g)
# ==============================================================================
wacc_vals = [ws_dcf.cell(r, 2).value * 100 for r in range(59, 64)]
g_vals    = [ws_dcf.cell(58, c).value * 100 for c in range(3, 8)]
sens_mat  = np.array([[ws_dcf.cell(r, c).value for c in range(3, 8)] for r in range(59, 64)], dtype=float)

fig, ax = plt.subplots(figsize=(8.6, 4.7))
# Diverging colormap centered on Current Share Price (¥14,845)
sns.heatmap(
    sens_mat,
    annot=True,
    fmt=",.0f",   # STRICT FLOAT FORMAT (never 'd')
    cmap="RdYlGn",
    center=CURRENT_JPY,
    linewidths=1.2,
    linecolor="white",
    cbar_kws={"label": "Implied Share Price (TSE: 6861.T JPY)  |  Center = ¥14,845 Current"},
    xticklabels=[f"{g:.2f}%" for g in g_vals],
    yticklabels=[f"{w:.2f}%" for w in wacc_vals],
    annot_kws={"size": 10.5, "weight": "bold"},
    ax=ax
)
# Highlight Base Case cell (row 2, col 2)
rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0, zorder=10)
ax.add_patch(rect)
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", labelpad=8)
ax.tick_params(axis="both", labelsize=9.8)
fig.subplots_adjust(top=0.84, bottom=0.16, left=0.13, right=0.92)
add_header_footer(
    fig,
    "Figure 16: DCF Perpetuity Method — 5×5 Implied Share Price Sensitivity (TSE: 6861.T JPY)",
    "Base Cell Boxed: WACC 8.14% / g 2.50% = ¥13,216 ($82.83)  |  Heatmap Centered at Current Price ¥14,845 ($93.04)",
    "Analyst DCF Model (KYCCF_Financial_Model_2026-11-28.xlsx, DCF Tab)"
)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
chart_manifest.append(("chart_28_dcf_sensitivity_heatmap.png", "Section 5", "DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate)"))

# ==============================================================================
# CHART 29 — DCF Enterprise Value to Equity Value Bridge Waterfall (¥ Trillions)
# ==============================================================================
pv_ufcf = ws_dcf["C31"].value / 1e6  # ¥T
pv_tv   = ws_dcf["C35"].value / 1e6
ev_perp = ws_dcf["C36"].value / 1e6
cash_st_t = ws_dcf["C40"].value / 1e6
lt_sec_t  = ws_dcf["C41"].value / 1e6
eq_perp   = ws_dcf["C42"].value / 1e6

wf_labels = ["PV Explicit\nUFCFs\n(FY27E–31E)", "PV Terminal\nValue\n(g = 2.50%)", "Implied\nEnterprise\nValue",
             "(+) Cash &\nST Marketable\nSecurities", "(+) LT Inv.\nSecurities &\nAssociates", "Implied\nEquity\nValue"]
wf_vals   = [pv_ufcf, pv_tv, ev_perp, cash_st_t, lt_sec_t, eq_perp]
wf_bottom = [0, pv_ufcf, 0, ev_perp, ev_perp + cash_st_t, 0]
wf_cols   = [BLUE, LIGHT_BLUE, NAVY, TEAL, "#2E9E9C", GREEN]

fig, ax = plt.subplots(figsize=(9.2, 4.7))
xw = np.arange(len(wf_labels))
style_ax(ax)
bars = ax.bar(xw, wf_vals, bottom=wf_bottom, width=0.55, color=wf_cols, edgecolor="white", lw=0.8, zorder=3)

for idx, (val, bot) in enumerate(zip(wf_vals, wf_bottom)):
    top = bot + val
    prefix = "+" if idx in [1, 3, 4] else ""
    ax.text(idx, top + 0.35, f"{prefix}¥{val:.2f}T", ha="center", va="bottom", fontsize=9.0, fontweight="bold", color=NAVY)
    if idx == 5:
        ax.text(idx, top/2, f"¥13,216/sh\n($82.83)", ha="center", va="center", fontsize=8.8, fontweight="bold", color="white")
    elif idx == 2:
        ax.text(idx, top/2, "TV = 79.1%\nof EV", ha="center", va="center", fontsize=8.4, fontweight="bold", color="white")

# Connector dashed lines
connectors = [(0, pv_ufcf), (1, ev_perp), (2, ev_perp), (3, ev_perp + cash_st_t), (4, eq_perp)]
for i_c, y_c in connectors:
    ax.plot([i_c + 0.275, i_c + 0.725], [y_c, y_c], color="#888888", ls="--", lw=0.9, zorder=2)

ax.set_xticks(xw)
ax.set_xticklabels(wf_labels, fontsize=8.8)
ax.set_ylim(0, 18.8)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}T"))
ax.set_ylabel("Valuation Component (¥ Trillions)", fontweight="bold")
ax.text(0.05, 16.5, "Zero Financial Debt (¥0) & Zero NCI\nCash & Securities = ¥3.21T (20.1% of Equity Value)",
        fontsize=8.6, fontweight="bold", color=TEAL, bbox=dict(boxstyle="round,pad=0.35", fc="#E8F6F6", ec=TEAL, lw=0.8))
fig.subplots_adjust(top=0.84, bottom=0.17, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 17: Perpetuity DCF Enterprise Value to Equity Value Bridge (Base Case, ¥ Trillions)",
    "Full Economic Bridge Credits ¥1.50T Cash & ST Securities Plus ¥1.71T LT Investment Securities (¥2,651/sh Total)",
    "Keyence 2Q FY27 Balance Sheet (Sep 20, 2026) & Analyst DCF Model"
)
save_fig(fig, "chart_29_dcf_ev_equity_bridge.png")
chart_manifest.append(("chart_29_dcf_ev_equity_bridge.png", "Section 5", "DCF EV-to-Equity Value Bridge Waterfall"))

# ==============================================================================
# CHART 30 — Peer EBITDA Margin vs. LTM EV/EBITDA Scatter
# ==============================================================================
sc_names, sc_ebitda_m, sc_ev_ebitda = [], [], []
for r_op, r_ml in zip(range(8, 16), range(26, 34)):
    nm = ws_comp.cell(r_op, 2).value.split("(")[0].replace("Corp.", "").replace("Ltd", "").replace("AG", "").replace("AB", "").strip()
    sc_names.append(nm)
    sc_ebitda_m.append(ws_comp.cell(r_op, 8).value * 100)
    sc_ev_ebitda.append(ws_comp.cell(r_ml, 9).value)

ky_ebitda_m = ws_comp["H22"].value * 100  # 55.2%
ky_ev_head  = ws_comp["I40"].value        # 22.01x
ky_ev_econ  = ws_comp["I41"].value        # 19.72x

fig, ax = plt.subplots(figsize=(9.0, 4.8))
style_ax(ax, grid_axis="both")
ax.scatter(sc_ebitda_m, sc_ev_ebitda, s=95, color=BLUE, edgecolor="white", lw=1.0, label="Global Automation & Vision Peers (8)", zorder=4)
ax.scatter([ky_ebitda_m], [ky_ev_head], s=180, color=NAVY, marker="*", edgecolor="white", lw=0.8, label="Keyence — Headline EV/EBITDA (22.0x)", zorder=6)
ax.scatter([ky_ebitda_m], [ky_ev_econ], s=160, color=TEAL, marker="D", edgecolor="white", lw=0.8, label="Keyence — Economic EV/EBITDA (19.7x)", zorder=6)

# Linear regression line on peers + Keyence Economic EV
all_x = np.array(sc_ebitda_m + [ky_ebitda_m])
all_y = np.array(sc_ev_ebitda + [ky_ev_econ])
m_sl, b_int = np.polyfit(all_x, all_y, 1)
x_line = np.linspace(10, 58, 50)
ax.plot(x_line, m_sl * x_line + b_int, color=SLATE, ls="--", lw=1.2, alpha=0.7, label="Margin-Multiple Trendline", zorder=2)

# Clean non-overlapping text offsets for each peer
offsets = {
    "Cognex": (-1.5, 1.0),
    "Rockwell Automation": (0.8, 0.7),
    "Fanuc": (0.8, -1.2),
    "SMC": (0.8, -0.5),
    "OMRON": (0.9, -0.3),
    "ABB": (-3.0, 0.9),
    "Hexagon": (0.8, 0.6),
    "Siemens": (0.8, -1.2),
}
for nm, xm, ym in zip(sc_names, sc_ebitda_m, sc_ev_ebitda):
    dx, dy = offsets.get(nm, (0.8, 0.5))
    ax.text(xm + dx, ym + dy, f"{nm} ({ym:.1f}x)", fontsize=8.3, color="#222222")

ax.annotate(f"Keyence Headline\n(55.2%, 22.0x)", xy=(ky_ebitda_m, ky_ev_head), xytext=(44.5, 24.0),
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9), fontsize=8.5, fontweight="bold", color=NAVY)
ax.annotate(f"Keyence Economic EV\n(55.2%, 19.7x — ex LT Inv Sec)", xy=(ky_ebitda_m, ky_ev_econ), xytext=(39.5, 15.8),
            arrowprops=dict(arrowstyle="->", color=TEAL, lw=0.9), fontsize=8.5, fontweight="bold", color=TEAL)

ax.set_xlim(10, 60)
ax.set_ylim(7, 27.5)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold")
ax.set_ylabel("LTM EV / EBITDA Multiple (x)", fontweight="bold")
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
fig.subplots_adjust(top=0.84, bottom=0.14, left=0.10, right=0.96)
add_header_footer(
    fig,
    "Figure 18: Profitability vs. Valuation — LTM EBITDA Margin vs. EV/EBITDA Multiple",
    "On an Economic EV Basis (19.7x), Keyence Trades Below Cognex (23.5x) & Rockwell (22.7x) Despite >2× Their EBITDA Margin",
    "Keyence 2Q FY27 Filing, S&P Global Market Intelligence (Nov 26–27, 2026)"
)
save_fig(fig, "chart_30_comps_margin_vs_multiple.png")
chart_manifest.append(("chart_30_comps_margin_vs_multiple.png", "Section 5", "Peer EBITDA Margin vs. LTM EV/EBITDA Scatter"))

# ==============================================================================
# CHART 31 — Peer Trading Multiples Comparison (LTM EV/EBITDA & Forward P/E)
# ==============================================================================
comp_lbls, comp_ev, comp_fpe = [], [], []
# Include Keyence Headline, Keyence Economic, and all 8 peers
comp_lbls.append("KEYENCE (Headline EV)")
comp_ev.append(ws_comp["I40"].value)
comp_fpe.append(ws_comp["K40"].value)

comp_lbls.append("KEYENCE (Economic EV)")
comp_ev.append(ws_comp["I41"].value)
comp_fpe.append(ws_comp["K41"].value)

for r in range(26, 34):
    nm = ws_comp.cell(r, 2).value.split("(")[0].replace("Corp.", "").replace("Ltd", "").replace("AG", "").replace("AB", "").strip()
    comp_lbls.append(nm)
    comp_ev.append(ws_comp.cell(r, 9).value)
    comp_fpe.append(ws_comp.cell(r, 11).value)

med_ev = ws_comp["I37"].value
p75_ev = ws_comp["I36"].value
med_pe = ws_comp["K37"].value
p75_pe = ws_comp["K36"].value

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.9), sharey=True)
yc = np.arange(len(comp_lbls))

for ax, vals, med, p75, title_s, xmax in [
    (ax1, comp_ev, med_ev, p75_ev, "LTM EV / EBITDA (x)", 28.5),
    (ax2, comp_fpe, med_pe, p75_pe, "Forward P / E (x)", 35.5)
]:
    style_ax(ax, grid_axis="x")
    cols_c = [NAVY, TEAL] + [LIGHT_BLUE]*8
    bars = ax.barh(yc, vals, height=0.62, color=cols_c, zorder=3)
    ax.axvline(med, color=CRIMSON, ls="--", lw=1.4, label=f"Peer Median ({med:.1f}x)", zorder=4)
    ax.axvline(p75, color=AMBER, ls=":", lw=1.4, label=f"Peer 75th Pct ({p75:.1f}x)", zorder=4)
    for idx, (b, v) in enumerate(zip(bars, vals)):
        ax.text(v + 0.4, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", ha="left",
                fontsize=8.3, fontweight="bold" if idx < 2 else "normal", color=NAVY if idx < 2 else "#333333")
    ax.set_xlim(0, xmax)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title(title_s, fontsize=11, fontweight="bold", color=NAVY, pad=8)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)

ax1.set_yticks(yc)
ax1.set_yticklabels(comp_lbls, fontsize=9.0)
ax1.get_yticklabels()[0].set_fontweight("bold")
ax1.get_yticklabels()[0].set_color(NAVY)
ax1.get_yticklabels()[1].set_fontweight("bold")
ax1.get_yticklabels()[1].set_color(TEAL)
ax1.invert_yaxis()

fig.subplots_adjust(top=0.80, bottom=0.14, left=0.22, right=0.97, wspace=0.12)
add_header_footer(
    fig,
    "Figure 19: Comparable Company Trading Multiples — LTM EV/EBITDA & Forward P/E",
    "Keyence Trades Above Peer Medians on Superior Margins & Zero SBC, Yet In-Line with Premium Vision/US Peers on Economic EV",
    "S&P Global Market Intelligence, Keyence 2Q FY27 Filing & Analyst Estimates (Nov 27, 2026)"
)
save_fig(fig, "chart_31_peer_valuation_multiples.png")
chart_manifest.append(("chart_31_peer_valuation_multiples.png", "Section 5", "Peer Trading Multiples Comparison (EV/EBITDA & Forward P/E)"))

# ==============================================================================
# CHART 32 — Institutional Valuation Football Field (JPY & USD Annotated)
# ==============================================================================
ff_methods = [
    "DCF — Perpetuity Growth\n(WACC ±50bps, g ±50bps | 35% Wt)",
    "DCF — Exit EV/EBITDA Multiple\n(18.0x – 22.0x FY31E | 25% Wt)",
    "Comps — FY27E EV/EBITDA\n(16.0x – 23.0x | 25% Wt)",
    "Comps — FY27E P/E\n(26.0x – 35.0x | 15% Wt)",
    "52-Week Trading Range\n(Market Reference | 0% Wt)",
    "Street 12M Consensus Target\n(16 Analysts | 0% Wt)"
]
ff_low  = [ws_val.cell(r, 3).value for r in range(6, 12)]
ff_base = [ws_val.cell(r, 4).value for r in range(6, 12)]
ff_high = [ws_val.cell(r, 5).value for r in range(6, 12)]
ff_cols = [NAVY, BLUE, TEAL, "#3B82A6", "#94A3B8", AMBER]

fig, ax = plt.subplots(figsize=(9.6, 5.2))
yf = np.arange(len(ff_methods))
style_ax(ax, grid_axis="x")

for i in range(len(ff_methods)):
    width = ff_high[i] - ff_low[i]
    alpha_val = 0.88 if i < 4 else 0.55
    ax.barh(yf[i], width, left=ff_low[i], height=0.46, color=ff_cols[i], alpha=alpha_val, edgecolor="white", zorder=3)
    # Midpoint diamond
    ax.scatter([ff_base[i]], [yf[i]], color="white", edgecolor=NAVY, s=46, lw=1.4, zorder=5)
    # Range labels
    ax.text(ff_low[i] - 250, yf[i], f"¥{ff_low[i]:,.0f}", va="center", ha="right", fontsize=8.3, fontweight="bold", color="#333333")
    ax.text(ff_high[i] + 250, yf[i], f"¥{ff_high[i]:,.0f}", va="center", ha="left", fontsize=8.3, fontweight="bold", color="#333333")
    # Base label above bar
    ax.text(ff_base[i], yf[i] - 0.31, f"Mid: ¥{ff_base[i]:,.0f} (${ff_base[i]/FX_SPOT:.0f})",
            va="bottom", ha="center", fontsize=7.8, fontweight="bold", color=NAVY if i < 4 else SLATE)

# Reference vertical lines
ax.axvline(CURRENT_JPY, color=CRIMSON, ls="--", lw=1.8, zorder=6,
           label=f"Current Price: ¥{CURRENT_JPY:,.0f} ($93.04)")
ax.axvline(TARGET_JPY, color=GREEN, ls="-", lw=2.0, zorder=6,
           label=f"12M Blended Target: ¥{TARGET_JPY:,.0f} ($99.03 | +6.4% HOLD)")

ax.set_yticks(yf)
ax.set_yticklabels(ff_methods, fontsize=8.8)
ax.set_ylim(-0.75, len(ff_methods) - 0.35)
ax.invert_yaxis()
ax.set_xlim(8200, 24800)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("¥{x:,.0f}"))
ax.set_xlabel("Implied Share Price — TSE: 6861.T Split-Adjusted JPY (Bottom) / OTC: KYCCF USD @ ¥159.55 (Top)", fontweight="bold")

# Secondary top x-axis in USD
ax_top = ax.twiny()
ax_top.set_xlim(8200 / FX_SPOT, 24800 / FX_SPOT)
ax_top.spines["right"].set_visible(False)
ax_top.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax_top.tick_params(axis="x", colors=BLUE, labelsize=9.0)

ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.17), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
fig.subplots_adjust(top=0.80, bottom=0.22, left=0.29, right=0.96)
add_header_footer(
    fig,
    "Figure 20: Institutional Valuation Football Field — Keyence Corp. (6861.T / KYCCF)",
    "Blended 12-Month Target Price: ¥15,800 ($99.03) → +6.4% Price Upside (+7.3% Total Return) | Rating: HOLD",
    "Analyst DCF & Comps Models (KYCCF_Financial_Model_2026-11-28.xlsx), StockAnalysis Consensus (Nov 27, 2026)"
)
save_fig(fig, "chart_32_valuation_football_field.png")
chart_manifest.append(("chart_32_valuation_football_field.png", "Section 5 / Executive Summary", "Institutional Valuation Football Field (JPY & USD)"))

# ==============================================================================
# VERIFY ALL PNGs & WRITE chart_index.txt
# ==============================================================================
verified_lines = [
    "KEYENCE CORPORATION (TSE: 6861.T / OTC: KYCCF) — CHART INDEX & MANIFEST",
    "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 92,
    f"Total Charts Generated: {len(chart_manifest)}",
    ""
]

for idx, (fname, section, desc) in enumerate(chart_manifest, 1):
    fpath = os.path.join(CHART_DIR, fname)
    with Image.open(fpath) as im:
        w_px, h_px = im.size
        size_kb = os.path.getsize(fpath) / 1024.0
    verified_lines.append(f"Figure {idx:02d} | {fname:46s} | {w_px}x{h_px}px ({size_kb:5.1f} KB) | {section:24s} | {desc}")

verified_lines += [
    "",
    "DISCLOSURE-BASED OMISSIONS (PER RESEARCH INTEGRITY GUARDRAILS):",
    "- Product-Line Revenue Breakdown (Sensors vs. Vision vs. Microscopes vs. Laser Markers): OMITTED.",
    "  Per Deloitte-audited Annual Reports (FY2024–FY2026), Keyence operates as a single reportable segment",
    "  (Factory Automation Equipment) and does not disclose revenue or margin splits by product family.",
    "  Replaced with Chart 03 (Disclosed End-Market Industry Exposure Mix from 1H FY2027 IR Presentation)",
    "  and Chart 04 (Audited Geographic Revenue Breakdown: Japan, Americas, Asia, Europe & Others).",
    "- Debt Maturity / Leverage Ratio Charts: OMITTED. Keyence carries ¥0 financial debt across all historical",
    "  and projected periods (93.7% Equity Ratio as of 2Q FY2027A). Replaced with Chart 13 (Cash & Investment",
    "  Securities Fortress Hoard exceeding ¥3.21T).",
    "- Stock-Based Compensation Dilution Charts: OMITTED. Keyence issues zero stock options and zero RSUs",
    "  (zero SBC expense and flat 1,212.625M split-adjusted share count across all periods)."
]

index_path = os.path.join(CHART_DIR, "chart_index.txt")
with open(index_path, "w") as f:
    f.write("\n".join(verified_lines) + "\n")

print(f"Successfully generated and verified {len(chart_manifest)} charts at {CHART_DIR}")
print(f"Saved chart index to {index_path}")
