#!/usr/bin/env python3
"""
AstraZeneca PLC (AZN) — Task 4 Publication-Grade Chart Generator (18 Charts, 300 DPI)
Reads cached values directly from the audited Excel model (AZN_Financial_Model_2026-11-28.xlsx)
and verified market/filing data. Saves 300 DPI PNGs + chart_index.txt in reports/charts/.
"""

import json
from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

# Paths
BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/AZN")
MODEL_PATH = BASE_DIR / "models/AZN_Financial_Model_2026-11-28.xlsx"
STOCK_CSV = BASE_DIR / "data/stock_history_2y.csv"
CHARTS_DIR = BASE_DIR / "reports/charts"
CHARTS_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling (Calibri / Carlito fallback, clean navy/slate/teal/gold palette)
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "Carlito", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "legend.fontsize": 8.5,
})

NAVY   = "#1F4E79"
BLUE   = "#2E75B6"
TEAL   = "#008080"
GOLD   = "#BF9000"
ORANGE = "#D96B27"
RED    = "#C00000"
GREEN  = "#2E8B57"
SLATE  = "#595959"
LIGHT  = "#BDD7EE"
PURPLE = "#6A3D9A"

# Load Audited Workbook Cached Values (data_only=True)
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is  = wb["Income Statement"]
ws_cf  = wb["Cash Flow Statement"]
ws_bs  = wb["Balance Sheet"]
ws_sc  = wb["Scenarios"]
ws_w   = wb["WACC"]
ws_dcf = wb["DCF"]
ws_c   = wb["Comparable Companies"]
ws_v   = wb["Valuation Summary"]

def row_vals(ws, row, cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

# Standard annual columns: FY23A(3), FY24A(4), FY25A(5), FY26E(7), FY27E(8), FY28E(9), FY29E(10), FY30E(11)
ANN_COLS = [3, 4, 5, 7, 8, 9, 10, 11]
ANN_LABELS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
PROJ_LABELS = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

chart_index = []

def save_fig(fig, fname, title, source):
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=7.5, style="italic", color="#595959")
    fig.tight_layout(rect=[0, 0.03, 1, 0.98])
    out = CHARTS_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    chart_index.append((fname, title, source))
    print(f"Generated {fname}")

# =========================================================================
# CHART 01: 2-Year Stock Price Performance vs S&P 500 & XLV (Page 1 Figure 1)
# =========================================================================
df_px = pd.read_csv(STOCK_CSV, index_col=0, parse_dates=True)
azn_idx = df_px["AZN"] / df_px["AZN"].iloc[0] * 100
spx_idx = df_px["SPX"] / df_px["SPX"].iloc[0] * 100
xlv_idx = df_px["XLV"] / df_px["XLV"].iloc[0] * 100

fig, ax1 = plt.subplots(figsize=(7.5, 4.2))
ax1.plot(df_px.index, df_px["AZN"], color=NAVY, linewidth=2.2, label="AZN Ordinary Share ($)")
ax1.axhline(float(ws_v["D13"].value), color=GREEN, linestyle="--", linewidth=1.4, label=f"12M Price Target (${ws_v['D13'].value:.0f})")
ax1.set_ylabel("AZN Share Price (USD)", color=NAVY, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.tick_params(axis="y", labelcolor=NAVY)

ax2 = ax1.twinx()
ax2.plot(df_px.index, spx_idx, color=SLATE, linestyle=":", linewidth=1.3, alpha=0.85, label="S&P 500 (Rebased=100)")
ax2.plot(df_px.index, xlv_idx, color=TEAL, linestyle="-.", linewidth=1.3, alpha=0.85, label="XLV Health Care ETF (Rebased=100)")
ax2.set_ylabel("Benchmark Index (Rebased = 100)", color=SLATE)
ax2.grid(False)

ax1.set_title("AstraZeneca (NYSE: AZN) — 2-Year Share Price Performance vs. Benchmarks")
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9)
ax1.annotate(f"Current: ${df_px['AZN'].iloc[-1]:.2f}\n(2026-11-27)", xy=(df_px.index[-1], df_px["AZN"].iloc[-1]),
             xytext=(-90, -28), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
             bbox=dict(boxstyle="round,pad=0.3", fc="#EBF1F6", ec=NAVY, lw=0.8))
save_fig(fig, "chart_01_stock_price_performance.png",
         "AstraZeneca (NYSE: AZN) 2-Year Stock Price Performance vs. S&P 500 & XLV",
         "Yahoo Finance daily closing prices (2024-11-29 to 2026-11-27, 1:1 Ordinary Share basis); internal draft model.")

# =========================================================================
# CHART 02: Total Revenue & YoY Growth Trajectory (FY23A–FY30E)
# =========================================================================
revs = [v / 1000.0 for v in row_vals(ws_is, 7, ANN_COLS)]
yoy  = [0.0] + [(revs[i] / revs[i-1] - 1) * 100 for i in range(1, len(revs))]

fig, ax1 = plt.subplots(figsize=(7.5, 4.3))
colors = [NAVY if i < 3 else BLUE for i in range(len(ANN_LABELS))]
bars = ax1.bar(ANN_LABELS, revs, color=colors, width=0.58, zorder=3, label="Total Revenue ($B)")
ax1.axhline(80.0, color=GOLD, linestyle="--", linewidth=1.3, label="$80B Ambition 2030 Target")
for b, v in zip(bars, revs):
    ax1.text(b.get_x() + b.get_width()/2, v + 1.4, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 96)
ax1.set_ylabel("Total Revenue ($ Billions)", fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))

ax2 = ax1.twinx()
ax2.plot(ANN_LABELS[1:], yoy[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=6, label="YoY Growth (%)")
for x, g in zip(ANN_LABELS[1:], yoy[1:]):
    ax2.text(x, g + 1.0, f"{g:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 26)
ax2.set_ylabel("YoY Revenue Growth (%)", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)

ax1.set_title("AstraZeneca Total Revenue Trajectory & Path to $80B Ambition 2030 (FY23A–FY30E)")
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white")
save_fig(fig, "chart_02_revenue_growth.png",
         "Total Revenue Trajectory & YoY Growth (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F (filed 2026-02-24), Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 03 (CORE PRIORITY ⭐): Revenue by Therapy Area (Stacked Area)
# =========================================================================
ta_names = ["Oncology", "CVRM", "Respiratory & Immunology", "Rare Disease (Alexion)", "Infectious Disease & Other"]
ta_onc = [v/1000 for v in row_vals(ws_rev, 7, ANN_COLS)]
ta_cv  = [v/1000 for v in row_vals(ws_rev, 8, ANN_COLS)]
ta_ri  = [v/1000 for v in row_vals(ws_rev, 9, ANN_COLS)]
ta_rd  = [v/1000 for v in row_vals(ws_rev, 11, ANN_COLS)]
ta_oth = [(a+b)/1000 for a, b in zip(row_vals(ws_rev, 10, ANN_COLS), row_vals(ws_rev, 12, ANN_COLS))]

fig, ax = plt.subplots(figsize=(7.6, 4.4))
x = np.arange(len(ANN_LABELS))
ax.stackplot(x, ta_onc, ta_cv, ta_ri, ta_rd, ta_oth, labels=ta_names,
             colors=[NAVY, ORANGE, TEAL, PURPLE, "#A6A6A6"], alpha=0.90)
ax.axvline(2.5, color="#333333", linestyle="--", linewidth=1.1)
ax.text(2.58, 76, "Projected [ASSUMPTION] →", fontsize=8.5, style="italic", color="#333333")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylim(0, 90)
ax.set_ylabel("Total Revenue ($ Billions)", fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Revenue by Therapy Area — Oncology & Rare Disease Mix Expansion (FY23A–FY30E)")
ax.legend(loc="upper left", frameon=True, facecolor="white", ncol=2)
# Annotate FY30E total and Oncology share
ax.annotate(f"FY30E: ${revs[-1]:.1f}B\n(Oncology: {ta_onc[-1]/revs[-1]:.0%})", xy=(7, revs[-1]),
            xytext=(-75, -8), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, lw=0.8))
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png",
         "Total Revenue by Therapy Area Stacked Area (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F Note 2, Q3 2026 Form 6-K Table 5, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 04 (CORE PRIORITY ⭐): Revenue by Geography (Stacked Bar)
# =========================================================================
geo_us  = [v/1000 for v in row_vals(ws_rev, 26, ANN_COLS)]
geo_emc = [v/1000 for v in row_vals(ws_rev, 27, ANN_COLS)]
geo_cn  = [v/1000 for v in row_vals(ws_rev, 28, ANN_COLS)]
geo_eu  = [v/1000 for v in row_vals(ws_rev, 29, ANN_COLS)]
geo_row = [v/1000 for v in row_vals(ws_rev, 30, ANN_COLS)]

fig, ax = plt.subplots(figsize=(7.6, 4.4))
b1 = np.array(geo_us)
b2 = b1 + np.array(geo_eu)
b3 = b2 + np.array(geo_emc)
b4 = b3 + np.array(geo_cn)
ax.bar(ANN_LABELS, geo_us,  color=NAVY,   width=0.58, label="United States")
ax.bar(ANN_LABELS, geo_eu,  bottom=b1, color=BLUE,   width=0.58, label="Europe")
ax.bar(ANN_LABELS, geo_emc, bottom=b2, color=TEAL,   width=0.58, label="Emerging Markets ex-China")
ax.bar(ANN_LABELS, geo_cn,  bottom=b3, color=ORANGE, width=0.58, label="China")
ax.bar(ANN_LABELS, geo_row, bottom=b4, color="#A6A6A6", width=0.58, label="Established RoW (incl. Japan)")
for i, tot in enumerate(revs):
    ax.text(i, tot + 1.2, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 92)
ax.set_ylabel("Total Revenue ($ Billions)", fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Geographic Revenue Mix — Balanced Global Footprint (FY23A–FY30E)")
ax.legend(loc="upper left", frameon=True, facecolor="white", ncol=2)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png",
         "Total Revenue by Geographic Region Stacked Bar (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F pp.31-33, Q3 2026 Form 6-K Table 6, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 05: Top 12 Individual Medicines — 9M 2026 Revenue & YoY Growth
# =========================================================================
prods = [
    ("Tagrisso", 5862, 10, NAVY), ("Farxiga", 5603, -12, ORANGE), ("Imfinzi", 5538, 28, NAVY),
    ("Ultomiris", 4016, 16, PURPLE), ("Calquence", 3009, 18, NAVY), ("Enhertu*", 2688, 36, NAVY),
    ("Lynparza", 2421, 1, NAVY), ("Symbicort", 2084, -4, TEAL), ("Fasenra", 1655, 14, TEAL),
    ("Strensiq", 1641, 38, PURPLE), ("Tezspire*", 1123, 46, TEAL), ("Breztri", 1073, 18, TEAL),
]
prods_rev = prods[::-1]
fig, ax = plt.subplots(figsize=(7.6, 4.8))
y_pos = np.arange(len(prods_rev))
vals_p = [p[1]/1000 for p in prods_rev]
cols_p = [p[3] for p in prods_rev]
bars = ax.barh(y_pos, vals_p, color=cols_p, height=0.65)
ax.set_yticks(y_pos)
ax.set_yticklabels([p[0] for p in prods_rev], fontweight="bold")
ax.set_xlabel("9M 2026 Product Revenue ($ Billions, *incl. Alliance Revenue)", fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
ax.set_xlim(0, 7.2)
for b, p in zip(bars, prods_rev):
    g_str = f"+{p[2]}%" if p[2] > 0 else f"{p[2]}%"
    g_col = GREEN if p[2] >= 10 else (RED if p[2] < 0 else SLATE)
    ax.text(b.get_width() + 0.08, b.get_y() + b.get_height()/2,
            f"${p[1]:,}M ({g_str} YoY)", va="center", fontsize=8.5, fontweight="bold", color=g_col)
ax.set_title("Top 12 Blockbuster Medicines — 9M 2026 Revenue & Actual YoY Growth")
# Legend for therapy colors
from matplotlib.patches import Patch
ax.legend(handles=[Patch(color=NAVY, label="Oncology"), Patch(color=ORANGE, label="CVRM"),
                   Patch(color=TEAL, label="R&I"), Patch(color=PURPLE, label="Rare Disease")],
          loc="lower right", frameon=True, facecolor="white")
save_fig(fig, "chart_05_top_medicines_9m2026.png",
         "Top 12 Individual Medicines — 9M 2026 Product Revenue & YoY Growth",
         "AstraZeneca Q3 & 9M 2026 Form 6-K (filed 2026-10-30, Table 5). *Enhertu and Tezspire include Alliance Revenue.")

# =========================================================================
# CHART 06: Alliance Revenue Scaling (Enhertu, Tezspire, Beyfortus, Datroway)
# =========================================================================
al_vals = [v/1000 for v in row_vals(ws_rev, 43, ANN_COLS)]
al_pct  = [al_vals[i] / revs[i] * 100 for i in range(len(revs))]
fig, ax1 = plt.subplots(figsize=(7.5, 4.1))
bars = ax1.bar(ANN_LABELS, al_vals, color=TEAL, width=0.55, label="Alliance Revenue ($B)")
for b, v in zip(bars, al_vals):
    ax1.text(b.get_x() + b.get_width()/2, v + 0.15, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=TEAL)
ax1.set_ylim(0, 9.5)
ax1.set_ylabel("Alliance Revenue ($ Billions)", color=TEAL, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax2 = ax1.twinx()
ax2.plot(ANN_LABELS, al_pct, color=NAVY, marker="s", linewidth=2.0, label="% of Total Revenue")
ax2.set_ylim(0, 13)
ax2.set_ylabel("% of Total Revenue", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("High-Margin Alliance Revenue Expansion (Daiichi Sankyo, Amgen, Sanofi)")
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white")
save_fig(fig, "chart_06_alliance_revenue_scaling.png",
         "High-Margin Alliance Revenue Growth & Share of Total Revenue (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F Note 2, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 07: Key Patent Expiry Timeline (FY2025A Sales at Risk vs. Runway)
# =========================================================================
patents = [
    ("Farxiga (US 2026 / EU 2028)", 2026, 8.40, RED),
    ("Lynparza (US 2027 / EU 2029)", 2027, 3.28, ORANGE),
    ("Soliris (Biosimilars Active)", 2025, 1.84, RED),
    ("Imfinzi (EU 2030 / US 2031)", 2031, 6.06, BLUE),
    ("Tagrisso (US/EU/CN 2032–35)", 2032, 7.25, NAVY),
    ("Calquence (US 2032–36; IRA '27)", 2032, 3.52, BLUE),
    ("Enhertu (US/EU/CN 2033–35)", 2033, 2.78, TEAL),
    ("Datroway (US/EU/CN 2034)", 2034, 0.25, TEAL),
    ("Ultomiris (2035+ / IgAN)", 2035, 4.72, PURPLE),
    ("Baxfendy / Klygefa (2038+)", 2038, 0.50, GREEN),
]
fig, ax = plt.subplots(figsize=(7.6, 4.6))
y_p = np.arange(len(patents))
yrs_left = [p[1] - 2026 for p in patents]
cols_pat = [p[3] for p in patents]
bars = ax.barh(y_p, [max(y, 0.4) for y in yrs_left], left=2026, color=cols_pat, height=0.62, alpha=0.88)
ax.axvline(2026, color="#333333", linewidth=1.2)
ax.axvline(2030, color=GOLD, linestyle="--", linewidth=1.2, label="Ambition 2030 Horizon")
ax.set_yticks(y_p)
ax.set_yticklabels([p[0] for p in patents], fontsize=8.5, fontweight="bold")
ax.set_xlim(2025, 2041)
ax.set_xlabel("Key Primary Patent Expiry Year (US / Major Markets)", fontweight="bold")
for i, p in enumerate(patents):
    lbl = f"FY25: ${p[2]:.1f}B" if p[2] >= 1.0 else "New Launch"
    ax.text(max(p[1], 2026.5) + 0.25, i, f"{p[1]} ({lbl})", va="center", fontsize=8, fontweight="bold", color="#222222")
ax.set_title("Key Marketed Portfolio Patent Runway (FY2025 Form 20-F Exclusivity Schedule)")
ax.legend(loc="lower right", frameon=True, facecolor="white")
save_fig(fig, "chart_07_patent_expiry_runway.png",
         "Key Marketed Portfolio Patent Exclusivity Runway (2026–2038+)",
         "AstraZeneca FY2025 Form 20-F (Item 4, Patent Expiries as at Feb 10, 2026) & 2026 FDA/EMA approvals.")

# =========================================================================
# CHART 08: Gross Margin & Operating Margin Bridge (IFRS vs. Core Non-IFRS)
# =========================================================================
gm   = [v * 100 for v in row_vals(ws_is, 11, ANN_COLS)]
ifrs_om = [v * 100 for v in row_vals(ws_is, 19, ANN_COLS)]
core_om = [v * 100 for v in row_vals(ws_is, 49, ANN_COLS)]
ebitda_m = [v * 100 for v in row_vals(ws_is, 41, ANN_COLS)]

fig, ax = plt.subplots(figsize=(7.6, 4.4))
ax.plot(ANN_LABELS, gm,      color=NAVY,   marker="o", linewidth=2.2, label="IFRS Gross Margin (%)")
ax.plot(ANN_LABELS, ebitda_m,color=TEAL,   marker="^", linewidth=2.0, label="Reported EBITDA Margin (%)")
ax.plot(ANN_LABELS, core_om, color=GREEN,  marker="s", linewidth=2.2, linestyle="--", label="Core Operating Margin (Non-IFRS %)")
ax.plot(ANN_LABELS, ifrs_om, color=ORANGE, marker="D", linewidth=2.2, label="Reported IFRS Operating Margin (%)")
for i in [0, 2, 7]:
    ax.text(i, gm[i] + 1.8, f"{gm[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(i, core_om[i] + 1.8, f"{core_om[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.text(i, ifrs_om[i] - 3.6, f"{ifrs_om[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax.set_ylim(10, 92)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("Margin (% of Total Revenue)", fontweight="bold")
ax.set_title("Profitability Expansion — IFRS vs. Core Operating Margin & EBITDA Margin")
ax.legend(loc="center right", frameon=True, facecolor="white")
save_fig(fig, "chart_10_margins_ifrs_vs_core.png",
         "Gross Margin, EBITDA Margin, and IFRS vs. Core Operating Margin (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 09: Operating Expense Leverage (R&D % vs SG&A % of Revenue)
# =========================================================================
rd_pct  = [v * 100 for v in row_vals(ws_is, 14, ANN_COLS)]
sga_pct = [v * 100 for v in row_vals(ws_is, 16, ANN_COLS)]
rd_abs  = [-v/1000 for v in row_vals(ws_is, 13, ANN_COLS)]

fig, ax1 = plt.subplots(figsize=(7.5, 4.2))
bars = ax1.bar(ANN_LABELS, rd_abs, color=LIGHT, edgecolor=NAVY, width=0.52, label="IFRS R&D Spend ($B)")
ax1.set_ylim(0, 24)
ax1.set_ylabel("R&D Investment ($ Billions)", color=NAVY, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
for b, v in zip(bars, rd_abs):
    ax1.text(b.get_x() + b.get_width()/2, v + 0.4, f"${v:.1f}B", ha="center", fontsize=8, color=NAVY, fontweight="bold")

ax2 = ax1.twinx()
ax2.plot(ANN_LABELS, sga_pct, color=RED, marker="s", linewidth=2.2, label="IFRS SG&A % of Revenue")
ax2.plot(ANN_LABELS, rd_pct,  color=NAVY, marker="o", linewidth=2.2, label="IFRS R&D % of Revenue")
ax2.set_ylim(15, 46)
ax2.set_ylabel("OpEx (% of Total Revenue)", fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Disciplined R&D Reinvestment ($14B→$19B) Paired with SG&A Operating Leverage")
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white")
save_fig(fig, "chart_11_opex_leverage_rd_sga.png",
         "R&D Investment & SG&A Operating Leverage (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 10: Reported vs. Core Diluted EPS Trajectory (FY23A–FY30E)
# =========================================================================
rep_eps  = row_vals(ws_is, 33, ANN_COLS)
core_eps = row_vals(ws_is, 51, ANN_COLS)

fig, ax = plt.subplots(figsize=(7.5, 4.2))
x = np.arange(len(ANN_LABELS))
w = 0.36
b1 = ax.bar(x - w/2, rep_eps,  width=w, color=BLUE, label="Reported IFRS Diluted EPS ($)")
b2 = ax.bar(x + w/2, core_eps, width=w, color=NAVY, label="Core Diluted EPS (Non-IFRS $)")
for b in b1:
    ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, f"${b.get_height():.2f}", ha="center", fontsize=7.5, color=BLUE, fontweight="bold")
for b in b2:
    ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, f"${b.get_height():.2f}", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylim(0, 18.5)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax.set_ylabel("Diluted EPS ($ / Ordinary Share)", fontweight="bold")
ax.set_title("Reported IFRS vs. Core Diluted EPS Compounding (FY23A–FY30E)")
ax.legend(loc="upper left", frameon=True, facecolor="white")
save_fig(fig, "chart_12_eps_reported_vs_core.png",
         "Reported IFRS vs. Core (Non-IFRS) Diluted EPS Trajectory (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 11: Cash Flow Generation — CFO, Traditional FCF & Economic FCF
# =========================================================================
cfo  = [v/1000 for v in row_vals(ws_cf, 14, ANN_COLS)]
tfcf = [v/1000 for v in row_vals(ws_cf, 33, ANN_COLS)]
efcf = [v/1000 for v in row_vals(ws_cf, 35, ANN_COLS)]
efcf_m = [v*100 for v in row_vals(ws_cf, 36, ANN_COLS)]

fig, ax1 = plt.subplots(figsize=(7.6, 4.3))
x = np.arange(len(ANN_LABELS))
w = 0.26
ax1.bar(x - w, cfo,  width=w, color=NAVY, label="Operating Cash Flow (CFO)")
ax1.bar(x,     tfcf, width=w, color=BLUE, label="Traditional FCF (CFO - PP&E)")
ax1.bar(x + w, efcf, width=w, color=TEAL, label="Economic FCF (CFO - PP&E - Intangibles)")
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylim(0, 34)
ax1.set_ylabel("Cash Flow ($ Billions)", fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))

ax2 = ax1.twinx()
ax2.plot(x, efcf_m, color=ORANGE, marker="o", linewidth=2.0, label="Economic FCF Margin (%)")
for xi, m in zip(x, efcf_m):
    ax2.text(xi, m + 1.0, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 34)
ax2.set_ylabel("Economic FCF Margin (%)", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Cash Flow Profile — CFO, Traditional FCF & Pipeline-Adjusted Economic FCF")
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", ncol=2)
save_fig(fig, "chart_13_free_cash_flow.png",
         "Operating Cash Flow, Traditional FCF & Economic FCF (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 12: Capital Allocation & Reinvestment Intensity (CapEx, Intangibles, Dividends)
# =========================================================================
ppe_c = [-v/1000 for v in row_vals(ws_cf, 16, ANN_COLS)]
int_c = [-v/1000 for v in row_vals(ws_cf, 17, ANN_COLS)]
div_c = [-v/1000 for v in row_vals(ws_cf, 23, ANN_COLS)]

fig, ax = plt.subplots(figsize=(7.5, 4.2))
b1 = np.array(ppe_c)
b2 = b1 + np.array(int_c)
ax.bar(ANN_LABELS, ppe_c, color=NAVY,   width=0.55, label="PP&E CapEx ($50B US Buildout)")
ax.bar(ANN_LABELS, int_c, bottom=b1, color=TEAL,   width=0.55, label="Intangible / Pipeline Licensing Additions")
ax.bar(ANN_LABELS, div_c, bottom=b2, color=GOLD,   width=0.55, label="Shareholder Dividends Paid")
ax.plot(ANN_LABELS, cfo, color=RED, marker="o", linewidth=2.2, label="Operating Cash Flow (CFO)")
ax.set_ylim(0, 32)
ax.set_ylabel("Annual Cash Deployment ($ Billions)", fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Capital Deployment vs. Operating Cash Flow — Self-Funding $50B US Expansion")
ax.legend(loc="upper left", frameon=True, facecolor="white")
save_fig(fig, "chart_14_capital_allocation.png",
         "Capital Deployment (PP&E, Pipeline Intangibles, Dividends) vs. CFO (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 13: Balance Sheet Deleveraging — Gross Debt, Cash & Net Debt / EBITDA
# =========================================================================
gdebt = [v/1000 for v in row_vals(ws_bs, 44, ANN_COLS)]
cash  = [v/1000 for v in row_vals(ws_bs, 7, ANN_COLS)]
ndebt = [v/1000 for v in row_vals(ws_bs, 45, ANN_COLS)]
ebitda_v = [v/1000 for v in row_vals(ws_is, 40, ANN_COLS)]
nd_eb = [ndebt[i] / ebitda_v[i] for i in range(len(ANN_COLS))]

fig, ax1 = plt.subplots(figsize=(7.5, 4.2))
x = np.arange(len(ANN_LABELS))
w = 0.36
ax1.bar(x - w/2, gdebt, width=w, color=NAVY, label="Gross Debt (incl. IFRS 16 Leases)")
ax1.bar(x + w/2, cash,  width=w, color=GREEN, label="Cash & Cash Equivalents")
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylim(0, 48)
ax1.set_ylabel("$ Billions", fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))

ax2 = ax1.twinx()
ax2.plot(x, nd_eb, color=RED, marker="D", linewidth=2.2, label="Net Debt / EBITDA (x)")
for xi, lev in zip(x, nd_eb):
    ax2.text(xi, lev + 0.08, f"{lev:.2f}x", ha="center", fontsize=8, fontweight="bold", color=RED)
ax2.axhline(0, color="#666666", linewidth=0.8)
ax2.set_ylim(-0.6, 2.2)
ax2.set_ylabel("Net Debt / EBITDA (x)", color=RED, fontweight="bold")
ax2.grid(False)
ax1.set_title("Balance Sheet Deleveraging — Rapid Net Cash Convergence by FY2030E (A1 / A+)")
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white")
save_fig(fig, "chart_15_balance_sheet_deleveraging.png",
         "Gross Debt, Cash & Net Debt / EBITDA Deleveraging Path (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

# =========================================================================
# CHART 14: Bear / Base / Bull Scenario Comparison (FY30E Revenue & Target Price)
# =========================================================================
sc_names = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(20% Prob.)"]
sc_rev30 = [float(ws_v["D22"].value)/1000, float(ws_v["D23"].value)/1000, float(ws_v["D24"].value)/1000]
sc_tgt   = [float(ws_v["F22"].value), float(ws_v["F23"].value), float(ws_v["F24"].value)]
sc_cols  = [RED, NAVY, GREEN]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.0, 4.0))
b1 = ax1.bar(sc_names, sc_rev30, color=sc_cols, width=0.52)
ax1.axhline(80.0, color=GOLD, linestyle="--", linewidth=1.3, label="$80B Ambition 2030")
for b, v in zip(b1, sc_rev30):
    ax1.text(b.get_x() + b.get_width()/2, v + 1.5, f"${v:.1f}B", ha="center", fontsize=9.5, fontweight="bold")
ax1.set_ylim(0, 102)
ax1.set_ylabel("FY2030E Total Revenue ($B)", fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax1.set_title("FY2030E Revenue by Scenario")
ax1.legend(loc="upper left", fontsize=8)

b2 = ax2.bar(sc_names, sc_tgt, color=sc_cols, width=0.52)
ax2.axhline(float(ws_dcf["C8"].value), color=ORANGE, linestyle="--", linewidth=1.4, label=f"Current (${ws_dcf['C8'].value:.2f})")
for b, v in zip(b2, sc_tgt):
    ret = (v / float(ws_dcf["C8"].value) - 1) * 100
    ax2.text(b.get_x() + b.get_width()/2, v + 5, f"${v:.0f}\n({ret:+.1f}%)", ha="center", fontsize=9, fontweight="bold")
ax2.set_ylim(0, 295)
ax2.set_ylabel("Blended Implied Share Price ($)", fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax2.set_title("Implied 12M Target Price by Scenario")
ax2.legend(loc="upper left", fontsize=8)
fig.suptitle("Bear / Base / Bull Scenario Outcomes — Prob-Weighted EV: $198.61 (+8.1%)", fontsize=11.5, fontweight="bold", color=NAVY)
save_fig(fig, "chart_16_scenario_comparison.png",
         "Bear / Base / Bull Scenario Comparison — FY2030E Revenue & Implied Target Price",
         "Audited AZN_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

# =========================================================================
# CHART 15: Peer Comps — EV / LTM EBITDA Comparison (8 Global Peers + AZN)
# =========================================================================
peer_rows = list(range(7, 15)) + [22]
p_tkrs = [ws_c.cell(r, 3).value for r in peer_rows]
p_eveb = [float(ws_c.cell(r, 13).value) for r in peer_rows]
p_fpe  = [float(ws_c.cell(r, 14).value) for r in peer_rows]
p_gm   = [float(ws_c.cell(r, 10).value) * 100 for r in peer_rows]
p_om   = [float(ws_c.cell(r, 11).value) * 100 for r in peer_rows]

order_ev = np.argsort(p_eveb)
fig, ax = plt.subplots(figsize=(7.5, 4.3))
bar_cols = [ORANGE if p_tkrs[i] == "AZN" else NAVY for i in order_ev]
bars = ax.barh([p_tkrs[i] for i in order_ev], [p_eveb[i] for i in order_ev], color=bar_cols, height=0.62)
med_ev = float(ws_c["M18"].value)
ax.axvline(med_ev, color=TEAL, linestyle="--", linewidth=1.6, label=f"Peer Median: {med_ev:.1f}x")
for b in bars:
    ax.text(b.get_width() + 0.35, b.get_y() + b.get_height()/2, f"{b.get_width():.1f}x", va="center", fontsize=8.5, fontweight="bold")
ax.set_xlim(0, 32)
ax.set_xlabel("Enterprise Value / LTM EBITDA (x)", fontweight="bold")
ax.set_title("Large-Cap Innovative Biopharma Peer Valuation — EV / LTM EBITDA (USD)")
ax.legend(loc="lower right", frameon=True, facecolor="white")
save_fig(fig, "chart_22_peer_ev_ebitda.png",
         "Comparable Companies — EV / LTM EBITDA vs. Peer Median (2026-11-27)",
         "Yahoo Finance USD-normalized peer data as of 2026-11-27; AZN live model.")

# =========================================================================
# CHART 16: Peer Comps — Forward P/E vs. Gross Margin Quality Scatter
# =========================================================================
fig, ax = plt.subplots(figsize=(7.5, 4.4))
for i, tkr in enumerate(p_tkrs):
    is_azn = (tkr == "AZN")
    ax.scatter(p_gm[i], p_fpe[i], s=180 if is_azn else 100,
               color=ORANGE if is_azn else NAVY, edgecolors="black" if is_azn else "white", linewidth=1.2, zorder=4)
    dx, dy = (0.4, 0.5)
    if tkr == "NVO": dx, dy = (-2.2, 0.7)
    elif tkr == "LLY": dx, dy = (-2.2, -1.4)
    elif tkr == "MRK": dx, dy = (0.4, -1.1)
    ax.annotate(tkr, (p_gm[i], p_fpe[i]), xytext=(p_gm[i] + dx, p_fpe[i] + dy),
                fontsize=9, fontweight="bold", color=ORANGE if is_azn else NAVY)
med_fpe = float(ws_c["N18"].value)
med_gm  = float(ws_c["J18"].value) * 100
ax.axhline(med_fpe, color=TEAL, linestyle="--", linewidth=1.2, label=f"Peer Median Fwd P/E ({med_fpe:.1f}x)")
ax.axvline(med_gm,  color=SLATE, linestyle=":", linewidth=1.2, label=f"Peer Median Gross Margin ({med_gm:.1f}%)")
ax.set_xlim(65, 87)
ax.set_ylim(6, 31)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xlabel("LTM Gross Margin (%)", fontweight="bold")
ax.set_ylabel("Consensus Forward P/E (x)", fontweight="bold")
ax.set_title("Pharma Quality vs. Valuation — Forward P/E vs. Gross Margin (2026-11-27)")
ax.legend(loc="upper left", frameon=True, facecolor="white")
save_fig(fig, "chart_23_peer_pe_vs_margin_scatter.png",
         "Peer Valuation vs. Quality — Forward P/E vs. Gross Margin Scatter",
         "Yahoo Finance USD-normalized peer data (2026-11-27); AZN FY27E Core P/E from audited model.")

# =========================================================================
# CHART 17 (CORE PRIORITY ⭐): DCF 5x5 Sensitivity Heatmap (Float Format!)
# =========================================================================
w_axis = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(67, 72)]
g_axis = [float(ws_dcf.cell(66, c).value) * 100 for c in range(3, 8)]
grid_v = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(67, 72)], dtype=float)

fig, ax = plt.subplots(figsize=(7.6, 4.6))
hm = sns.heatmap(
    grid_v, annot=True, fmt=".2f", cmap="RdYlGn", center=float(ws_dcf["C8"].value),
    xticklabels=[f"{g:.2f}%" for g in g_axis],
    yticklabels=[f"{w:.2f}%" for w in w_axis],
    linewidths=1.0, linecolor="white",
    cbar_kws={"label": "Implied Share Price ($ USD)"},
    annot_kws={"size": 9.5, "weight": "bold"},
    ax=ax
)
# Prefix $ on annotations and highlight center Base cell (2, 2)
for t in ax.texts:
    t.set_text("$" + t.get_text())
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", labelpad=8)
ax.set_title(f"DCF Perpetuity Sensitivity (WACC × g) — Base Center: ${grid_v[2,2]:.2f} vs. Current ${ws_dcf['C8'].value:.2f}")
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png",
         "DCF Sensitivity 2-Way Heatmap (WACC × Terminal Growth Rate g, $/Share)",
         "Audited AZN_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT grid, Base Case).")

# =========================================================================
# CHART 18 (CORE PRIORITY ⭐): Valuation Football Field
# =========================================================================
methods_ff = [
    ("52-Week Trading Range\n(Ref. Only, 0% Wt)",       float(ws_v["C11"].value), float(ws_v["D11"].value), float(ws_v["E11"].value), "#A6A6A6"),
    ("Trading Comps:\nEV / EBITDA (20% Wt)",             float(ws_v["C9"].value),  float(ws_v["D9"].value),  float(ws_v["E9"].value),  TEAL),
    ("Trading Comps:\nForward P/E (20% Wt)",             float(ws_v["C10"].value), float(ws_v["D10"].value), float(ws_v["E10"].value), BLUE),
    ("DCF: Exit EV/EBITDA\nMultiple 14.0x (20% Wt)",     float(ws_v["C8"].value),  float(ws_v["D8"].value),  float(ws_v["E8"].value),  PURPLE),
    ("DCF: Perpetuity Growth\n7.84% / 2.50% (40% Wt)",   float(ws_v["C7"].value),  float(ws_v["D7"].value),  float(ws_v["E7"].value),  NAVY),
    ("Bear / Base / Bull\nBlended Scenarios",            float(ws_v["F22"].value), float(ws_v["F23"].value), float(ws_v["F24"].value), GREEN),
]

fig, ax = plt.subplots(figsize=(7.8, 4.6))
y_ff = np.arange(len(methods_ff))
curr_px = float(ws_dcf["C8"].value)
tgt_px  = float(ws_v["D13"].value)

for i, (lbl, lo, mid, hi, col) in enumerate(methods_ff):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor="#333333", linewidth=0.7)
    ax.plot(mid, i, marker="D", color="white", markeredgecolor="black", markersize=7, zorder=5)
    ax.text(lo - 2.5, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color="#333333")
    ax.text(hi + 2.5, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color="#333333")
    ax.text(mid, i + 0.31, f"Mid: ${mid:.0f}", va="bottom", ha="center", fontsize=7.5, fontweight="bold", color=col)

ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f} (2026-11-27)")
ax.axvline(tgt_px,  color=NAVY, linestyle="-",  linewidth=2.0, label=f"12M Target Price: ${tgt_px:.2f} (+{(tgt_px/curr_px-1)*100:.1f}%, HOLD)")
ax.set_yticks(y_ff)
ax.set_yticklabels([m[0] for m in methods_ff], fontsize=8.5, fontweight="bold")
ax.set_xlim(120, 285)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax.set_xlabel("Implied Equity Value per Ordinary Share (USD)", fontweight="bold")
ax.set_title("AstraZeneca (AZN) — Valuation Football Field Summary ($ / Ordinary Share)")
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95)
save_fig(fig, "chart_32_valuation_football_field.png",
         "Valuation Football Field — DCF, Trading Comps & Scenario Ranges vs. Current & Target Price",
         "Audited AZN_Financial_Model_2026-11-28.xlsx (Valuation Summary tab) & Yahoo Finance (2026-11-27).")

# Write chart_index.txt
idx_lines = [
    "ASTRAZENECA PLC (AZN) — INITIATING COVERAGE CHART INDEX",
    "Generated: 2026-11-28 | Resolution: 300 DPI PNG | Model Source: AZN_Financial_Model_2026-11-28.xlsx",
    "=" * 95,
]
for i, (fn, title, src) in enumerate(chart_index, 1):
    idx_lines.append(f"Figure {i:02d} | {fn}")
    idx_lines.append(f"          Title:  {title}")
    idx_lines.append(f"          Source: {src}")
idx_lines.append("=" * 95)
idx_lines.append(f"Total Charts Generated: {len(chart_index)}")
idx_lines.append("Disclosure-Driven Omissions: SaaS/cohort retention, store-count/unit-economics, and precedent M&A deal charts omitted because AstraZeneca is a global innovative biopharmaceutical company (no subscription cohort disclosures; no active M&A takeout catalyst).")

(CHARTS_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
print(f"\nSUCCESS: Generated {len(chart_index)} charts and chart_index.txt in {CHARTS_DIR}")
