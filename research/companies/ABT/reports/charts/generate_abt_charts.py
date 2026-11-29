#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for Abbott Laboratories (NYSE: ABT)
Reads cached values directly from the recalculated ABT_Financial_Model_2026-11-28.xlsx,
verified SEC filing extracts, and Yahoo Finance 5-year daily market history.
Generates 18 institutional PNG charts + chart_index.txt.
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
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/ABT/models/ABT_Financial_Model_2026-11-28.xlsx"
DATA_DIR = REPO / "research/companies/ABT/data"
OUT_DIR = REPO / "research/companies/ABT/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["text.parse_math"] = False
DPI = 300

NAVY   = "#1F4E79"
BLUE   = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL   = "#2B8CBE"
GREEN  = "#548235"
ORANGE = "#ED7D31"
RED    = "#C00000"
GREY   = "#7F7F7F"
LTGREY = "#BFBFBF"
GOLD   = "#BF9000"

# Load cached workbook data
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_sum  = wb["Valuation Summary"]

with open(DATA_DIR / "scenario_outputs.json") as f:
    SCEN = json.load(f)

with open(DATA_DIR / "peer_comps_data.json") as f:
    PEERS = json.load(f)

# Helper to pull row values across annual columns (skipping col 6 LTM stub for clean annual time series FY22A..FY31E)
ANNUAL_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
ANNUAL_YRS  = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def row_vals(ws, r, cols=ANNUAL_COLS):
    return [float(ws.cell(r, c).value or 0.0) for c in cols]

def finish_chart(fig, fname, src_text):
    fig.text(0.01, 0.01, f"Source: {src_text}", fontsize=8.2, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    plt.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_manifest = []

def reg(fname, fig_num, title, section, source):
    chart_manifest.append((fname, fig_num, title, section, source))

# =============================================================================
# CHART 01: Stock Price Performance (12M Price + 50/200-DMA & 5Y Relative Indexed)
# =============================================================================
df_px = pd.read_csv(DATA_DIR / "price_history_5y.csv", index_col=0, parse_dates=True).dropna()
df_ohlcv = pd.read_csv(DATA_DIR / "abt_ohlcv_5y.csv", index_col=0, parse_dates=True)
df_ohlcv["MA50"] = df_ohlcv["Close"].rolling(50).mean()
df_ohlcv["MA200"] = df_ohlcv["Close"].rolling(200).mean()

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 6.4), gridspec_kw={"height_ratios": [1.15, 1.0]})
# Top: 24M Daily ABT Price + 50/200-DMA + Target Line
sub24 = df_ohlcv.loc[df_ohlcv.index >= "2024-11-27"]
ax1.plot(sub24.index, sub24["Close"], color=NAVY, lw=2.0, label="ABT Close ($108.07)")
ax1.plot(sub24.index, sub24["MA50"], color=ORANGE, lw=1.2, ls="--", label="50-Day MA")
ax1.plot(sub24.index, sub24["MA200"], color=GREY, lw=1.2, ls=":", label="200-Day MA")
ax1.axhline(131.0, color=GREEN, lw=1.4, ls="-.", label="12M Target Price ($131.00)")
ax1.fill_between(sub24.index, sub24["Close"], sub24["Close"].min()*0.95, color=LTBLUE, alpha=0.12)
ax1.set_ylabel("Share Price ($)", fontweight="bold", fontsize=10)
ax1.set_title("Figure 1 - Abbott Laboratories (ABT) 24-Month Share Price & 5-Year Relative Performance", fontweight="bold", fontsize=12.5, pad=10)
ax1.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

# Bottom: 5Y Indexed Relative Performance (100 = Nov 2021)
idx5 = df_px / df_px.iloc[0] * 100.0
ax2.plot(idx5.index, idx5["ABT"], color=NAVY, lw=2.0, label=f"ABT ({idx5['ABT'].iloc[-1]-100:+.1f}%)")
ax2.plot(idx5.index, idx5["^GSPC"], color=ORANGE, lw=1.5, label=f"S&P 500 ({idx5['^GSPC'].iloc[-1]-100:+.1f}%)")
ax2.plot(idx5.index, idx5["XLV"], color=GREEN, lw=1.4, ls="--", label=f"Health Care XLV ({idx5['XLV'].iloc[-1]-100:+.1f}%)")
ax2.plot(idx5.index, idx5["IHI"], color=LTBLUE, lw=1.4, ls=":", label=f"US MedTech IHI ({idx5['IHI'].iloc[-1]-100:+.1f}%)")
ax2.axhline(100, color="#999999", lw=0.8, ls="-")
ax2.set_ylabel("Indexed (Nov 2021 = 100)", fontweight="bold", fontsize=10)
ax2.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

src1 = "Yahoo Finance daily closing prices through 2026-11-27; Target Price per ABT Financial Model."
finish_chart(fig, "chart_01_stock_price_performance.png", src1)
reg("chart_01_stock_price_performance.png", 1, "ABT 24-Month Share Price & 5-Year Relative Performance", "Page 1 / Executive Summary", src1)

# =============================================================================
# CHART 02: Consolidated Revenue & YoY Growth (FY22A–FY31E)
# =============================================================================
revs = [v / 1000.0 for v in row_vals(ws_is, 6)]
rev_g = [None] + [v * 100.0 for v in row_vals(ws_is, 7)[1:]]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(ANNUAL_YRS))
bar_colors = [NAVY]*4 + [BLUE]*6
bars = ax.bar(x, revs, width=0.58, color=bar_colors, alpha=0.90, label="Consolidated Net Sales ($B)")
for i, b in enumerate(bars):
    ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.9, f"${revs[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax.axvline(3.5, color=GREY, ls="--", lw=1.1)
ax.text(3.62, max(revs)*1.07, "Projected (Incl. Exact Sciences) ->", fontsize=8.5, color=GREY, fontweight="bold")
ax.set_ylim(0, max(revs)*1.18)
ax.set_ylabel("Consolidated Net Sales ($ Billions)", fontweight="bold", fontsize=10)
ax.set_xticks(x); ax.set_xticklabels(ANNUAL_YRS, fontsize=9.5)

ax2 = ax.twinx()
ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, ms=6, label="YoY Revenue Growth (%)")
for i in range(1, len(x)):
    ax2.text(x[i], rev_g[i]+0.8, f"{rev_g[i]:+.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
ax2.axhline(0, color="#BBBBBB", lw=0.7)
ax2.set_ylim(-14, 22)
ax2.set_ylabel("YoY Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax2.grid(False)

ax.set_title("Figure 2 - Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E)", fontweight="bold", fontsize=12.5, pad=12)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
src2 = "Abbott FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION]."
finish_chart(fig, "chart_02_revenue_and_growth.png", src2)
reg("chart_02_revenue_and_growth.png", 2, "Consolidated Revenue & YoY Growth Trajectory (FY22A–FY31E)", "Financial Analysis", src2)

# =============================================================================
# CHART 03 (PRIORITY): Revenue by Segment — Stacked Area (FY22A–FY31E)
# =============================================================================
seg_md   = [v/1000.0 for v in row_vals(ws_rev, 6)]
seg_dx   = [v/1000.0 for v in row_vals(ws_rev, 8)]
seg_nut  = [v/1000.0 for v in row_vals(ws_rev, 10)]
seg_epd  = [v/1000.0 for v in row_vals(ws_rev, 12)]

fig, ax = plt.subplots(figsize=(9.2, 5.1))
ax.stackplot(
    x, seg_md, seg_dx, seg_nut, seg_epd,
    labels=["Medical Devices (CGM, EP, Structural Heart)", "Diagnostic Products (incl. Exact Sciences from Mar '26)",
            "Nutritional Products (Planned Spin-Off by End-2027)", "Established Pharmaceuticals (EPD — Emerging Markets)"],
    colors=[NAVY, BLUE, ORANGE, GREEN], alpha=0.88
)
ax.axvline(3.5, color="#333333", ls="--", lw=1.2)
ax.text(3.62, 68, "Projected ->", fontsize=9, fontweight="bold", color="#333333")
ax.set_xticks(x); ax.set_xticklabels(ANNUAL_YRS, fontsize=9.5)
ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", fontsize=10.5)
ax.set_ylim(0, 78)
ax.set_title("Figure 3 - Revenue by Reportable Segment (FY2022A–FY2031E)", fontweight="bold", fontsize=12.5, pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src3 = "Abbott FY2023 & FY2025 10-K Note 16, Q3 2026 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION]."
finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", src3)
reg("chart_03_revenue_by_product_stacked_area.png", 3, "Revenue by Reportable Segment — Stacked Area (FY22A–FY31E)", "Financial Analysis / Revenue Model", src3)

# =============================================================================
# CHART 04 (PRIORITY): Revenue by Geography — Stacked Bar (FY22A–FY31E)
# =============================================================================
geo_us   = [v/1000.0 for v in row_vals(ws_rev, 28)]
geo_intl = [v/1000.0 for v in row_vals(ws_rev, 30)]

fig, ax = plt.subplots(figsize=(9.2, 5.0))
ax.bar(x, geo_us, width=0.60, color=NAVY, label="United States ($B)")
ax.bar(x, geo_intl, width=0.60, bottom=geo_us, color=LTBLUE, label="International ($B)")
for i in range(len(x)):
    tot = geo_us[i] + geo_intl[i]
    us_pct = geo_us[i] / tot * 100
    ax.text(x[i], geo_us[i]/2, f"{us_pct:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax.text(x[i], tot + 0.9, f"${tot:.1f}B", ha="center", va="bottom", color="#222222", fontsize=8.5, fontweight="bold")
ax.axvline(3.5, color="#333333", ls="--", lw=1.1)
ax.text(3.62, 74, "Post-Exact Sciences U.S. Mix Step-Up ->", fontsize=8.5, fontweight="bold", color="#333333")
ax.set_xticks(x); ax.set_xticklabels(ANNUAL_YRS, fontsize=9.5)
ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", fontsize=10.5)
ax.set_ylim(0, 80)
ax.set_title("Figure 4 - Revenue by Geography: U.S. vs. International (FY2022A–FY2031E)", fontweight="bold", fontsize=12.5, pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src4 = "Abbott FY2023 & FY2025 10-K Note 16, Q3 2026 10-Q Item 2; FY2026E–FY2031E Base Case [ASSUMPTION]."
finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", src4)
reg("chart_04_revenue_by_geography_stacked_bar.png", 4, "Revenue by Geography: U.S. vs. International (FY22A–FY31E)", "Financial Analysis / Revenue Model", src4)

# =============================================================================
# CHART 05: Medical Devices 7-Division Breakdown (FY23A–FY25A + 9M26 YoY)
# =============================================================================
md_divs = ["Diabetes Care\n(FreeStyle Libre)", "Vascular", "Electrophysiology\n(Volt PFA)", "Rhythm Mgmt\n(Aveir DR)", "Structural Heart\n(Mitra/TriClip)", "Heart Failure\n(HeartMate 3)", "Neuromodulation"]
md_23 = [5761, 2681, 2195, 2255, 1944, 1161, 890]
md_24 = [6805, 2837, 2467, 2390, 2246, 1279, 962]
md_25 = [7998, 2995, 2764, 2649, 2523, 1448, 1010]
md_9m26_g = [10.0, 7.0, 15.2, 12.1, 6.5, 9.7, 2.4]  # Comparable/Reported growth per Q3'26 ER (Structural Heart 6.5% comparable ex-Amulet)

fig, ax = plt.subplots(figsize=(9.5, 5.1))
xi = np.arange(len(md_divs))
w = 0.26
ax.bar(xi - w, [v/1000 for v in md_23], w, color=LTGREY, label="FY2023A")
ax.bar(xi,     [v/1000 for v in md_24], w, color=LTBLUE, label="FY2024A")
b25 = ax.bar(xi + w, [v/1000 for v in md_25], w, color=NAVY, label="FY2025A")
for i, b in enumerate(b25):
    ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.15, f"${md_25[i]/1000:.2f}B\n(9M26: +{md_9m26_g[i]:.1f}%)",
            ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
ax.set_xticks(xi); ax.set_xticklabels(md_divs, fontsize=8.8)
ax.set_ylabel("Annual Revenue ($ Billions)", fontweight="bold", fontsize=10)
ax.set_ylim(0, 9.6)
ax.set_title("Figure 5 - Medical Devices 7-Division Revenue Expansion (FY2023A–FY2025A & 9M 2026 Growth)", fontweight="bold", fontsize=12, pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src5 = "Abbott FY2025 Form 10-K Item 7 (p. 27) and Q3 2026 Earnings Release (Structural Heart 9M26 shown on comparable basis)."
finish_chart(fig, "chart_05_medical_devices_subsegments.png", src5)
reg("chart_05_medical_devices_subsegments.png", 5, "Medical Devices 7-Division Revenue Expansion (FY23A–FY25A)", "Company 101 / Products", src5)

# =============================================================================
# CHART 06: Top Disclosed International Countries (FY23A–FY25A, 10-K Note 16)
# =============================================================================
ctry = ["Germany", "China", "Switzerland", "India", "Japan", "United Kingdom"]
c23  = [2345, 2253, 1638, 1750, 1513, 991]
c24  = [2539, 2113, 1747, 1817, 1441, 1185]
c25  = [2759, 1907, 1871, 1871, 1475, 1340]

fig, ax = plt.subplots(figsize=(9.0, 4.7))
xc = np.arange(len(ctry))
ax.bar(xc - w, c23, w, color=LTGREY, label="FY2023A")
ax.bar(xc,     c24, w, color=LTBLUE, label="FY2024A")
bc25 = ax.bar(xc + w, c25, w, color=[NAVY, RED, NAVY, GREEN, NAVY, BLUE], label="FY2025A (China VBP in Red)")
for i, b in enumerate(bc25):
    chg = (c25[i]/c23[i]-1)*100
    ax.text(b.get_x()+b.get_width()/2, b.get_height()+40, f"${c25[i]:,}\n({chg:+.1f}% 2Y)",
            ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=RED if ctry[i]=="China" else NAVY)
ax.set_xticks(xc); ax.set_xticklabels(ctry, fontsize=9.5)
ax.set_ylabel("Net Sales ($ Millions)", fontweight="bold", fontsize=10)
ax.set_ylim(0, 3300)
ax.set_title("Figure 6 - Top Disclosed Non-U.S. Markets: China VBP Headwind vs. Broad Growth (FY2023A–FY2025A)", fontweight="bold", fontsize=11.8, pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src6 = "Abbott FY2025 Form 10-K Note 16 (p. 75); United States ($17,126M in FY25) & All Other ($15,979M) excluded for scale."
finish_chart(fig, "chart_06_top_countries_revenue.png", src6)
reg("chart_06_top_countries_revenue.png", 6, "Top Disclosed Non-U.S. Markets (FY23A–FY25A)", "Company 101 / Geographic Footprint", src6)

# =============================================================================
# CHART 07: Segment Operating Margins Comparison (FY23A, FY24A, FY25A, 9M26A)
# =============================================================================
segs_m = ["Medical Devices", "Established Pharma\n(EPD)", "Diagnostic Products\n(incl. EXAS in 9M26)", "Nutritional Products\n(Spin-Off Candidate)"]
m23 = [5306/16887*100, 1206/5066*100, 2433/9988*100, 1333/8154*100]
m24 = [6153/18986*100, 1233/5194*100, 2073/9341*100, 1505/8413*100]
m25 = [7212/21387*100, 1290/5536*100, 1740/8937*100, 1558/8451*100]
m9m26 = [5770/17218*100, 1206/4539*100, 1503/8577*100, 1063/6423*100]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
xm = np.arange(len(segs_m))
w4 = 0.19
ax.bar(xm - 1.5*w4, m23, w4, color=LTGREY, label="FY2023A")
ax.bar(xm - 0.5*w4, m24, w4, color=LTBLUE, label="FY2024A")
ax.bar(xm + 0.5*w4, m25, w4, color=BLUE,   label="FY2025A")
b9m = ax.bar(xm + 1.5*w4, m9m26, w4, color=NAVY, label="9M 2026A")
for i, b in enumerate(b9m):
    ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.6, f"{m9m26[i]:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(xm); ax.set_xticklabels(segs_m, fontsize=9.2)
ax.set_ylabel("Segment Operating Margin (%)", fontweight="bold", fontsize=10)
ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_ylim(0, 40)
ax.set_title("Figure 7 - Segment Operating Margin Profiles: Why Nutrition Spin-Off Upgrades RemainCo Quality", fontweight="bold", fontsize=11.8, pad=12)
ax.legend(loc="upper right", ncol=4, frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src7 = "Abbott FY2025 Form 10-K Note 16 & Q3 2026 Form 10-Q Note 15 (prior to unallocated corporate, SBC & intangible amortization)."
finish_chart(fig, "chart_07_segment_profitability_margins.png", src7)
reg("chart_07_segment_profitability_margins.png", 7, "Segment Operating Margin Profiles (FY23A–9M26A)", "Financial Analysis / Margins", src7)

# =============================================================================
# CHART 08: Consolidated Margin Trajectory (Gross ex-Amort, EBITDA, Adj Op, GAAP EBIT)
# =============================================================================
gm_ex = [v*100 for v in row_vals(ws_is, 11)]
ebitda_m = [v*100 for v in row_vals(ws_is, 40)]
adj_op_m = [v*100 for v in row_vals(ws_is, 44)]
gaap_ebit_m = [v*100 for v in row_vals(ws_is, 21)]

fig, ax = plt.subplots(figsize=(9.2, 5.0))
ax.plot(x, gm_ex, color=NAVY, marker="s", lw=2.2, label="Gross Margin (excl. Amortization)")
ax.plot(x, ebitda_m, color=GREEN, marker="o", lw=2.2, label="GAAP EBITDA Margin")
ax.plot(x, adj_op_m, color=BLUE, marker="^", lw=2.0, ls="--", label="Adjusted Operating Margin (Non-GAAP)")
ax.plot(x, gaap_ebit_m, color=ORANGE, marker="D", lw=2.0, label="GAAP EBIT Margin (incl. EXAS Amort. & FY26 Legal)")
ax.axvline(3.5, color=GREY, ls="--", lw=1.1)
ax.annotate("FY26E GAAP dip:\n$1.07B Legal + $3.0B Amort.", xy=(4, gaap_ebit_m[4]), xytext=(4.3, 7.5),
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.1), fontsize=8, color=RED, fontweight="bold")
for idx in [0, 3, 4, 9]:
    ax.text(x[idx], gm_ex[idx]+1.2, f"{gm_ex[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(x[idx], ebitda_m[idx]+1.2, f"{ebitda_m[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax.set_xticks(x); ax.set_xticklabels(ANNUAL_YRS, fontsize=9.5)
ax.set_ylabel("Margin (% of Net Sales)", fontweight="bold", fontsize=10)
ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_ylim(5, 68)
ax.set_title("Figure 8 - Consolidated Profitability & Margin Expansion Trajectory (FY2022A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
ax.legend(loc="center right", bbox_to_anchor=(0.99, 0.62), frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src8 = "Abbott FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION]."
finish_chart(fig, "chart_08_gross_and_operating_margins.png", src8)
reg("chart_08_gross_and_operating_margins.png", 8, "Consolidated Profitability & Margin Expansion (FY22A–FY31E)", "Financial Analysis / Margins", src8)

# =============================================================================
# CHART 09: GAAP vs. Non-GAAP Adjusted Diluted EPS (FY22A–FY31E)
# =============================================================================
gaap_eps = row_vals(ws_is, 33)
adj_eps  = row_vals(ws_is, 46)

fig, ax = plt.subplots(figsize=(9.2, 4.9))
w2 = 0.36
ax.bar(x - w2/2, gaap_eps, w2, color=LTBLUE, label="GAAP Diluted EPS ($)")
b_adj = ax.bar(x + w2/2, adj_eps, w2, color=NAVY, label="Non-GAAP Adjusted Diluted EPS ($)")
for i in range(len(x)):
    ax.text(x[i] + w2/2, adj_eps[i] + 0.18, f"${adj_eps[i]:.2f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.annotate("FY24 GAAP $7.64 incl.\n$6.4B non-cash tax benefit", xy=(2 - w2/2, gaap_eps[2]), xytext=(1.5, 9.2),
            arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.1), fontsize=8, color=ORANGE, fontweight="bold")
ax.axvline(3.5, color=GREY, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANNUAL_YRS, fontsize=9.5)
ax.set_ylabel("Diluted Earnings Per Share ($)", fontweight="bold", fontsize=10)
ax.set_ylim(0, 11.2)
ax.set_title("Figure 9 - GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2022A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src9 = "Abbott Earnings Releases & Form 10-K/10-Q; FY2026E–FY2031E Base Case [ASSUMPTION] (FY26E Guidance: $5.50–$5.55)."
finish_chart(fig, "chart_09_gaap_vs_adjusted_eps.png", src9)
reg("chart_09_gaap_vs_adjusted_eps.png", 9, "GAAP vs. Non-GAAP Adjusted Diluted EPS (FY22A–FY31E)", "Financial Analysis / Earnings", src9)

# =============================================================================
# CHART 10: Operating Cash Flow, CapEx & Levered Free Cash Flow (FY22A–FY31E)
# =============================================================================
cfo   = [v/1000.0 for v in row_vals(ws_cf, 12)]
capex = [abs(v)/1000.0 for v in row_vals(ws_cf, 16)]
fcf   = [v/1000.0 for v in row_vals(ws_cf, 32)]
fcf_m = [v*100.0 for v in row_vals(ws_cf, 33)]

fig, ax = plt.subplots(figsize=(9.2, 5.0))
ax.bar(x - 0.25, cfo, 0.25, color=LTBLUE, label="Operating Cash Flow ($B)")
bf = ax.bar(x, fcf, 0.25, color=NAVY, label="Levered Free Cash Flow ($B)")
ax.bar(x + 0.25, capex, 0.25, color=ORANGE, label="Capital Expenditures ($B)")
for i in range(len(x)):
    ax.text(x[i], fcf[i]+0.3, f"${fcf[i]:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax.axvline(3.5, color=GREY, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANNUAL_YRS, fontsize=9.5)
ax.set_ylabel("$ Billions", fontweight="bold", fontsize=10)
ax.set_ylim(0, 22)

ax2 = ax.twinx()
ax2.plot(x, fcf_m, color=GREEN, marker="o", lw=2.0, label="FCF Margin (% of Sales)")
ax2.set_ylabel("FCF Margin (%)", fontweight="bold", fontsize=10, color=GREEN)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax2.set_ylim(0, 30)
ax2.grid(False)

ax.set_title("Figure 10 - Cash Flow Generation: CFO, CapEx & Levered Free Cash Flow (FY2022A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", ncol=2, frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
src10 = "Abbott FY2023/FY2025 Form 10-K Cash Flows; FY2026E–FY2031E Base Case [ASSUMPTION]."
finish_chart(fig, "chart_10_fcf_and_conversion.png", src10)
reg("chart_10_fcf_and_conversion.png", 10, "Cash Flow Generation: CFO, CapEx & Free Cash Flow (FY22A–FY31E)", "Financial Analysis / Cash Flow", src10)

# =============================================================================
# CHART 11: Dividend King Track Record & Shareholder Capital Returns (FY22A–FY31E)
# =============================================================================
div_paid = [abs(v)/1000.0 for v in row_vals(ws_cf, 23)]
buybacks = [abs(v)/1000.0 for v in row_vals(ws_cf, 21)]
dps      = row_vals(ws_is, 47)

fig, ax = plt.subplots(figsize=(9.2, 4.9))
ax.bar(x, div_paid, width=0.56, color=NAVY, label="Cash Dividends Paid ($B)")
ax.bar(x, buybacks, width=0.56, bottom=div_paid, color=LTBLUE, label="Share Repurchases ($B)")
for i in range(len(x)):
    tot = div_paid[i] + buybacks[i]
    ax.text(x[i], tot + 0.15, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(3.5, color=GREY, ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANNUAL_YRS, fontsize=9.5)
ax.set_ylabel("Capital Returned ($ Billions)", fontweight="bold", fontsize=10)
ax.set_ylim(0, 10.2)

ax2 = ax.twinx()
ax2.plot(x, dps, color=ORANGE, marker="D", lw=2.2, ms=6, label="Annual Dividend Per Share ($)")
for i in [0, 3, 4, 9]:
    ax2.text(x[i], dps[i]+0.12, f"${dps[i]:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
ax2.set_ylabel("Annual Dividend Per Share ($)", fontweight="bold", fontsize=10, color=ORANGE)
ax2.set_ylim(1.0, 4.2)
ax2.grid(False)

ax.set_title("Figure 11 - 54-Year Dividend King Track Record & Capital Return Allocation (FY2022A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
src11 = "Abbott FY2025 10-K, Q3 2026 10-Q (411 consecutive quarterly dividends since 1924); FY2026E–FY2031E [ASSUMPTION]."
finish_chart(fig, "chart_11_dividend_king_history.png", src11)
reg("chart_11_dividend_king_history.png", 11, "Dividend King Track Record & Capital Returns (FY22A–FY31E)", "Financial Analysis / Capital Allocation", src11)

# =============================================================================
# CHART 12: Post-Exact Sciences Balance Sheet Deleveraging Roadmap (FY22A–FY31E)
# =============================================================================
gross_debt = [v/1000.0 for v in row_vals(ws_bs, 46)]
cash_st    = [v/1000.0 for v in row_vals(ws_bs, 47)]
net_debt   = [v/1000.0 for v in row_vals(ws_bs, 48)]
nd_ebitda  = row_vals(ws_bs, 49)

fig, ax = plt.subplots(figsize=(9.2, 4.9))
ax.bar(x - 0.20, gross_debt, 0.38, color=NAVY, label="Total Gross Debt ($B)")
ax.bar(x + 0.20, cash_st, 0.38, color=GREEN, label="Cash & Short-Term Investments ($B)")
ax.axvline(3.5, color=RED, ls="--", lw=1.2)
ax.text(3.62, 33.0, "$20B Exact Sciences Senior Notes\n-> Rapid FCF Deleveraging", fontsize=8.3, color=RED, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ANNUAL_YRS, fontsize=9.5)
ax.set_ylabel("$ Billions", fontweight="bold", fontsize=10)
ax.set_ylim(0, 38)

ax2 = ax.twinx()
ax2.plot(x, nd_ebitda, color=ORANGE, marker="o", lw=2.3, ms=6, label="Net Debt / GAAP EBITDA (x)")
ax2.axhline(0, color="#999999", lw=0.8)
for i in [3, 4, 5, 7, 9]:
    ax2.text(x[i], nd_ebitda[i]+0.15, f"{nd_ebitda[i]:.1f}x", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
ax2.set_ylabel("Net Debt / EBITDA (x)", fontweight="bold", fontsize=10, color=ORANGE)
ax2.set_ylim(-0.8, 3.2)
ax2.grid(False)

ax.set_title("Figure 12 - Post-Exact Sciences Balance Sheet & Deleveraging Trajectory (FY2022A–FY2031E)", fontweight="bold", fontsize=11.8, pad=12)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
src12 = "Abbott FY2025 10-K, Mar 2026 Debt 8-K, Q3 2026 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION]."
finish_chart(fig, "chart_12_deleveraging_roadmap.png", src12)
reg("chart_12_deleveraging_roadmap.png", 12, "Post-Exact Sciences Deleveraging Roadmap (FY22A–FY31E)", "Financial Analysis / Balance Sheet", src12)

# =============================================================================
# CHART 13: Bear / Base / Bull Scenario Trajectories (Revenue & Adj. EPS)
# =============================================================================
p_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
xp = np.arange(len(p_yrs))

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
for cname, colr, ls in [("Bull", GREEN, "--"), ("Base", NAVY, "-"), ("Bear", RED, ":")]:
    rv = [v/1000.0 for v in SCEN[cname]["rev_26_31"]]
    ep = SCEN[cname]["adj_eps_26_31"]
    ax1.plot(xp, rv, color=colr, ls=ls, marker="o", lw=2.2, label=f"{cname} (FY31E: ${rv[-1]:.1f}B)")
    ax2.plot(xp, ep, color=colr, ls=ls, marker="s", lw=2.2, label=f"{cname} (FY31E: ${ep[-1]:.2f})")

ax1.fill_between(xp, [v/1000 for v in SCEN["Bear"]["rev_26_31"]], [v/1000 for v in SCEN["Bull"]["rev_26_31"]], color=LTBLUE, alpha=0.14)
ax2.fill_between(xp, SCEN["Bear"]["adj_eps_26_31"], SCEN["Bull"]["adj_eps_26_31"], color=LTBLUE, alpha=0.14)
ax1.set_title("Consolidated Revenue ($B)", fontweight="bold", fontsize=11)
ax2.set_title("Adjusted Diluted EPS ($)", fontweight="bold", fontsize=11)
for a in (ax1, ax2):
    a.set_xticks(xp); a.set_xticklabels(p_yrs, fontsize=9)
    a.legend(loc="upper left", frameon=False, fontsize=8.5)
    a.spines["top"].set_visible(False); a.spines["right"].set_visible(False)
fig.suptitle("Figure 13 - Bear / Base / Bull Financial Scenario Projections (FY2026E–FY2031E)", fontweight="bold", fontsize=12.5, y=1.01)
src13 = "ABT Financial Model (Scenarios tab — single live Case toggle 1=Bear, 2=Base, 3=Bull) [ASSUMPTION]."
finish_chart(fig, "chart_13_scenario_comparison.png", src13)
reg("chart_13_scenario_comparison.png", 13, "Bear / Base / Bull Financial Scenario Trajectories", "Scenario Analysis", src13)

# =============================================================================
# CHART 14: Comparable Companies Trading Multiples Bar Chart (EV/NTM EBITDA & NTM P/E)
# =============================================================================
p_tkrs, p_ebitda_m, p_pe = [], [], []
for r in range(6, 14):
    p_tkrs.append(ws_comp.cell(r, 2).value)
    p_ebitda_m.append(float(ws_comp.cell(r, 13).value))
    p_pe.append(float(ws_comp.cell(r, 14).value))
p_tkrs.append("ABT\n(Model)")
p_ebitda_m.append(float(ws_comp.cell(20, 13).value))
p_pe.append(float(ws_comp.cell(20, 14).value))
med_ebitda = float(ws_comp.cell(16, 13).value)
med_pe = float(ws_comp.cell(16, 14).value)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
xp2 = np.arange(len(p_tkrs))
c_bars = [LTBLUE]*8 + [ORANGE]

b1 = ax1.bar(xp2, p_ebitda_m, color=c_bars, width=0.62)
ax1.axhline(med_ebitda, color=NAVY, ls="--", lw=1.6, label=f"Peer Median: {med_ebitda:.1f}x")
for i, b in enumerate(b1):
    ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.4, f"{p_ebitda_m[i]:.1f}x", ha="center", fontsize=8, fontweight="bold")
ax1.set_title("EV / NTM EBITDA (x)", fontweight="bold", fontsize=11)
ax1.set_ylim(0, 28.5)

b2 = ax2.bar(xp2, p_pe, color=c_bars, width=0.62)
ax2.axhline(med_pe, color=NAVY, ls="--", lw=1.6, label=f"Peer Median: {med_pe:.1f}x")
for i, b in enumerate(b2):
    ax2.text(b.get_x()+b.get_width()/2, b.get_height()+0.5, f"{p_pe[i]:.1f}x", ha="center", fontsize=8, fontweight="bold")
ax2.set_title("NTM P/E (x)", fontweight="bold", fontsize=11)
ax2.set_ylim(0, 36)

for a in (ax1, ax2):
    a.set_xticks(xp2); a.set_xticklabels(p_tkrs, fontsize=8.5)
    a.legend(loc="upper left", frameon=False, fontsize=9)
    a.spines["top"].set_visible(False); a.spines["right"].set_visible(False)
fig.suptitle("Figure 14 - Diversified MedTech & Diagnostics Peer Trading Multiples (ABT at 13%–17% Discount)", fontweight="bold", fontsize=12, y=1.01)
src14 = "Yahoo Finance closing prices & consensus NTM estimates (2026-11-27); ABT reflects FY2027E Base Case."
finish_chart(fig, "chart_14_peer_multiples_bar.png", src14)
reg("chart_14_peer_multiples_bar.png", 14, "Diversified MedTech & Diagnostics Peer Multiples", "Valuation / Comparable Companies", src14)

# =============================================================================
# CHART 15: Peer EBITDA Margin vs. EV/NTM EBITDA Scatter Plot
# =============================================================================
p_mgn = [float(ws_comp.cell(r, 9).value)*100 for r in range(6, 14)] + [float(ws_comp.cell(20, 9).value)*100]
p_mcap = [float(ws_comp.cell(r, 4).value)/1000.0 for r in range(6, 14)] + [float(ws_comp.cell(20, 4).value)/1000.0]

fig, ax = plt.subplots(figsize=(8.8, 4.9))
for i in range(len(p_tkrs)):
    is_abt = (i == 8)
    ax.scatter(p_mgn[i], p_ebitda_m[i], s=p_mcap[i]*2.4 + 60,
               color=ORANGE if is_abt else NAVY, alpha=0.82, edgecolors="white", lw=1.2, zorder=4 if is_abt else 3)
    lbl = "ABT ($189B)" if is_abt else p_tkrs[i]
    dx = 0.25 if p_tkrs[i] not in ("MDT", "BDX") else -0.6
    dy = 0.55 if not is_abt else -1.1
    ax.text(p_mgn[i]+dx, p_ebitda_m[i]+dy, lbl, fontsize=9, fontweight="bold" if is_abt else "normal",
            color=RED if is_abt else "#222222")

# Trendline across peers
coef = np.polyfit(p_mgn[:8], p_ebitda_m[:8], 1)
xs_fit = np.linspace(24.5, 33.0, 50)
ax.plot(xs_fit, np.polyval(coef, xs_fit), color=GREY, ls="--", lw=1.2, label="Peer Regression Trend")
ax.set_xlabel("EBITDA Margin (%)", fontweight="bold", fontsize=10.5)
ax.set_ylabel("EV / NTM EBITDA (x)", fontweight="bold", fontsize=10.5)
ax.set_xlim(24.5, 33.5); ax.set_ylim(11, 27)
ax.set_title("Figure 15 - Peer Positioning: EBITDA Margin vs. EV / NTM EBITDA (Bubble Size = Market Cap)", fontweight="bold", fontsize=11.8, pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src15 = "Yahoo Finance (2026-11-27) & ABT Financial Model (Comparable Companies tab)."
finish_chart(fig, "chart_15_comps_margin_vs_multiple.png", src15)
reg("chart_15_comps_margin_vs_multiple.png", 15, "Peer Positioning: EBITDA Margin vs. EV / NTM EBITDA", "Valuation / Comparable Companies", src15)

# =============================================================================
# CHART 28 (PRIORITY): DCF Sensitivity 5x5 Heatmap (Float-Safe Formatting!)
# =============================================================================
wacc_ax = [float(ws_dcf.cell(r, 2).value)*100.0 for r in range(78, 83)]
tg_ax   = [float(ws_dcf.cell(77, c).value)*100.0 for c in range(3, 8)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(78, 83)], dtype=float)

df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in tg_ax])
fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(
    df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=108.07,
    cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
    annot_kws={"size": 10, "weight": "bold"}, ax=ax
)
# Highlight Base Case center cell (row 2, col 2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
ax.set_title("Figure 28 - DCF Sensitivity Analysis: Implied Share Price ($/sh, Perpetuity Method)", fontweight="bold", fontsize=11.8, pad=12)
plt.yticks(rotation=0)
src28 = "ABT Financial Model (DCF tab Table 5A; Base Case center cell = $128.74 at 7.77% WACC & 2.50% g; Current = $108.07)."
finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", src28)
reg("chart_28_dcf_sensitivity_heatmap.png", 28, "DCF Sensitivity Analysis 5x5 Heatmap (WACC vs. Terminal g)", "Valuation / DCF", src28)

# =============================================================================
# CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
# =============================================================================
pv_exp = float(ws_dcf["C51"].value)/1000.0
pv_tv  = float(ws_dcf["C52"].value)/1000.0
ev_val = float(ws_dcf["C53"].value)/1000.0
g_debt = float(ws_dcf["C54"].value)/1000.0   # negative
nci_v  = float(ws_dcf["C56"].value)/1000.0   # negative
cash_v = float(ws_dcf["C57"].value)/1000.0   # positive
inv_v  = float(ws_dcf["C58"].value)/1000.0   # positive
eq_val = float(ws_dcf["C59"].value)/1000.0

steps  = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (g=2.5%)", "Implied\nEnterprise Val.", "Less:\nGross Debt", "Less:\nNCI", "Plus: Cash &\nUnrestr. Inv.", "Implied\nEquity Value"]
vals_w = [pv_exp, pv_tv, ev_val, g_debt, nci_v, cash_v + inv_v, eq_val]
bottoms = [0, pv_exp, 0, ev_val + g_debt, ev_val + g_debt + nci_v, ev_val + g_debt + nci_v, 0]
heights = [pv_exp, pv_tv, ev_val, abs(g_debt), abs(nci_v), cash_v + inv_v, eq_val]
wf_cols = [BLUE, LTBLUE, NAVY, RED, RED, GREEN, NAVY]

fig, ax = plt.subplots(figsize=(9.3, 5.0))
xw = np.arange(len(steps))
bars = ax.bar(xw, heights, bottom=bottoms, width=0.56, color=wf_cols, alpha=0.90)
for i in range(len(steps)):
    top_y = bottoms[i] + heights[i]
    lbl = f"${vals_w[i]:,.1f}B" if vals_w[i] >= 0 else f"-${abs(vals_w[i]):,.1f}B"
    ax.text(xw[i], top_y + 4.0, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="#222222")
ax.text(6, eq_val/2, f"$128.74/sh\n(1,745.3M sh)", ha="center", va="center", color="white", fontsize=8.8, fontweight="bold")
ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=8.8)
ax.set_ylabel("Value ($ Billions)", fontweight="bold", fontsize=10.5)
ax.set_ylim(0, 285)
ax.set_title("Figure 29 - Base Case DCF Enterprise-to-Equity Valuation Bridge ($ Billions)", fontweight="bold", fontsize=12.2, pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src29 = "ABT Financial Model (DCF tab; Q3 2026 Balance Sheet bridge excl. $318M rabbi trust; 7.77% WACC)."
finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", src29)
reg("chart_29_dcf_value_bridge_waterfall.png", 29, "Base Case DCF Enterprise-to-Equity Value Bridge", "Valuation / DCF", src29)

# =============================================================================
# CHART 32 (PRIORITY): Valuation Football Field
# =============================================================================
ff_methods = [
    "52-Week Trading Range\n(Reference)",
    "SOTP Nutrition Spin-Off\n(Cross-Check, 0% Wt.)",
    "Trading Comps:\nNTM P/E (20% Wt.)",
    "Trading Comps:\nEV / NTM EBITDA (20% Wt.)",
    "DCF — Exit Multiple\n(15.5x EBITDA, 20% Wt.)",
    "DCF — Perpetuity Growth\n(7.77% WACC / 2.5% g, 40% Wt.)",
]
ff_rows = [11, 10, 9, 8, 7, 6]
ff_lows  = [float(ws_sum.cell(r, 2).value) for r in ff_rows]
ff_bases = [float(ws_sum.cell(r, 3).value) for r in ff_rows]
ff_highs = [float(ws_sum.cell(r, 4).value) for r in ff_rows]
curr_px = float(ws_dcf["C8"].value)
tgt_px  = float(ws_sum["F12"].value)

fig, ax = plt.subplots(figsize=(9.4, 5.2))
yf_pos = np.arange(len(ff_methods))
ff_cols = [LTGREY, GOLD, TEAL, BLUE, LTBLUE, NAVY]

for i in range(len(ff_methods)):
    ax.barh(yf_pos[i], ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], alpha=0.86)
    ax.scatter(ff_bases[i], yf_pos[i], color="white", edgecolors="#111111", s=45, zorder=5)
    ax.text(ff_lows[i] - 1.5, yf_pos[i], f"${ff_lows[i]:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#333333")
    ax.text(ff_highs[i] + 1.5, yf_pos[i], f"${ff_highs[i]:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#333333")

ax.axvline(curr_px, color=RED, ls="--", lw=1.9, label=f"Current Price: ${curr_px:.2f}")
ax.axvline(tgt_px, color="#111111", ls="-", lw=2.0, label=f"12M Target Price: ${tgt_px:.2f} (+21.2%)")
ax.set_xlim(68, 170)
ax.set_yticks(yf_pos); ax.set_yticklabels(ff_methods, fontsize=9.2)
ax.set_xlabel("Implied Value Per Share ($)", fontweight="bold", fontsize=10.5)
ax.set_title("Figure 32 - Abbott Laboratories (ABT) Valuation Football Field Summary", fontweight="bold", fontsize=12.5, pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=9.2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, ls="--")
src32 = "ABT Financial Model (Valuation Summary tab); white dots indicate Base / Median point estimates."
finish_chart(fig, "chart_32_valuation_football_field.png", src32)
reg("chart_32_valuation_football_field.png", 32, "Valuation Football Field Summary", "Valuation / Summary", src32)

# =============================================================================
# VERIFY ALL PNGs WITH PIL & WRITE chart_index.txt
# =============================================================================
lines = [
    "ABBOTT LABORATORIES (NYSE: ABT) — CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 90,
    f"Total Charts Generated: {len(chart_manifest)}",
    "",
]
for fname, fnum, title, sec, src in chart_manifest:
    p = OUT_DIR / fname
    with Image.open(p) as im:
        w_px, h_px = im.size
    kb = p.stat().st_size / 1024.0
    lines.append(f"Figure {fnum:02d} | {fname} ({w_px}x{h_px} px, {kb:.0f} KB)")
    lines.append(f"   Title:   {title}")
    lines.append(f"   Section: {sec}")
    lines.append(f"   Source:  {src}")
    lines.append("")

lines.extend([
    "=" * 90,
    "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
    "- Customer Cohort / LTV-CAC / SaaS Retention Charts: Omitted — Abbott is a diversified healthcare/MedTech manufacturer and does not disclose SaaS-style customer cohorts or NDR.",
    "- Private Funding Rounds / Pre-IPO Valuation History: Omitted — Abbott has been publicly traded since 1929 (NYSE: 1937).",
    "- Precedent M&A Transaction Multiples Bar Chart: Omitted — No near-term takeover catalyst for $189B market-cap ABT; SOTP Nutrition Spin-Off cross-check included instead.",
])

idx_path = OUT_DIR / "chart_index.txt"
idx_path.write_text("\n".join(lines), encoding="utf-8")
print(f"Generated {len(chart_manifest)} verified 300 DPI PNG charts and wrote {idx_path}")
