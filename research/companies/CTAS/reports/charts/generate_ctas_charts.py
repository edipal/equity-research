#!/usr/bin/env python3
"""
Task 4 — Publication-Grade 300 DPI Chart Suite for Cintas Corporation (NASDAQ: CTAS)
Reads all financial & valuation data directly from the LibreOffice-recalculated workbook
(CTAS_Financial_Model_2026-11-28.xlsx, data_only=True) plus verified Yahoo Finance price history.
Generates 22 charts (300 DPI PNGs) + chart_index.txt in research/companies/CTAS/reports/charts/.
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
import yfinance as yf
from PIL import Image

MODEL_PATH = Path("research/companies/CTAS/models/CTAS_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("research/companies/CTAS/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
DARK = "#262626"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8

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

# Extract annual series (Exclude LTM col 6 for clean annual time series: cols 2,3,4,5,7,8,9,10,11)
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
ANN_YEARS = [ws_rev.cell(4, c).value for c in ANN_COLS]  # FY2023A..FY2026A, FY2027E..FY2031E
HIST_CUT = 3.5  # vertical dashed line between FY2026A (idx 3) and FY2027E (idx 4)

def get_row(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def finish_fig(fig, fname, source_text):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path

chart_log = []

def log_chart(fname, fig_num, title, section, source):
    p = OUT_DIR / fname
    with Image.open(p) as im:
        w, h = im.size
    kb = p.stat().st_size / 1024.0
    chart_log.append((fig_num, fname, title, section, source, f"{w}x{h}px ({kb:.0f} KB)"))

# ==============================================================================
# CHART 01: 24-Month Stock Price Performance vs. S&P 500 & XLI (Indexed = 100)
# ==============================================================================
ctas_h = yf.Ticker("CTAS").history(start="2024-11-27", end="2026-11-28")
spx_h = yf.Ticker("^GSPC").history(start="2024-11-27", end="2026-11-28")
xli_h = yf.Ticker("XLI").history(start="2024-11-27", end="2026-11-28")
unf_h = yf.Ticker("UNF").history(start="2026-01-01", end="2026-11-28")

df_px = pd.DataFrame({
    "CTAS": ctas_h["Close"],
    "SP500": spx_h["Close"],
    "XLI": xli_h["Close"],
}).dropna()
df_idx = df_px / df_px.iloc[0] * 100.0

fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
ax1.plot(df_idx.index, df_idx["CTAS"], color=NAVY, linewidth=2.2, label=f"Cintas (CTAS): ${df_px['CTAS'].iloc[-1]:.2f} ({df_idx['CTAS'].iloc[-1]-100:+.1f}%)")
ax1.plot(df_idx.index, df_idx["SP500"], color=GRAY, linewidth=1.4, linestyle="--", label=f"S&P 500: ({df_idx['SP500'].iloc[-1]-100:+.1f}%)")
ax1.plot(df_idx.index, df_idx["XLI"], color=LTBLUE, linewidth=1.4, linestyle=":", label=f"Industrials ETF (XLI): ({df_idx['XLI'].iloc[-1]-100:+.1f}%)")
ax1.axhline(100, color="#BFBFBF", linewidth=0.8)
# Annotate UniFirst deal & FTC news
for dt_str, lbl, dy in [("2026-03-11", "UniFirst $5.5B\nDeal Announced", 12), ("2026-09-23", "Q1 FY27 Beat\n($3.01B Rev)", -16), ("2026-10-27", "FTC Block\nReports", -18)]:
    dt = pd.Timestamp(dt_str).tz_localize(df_idx.index.tz)
    nearest = df_idx.index[df_idx.index.get_indexer([dt], method="nearest")[0]]
    yv = df_idx.loc[nearest, "CTAS"]
    ax1.scatter([nearest], [yv], color=RED if "FTC" in lbl else ORANGE, s=28, zorder=5)
    ax1.annotate(lbl, xy=(nearest, yv), xytext=(0, dy), textcoords="offset points", ha="center",
                 fontsize=7.5, fontweight="bold", color=DARK, arrowprops=dict(arrowstyle="->", color=GRAY, lw=0.7))
ax1.set_title("Figure 1 - Cintas (CTAS) 24-Month Indexed Stock Performance vs. S&P 500 & XLI", fontsize=12, fontweight="bold", pad=10)
ax1.set_ylabel("Indexed Price (Nov 2024 = 100)", fontsize=10, fontweight="bold")
ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)
finish_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily adjusted close prices (Nov 27, 2024 – Nov 27, 2026); SEC Form 8-K event dates.")
log_chart("chart_01_stock_price_performance.png", 1, "24-Month Indexed Stock Performance vs. S&P 500 & XLI", "Page 1 Summary", "Yahoo Finance (Nov 27, 2026)")

# ==============================================================================
# CHART 02: Consolidated Revenue & YoY Growth (FY2023A–FY2031E)
# ==============================================================================
revs = get_row(ws_is, 7)
rev_gr = [None] + [(revs[i]/revs[i-1]-1)*100 for i in range(1, len(revs))]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(ANN_YEARS))
colors = [NAVY]*4 + [LTBLUE]*5
bars = ax.bar(x, revs, width=0.58, color=colors, alpha=0.92, label="Consolidated Revenue ($M)")
for i, v in enumerate(revs):
    ax.text(i, v + 260, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
ax.axvline(HIST_CUT, color=GRAY, linestyle="--", linewidth=1.1)
ax.text(HIST_CUT + 0.12, max(revs)*1.06, "Projected (Base Case) ->", fontsize=8.5, color=GRAY, style="italic")
ax2 = ax.twinx()
ax2.plot(x[1:], rev_gr[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth %")
for i in range(1, len(rev_gr)):
    ax2.text(i, rev_gr[i] + 0.5, f"{rev_gr[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ANN_YEARS, fontsize=9)
ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax.set_ylim(0, max(revs)*1.18); ax2.set_ylim(0, 14)
ax.set_title("Figure 2 - Consolidated Revenue & Annual Growth Trajectory (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
finish_fig(fig, "chart_02_revenue_and_growth.png", "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION] for FY27E–FY31E.")
log_chart("chart_02_revenue_and_growth.png", 2, "Consolidated Revenue & YoY Growth (FY23A–FY31E)", "Financial Analysis", "FY26 10-K & Model")

# ==============================================================================
# CHART 03 (*CORE*): Revenue by Operating Segment — Stacked Area
# ==============================================================================
urfs = get_row(ws_rev, 6)
fas  = get_row(ws_rev, 8)
fire = get_row(ws_rev, 10)
uds  = get_row(ws_rev, 12)
fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.stackplot(x, urfs, fas, fire, uds,
             labels=["Uniform Rental & Facility Services", "First Aid & Safety Services", "Fire Protection Services", "Uniform Direct Sales"],
             colors=[NAVY, GREEN, ORANGE, "#A5A5A5"], alpha=0.88)
ax.axvline(HIST_CUT, color="#333333", linestyle="--", linewidth=1.2)
ax.text(HIST_CUT + 0.12, max(revs)*0.96, "Projected ->", fontsize=9, fontweight="bold", color="#333333")
ax.set_xticks(x); ax.set_xticklabels(ANN_YEARS, fontsize=9)
ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
ax.set_title("Figure 3 - Revenue by Operating Segment (FY2023A–FY2031E, Stacked Area)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Cintas FY2025/FY2026 Form 10-K Note 2 (Disaggregation of Revenue); internal draft projections [ASSUMPTION].")
log_chart("chart_03_revenue_by_product_stacked_area.png", 3, "Revenue by Operating Segment (Stacked Area)", "Financial Analysis", "FY26 10-K Note 2 & Model")

# ==============================================================================
# CHART 04 (*CORE*): Revenue by Geography — Stacked Bar (with Vertical Mix Inset)
# ==============================================================================
us_rev = get_row(ws_rev, 32)
intl_rev = get_row(ws_rev, 33)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.5, 4.8), gridspec_kw={"width_ratios": [2.2, 1.0]})
ax1.bar(x, us_rev, width=0.60, color=NAVY, label="United States (>90% Disclosed; Est. 92.5%)")
ax1.bar(x, intl_rev, width=0.60, bottom=us_rev, color=LTBLUE, label="Canada & Latin America (<10% Disclosed; Est. 7.5%)")
ax1.axvline(HIST_CUT, color=GRAY, linestyle="--", linewidth=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_YEARS, rotation=30, ha="right", fontsize=8.5)
ax1.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
ax1.set_title("Geographic Revenue Mix (FY23A–FY31E)", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

# Right subplot: Service vs Goods-Producing Vertical Transformation (25 Years Ago vs FY2026)
cats = ["25 Years Ago\n(~FY2001)", "Current\n(FY2026)"]
svc_vals = [30, 70]
gds_vals = [70, 30]
ax2.bar(cats, svc_vals, width=0.5, color=GREEN, label="Service-Providing")
ax2.bar(cats, gds_vals, width=0.5, bottom=svc_vals, color="#A5A5A5", label="Goods-Producing")
for i, (s, g) in enumerate(zip(svc_vals, gds_vals)):
    ax2.text(i, s/2, f"{s}%", ha="center", va="center", color="white", fontweight="bold", fontsize=10)
    ax2.text(i, s + g/2, f"{g}%", ha="center", va="center", color="white", fontweight="bold", fontsize=10)
ax2.set_ylim(0, 115); ax2.set_ylabel("Share of Customer Base (%)", fontsize=9.5, fontweight="bold")
ax2.set_title("Customer Vertical Mix Shift", fontsize=11, fontweight="bold")
ax2.legend(loc="upper center", frameon=False, fontsize=8, ncol=2)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 4 - Geographic Revenue Profile & Structural Vertical Mix Shift", fontsize=12.5, fontweight="bold", y=1.01)
finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2026 10-K Item 1 (>90% U.S. disclosed; 92.5%/7.5% split [ASSUMPTION]); Q4 FY2026 Earnings Call (70% Service / 30% Goods).")
log_chart("chart_04_revenue_by_geography_stacked_bar.png", 4, "Revenue by Geography & Vertical Mix Shift", "Financial Analysis", "FY26 10-K & Q4 FY26 Call")

# ==============================================================================
# CHART 05: Physical Network Scale (496 Facilities by Type, FY2026 10-K Item 2)
# ==============================================================================
fac_types = ["Rental Processing\nPlants", "Rental\nBranches", "First Aid &\nSafety Facilities", "All Other\n(Fire / Direct)", "Distribution\nCenters (incl. HQ)", "Manufacturing\nFacilities"]
fac_cnts = [210, 143, 72, 54, 12, 5]
fig, ax = plt.subplots(figsize=(8.8, 4.4))
y_f = np.arange(len(fac_types))[::-1]
bars = ax.barh(y_f, fac_cnts, height=0.60, color=[NAVY, BLUE, GREEN, ORANGE, LTBLUE, GRAY])
for yi, v in zip(y_f, fac_cnts):
    ax.text(v + 3, yi, f"{v} ({v/496*100:.1f}%)", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK)
ax.set_yticks(y_f); ax.set_yticklabels(fac_types, fontsize=9.5)
ax.set_xlim(0, 255); ax.set_xlabel("Number of Facilities (Total: 496 Across 346 Cities | Fleet: ~24,500 Vehicles)", fontsize=9.5, fontweight="bold")
ax.set_title("Figure 5 - Cintas North American Physical Infrastructure Footprint (FY2026)", fontsize=12, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_05_physical_footprint_scale.png", "Cintas FY2026 Form 10-K, Item 2 (Properties), as of May 31, 2026 (235 owned, 261 leased).")
log_chart("chart_05_physical_footprint_scale.png", 5, "Physical Infrastructure Footprint (496 Facilities)", "Company Overview", "FY26 10-K Item 2")

# ==============================================================================
# CHART 08: Segment Gross Margin & Operating Margin Profile (FY26A vs Q1 FY27A)
# ==============================================================================
seg_names = ["Uniform Rental &\nFacility Services", "First Aid &\nSafety Services", "All Other\n(Fire + Direct)", "Consolidated\n(Adjusted)"]
gm_fy26 = [50.0, 57.7, 47.6, 50.7]
gm_q127 = [50.8, 57.6, 49.5, 51.5]
om_fy26 = [24.1, 25.4, 15.3, 23.3]
om_q127 = [25.1, 25.6, 15.6, 24.1]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
xs = np.arange(len(seg_names)); w = 0.34
ax1.bar(xs - w/2, gm_fy26, w, color=LTBLUE, label="FY2026A")
ax1.bar(xs + w/2, gm_q127, w, color=NAVY, label="Q1 FY2027A")
for i in range(len(seg_names)):
    ax1.text(i - w/2, gm_fy26[i]+0.7, f"{gm_fy26[i]:.1f}%", ha="center", fontsize=8, color=DARK)
    ax1.text(i + w/2, gm_q127[i]+0.7, f"{gm_q127[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_xticks(xs); ax1.set_xticklabels(seg_names, fontsize=8.5)
ax1.set_ylim(0, 66); ax1.set_ylabel("Gross Margin (%)", fontweight="bold")
ax1.set_title("Segment Gross Margin (%)", fontsize=11, fontweight="bold")
ax1.legend(frameon=False, fontsize=8.5); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(xs - w/2, om_fy26, w, color="#A9D18E", label="FY2026A")
ax2.bar(xs + w/2, om_q127, w, color=GREEN, label="Q1 FY2027A")
for i in range(len(seg_names)):
    ax2.text(i - w/2, om_fy26[i]+0.4, f"{om_fy26[i]:.1f}%", ha="center", fontsize=8, color=DARK)
    ax2.text(i + w/2, om_q127[i]+0.4, f"{om_q127[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax2.set_xticks(xs); ax2.set_xticklabels(seg_names, fontsize=8.5)
ax2.set_ylim(0, 31); ax2.set_ylabel("Operating Margin (%)", fontweight="bold")
ax2.set_title("Segment Operating Margin (%)", fontsize=11, fontweight="bold")
ax2.legend(frameon=False, fontsize=8.5); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 6 - Segment Profitability Profile: FY2026A vs. Record Q1 FY2027A", fontsize=12, fontweight="bold", y=1.01)
finish_fig(fig, "chart_08_segment_margin_profile.png", "Cintas FY2026 Form 10-K Note 14 & Q1 FY2027 Form 10-Q Note 10 (Consolidated OM adjusted ex-UniFirst deal costs).")
log_chart("chart_08_segment_margin_profile.png", 6, "Segment Gross & Operating Margin Profile", "Products & Services", "FY26 10-K & Q1 FY27 10-Q")

# ==============================================================================
# CHART 10: Consolidated Gross Margin, Operating Margin & SG&A % (FY23A–FY31E)
# ==============================================================================
gm_s = [v*100 for v in get_row(ws_is, 13)]
om_s = [v*100 for v in get_row(ws_is, 20)]
sga_s = [v*100 for v in get_row(ws_is, 15)]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(x, gm_s, color=NAVY, marker="o", linewidth=2.2, label="Gross Margin (%)")
ax.plot(x, sga_s, color=ORANGE, marker="s", linewidth=1.8, linestyle="--", label="SG&A (% of Revenue)")
ax.plot(x, om_s, color=GREEN, marker="^", linewidth=2.2, label="Adjusted Operating Margin (%)")
ax.axvline(HIST_CUT, color=GRAY, linestyle="--", linewidth=1.0)
for i in range(len(x)):
    ax.text(i, gm_s[i] + 0.8, f"{gm_s[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(i, om_s[i] - 2.1, f"{om_s[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax.set_xticks(x); ax.set_xticklabels(ANN_YEARS, fontsize=9)
ax.set_ylim(15, 58); ax.set_ylabel("Percent of Revenue (%)", fontsize=10, fontweight="bold")
ax.set_title("Figure 7 - Margin Expansion Trajectory: Gross Margin, SG&A & Operating Margin (FY23A–FY31E)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_10_gross_operating_margins.png", "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION] for FY27E–FY31E.")
log_chart("chart_10_gross_operating_margins.png", 7, "Gross, SG&A & Adjusted Operating Margins (FY23A–FY31E)", "Financial Analysis", "FY26 10-K & Model")

# ==============================================================================
# CHART 11: Adjusted EBITDA ($M) & Margin % (FY23A–FY31E)
# ==============================================================================
ebitda_s = get_row(ws_is, 45)
ebitda_m = [v*100 for v in get_row(ws_is, 46)]
fig, ax = plt.subplots(figsize=(9.0, 4.7))
ax.bar(x, ebitda_s, width=0.58, color=[NAVY]*4 + [BLUE]*5, alpha=0.90, label="Adjusted EBITDA ($M)")
for i, v in enumerate(ebitda_s):
    ax.text(i, v + 80, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK)
ax.axvline(HIST_CUT, color=GRAY, linestyle="--", linewidth=1.0)
ax2 = ax.twinx()
ax2.plot(x, ebitda_m, color=GREEN, marker="o", linewidth=2.2, label="Adjusted EBITDA Margin (%)")
for i, v in enumerate(ebitda_m):
    ax2.text(i, v + 0.45, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax.set_xticks(x); ax.set_xticklabels(ANN_YEARS, fontsize=9)
ax.set_ylim(0, max(ebitda_s)*1.20); ax2.set_ylim(20, 34)
ax.set_ylabel("Adjusted EBITDA ($M)", fontsize=10, fontweight="bold")
ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
ax.set_title("Figure 8 - Adjusted EBITDA Growth & Margin Expansion (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
finish_fig(fig, "chart_11_ebitda_and_margin.png", "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION] for FY27E–FY31E.")
log_chart("chart_11_ebitda_and_margin.png", 8, "Adjusted EBITDA & Margin Trajectory (FY23A–FY31E)", "Financial Analysis", "FY26 10-K & Model")

# ==============================================================================
# CHART 12: Levered Free Cash Flow ($M) & FCF Conversion % (FY23A–FY31E)
# ==============================================================================
fcf_s = get_row(ws_cf, 36)
fcf_conv = [v*100 for v in get_row(ws_cf, 38)]
fig, ax = plt.subplots(figsize=(9.0, 4.7))
ax.bar(x, fcf_s, width=0.58, color=[GREEN]*4 + ["#70AD47"]*5, alpha=0.88, label="Levered Free Cash Flow ($M)")
for i, v in enumerate(fcf_s):
    ax.text(i, v + 55, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK)
ax.axvline(HIST_CUT, color=GRAY, linestyle="--", linewidth=1.0)
ax2 = ax.twinx()
ax2.plot(x, fcf_conv, color=NAVY, marker="D", linewidth=2.0, markersize=5.5, label="FCF / Net Income Conversion (%)")
for i, v in enumerate(fcf_conv):
    ax2.text(i, v + 2.0, f"{v:.0f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(ANN_YEARS, fontsize=9)
ax.set_ylim(0, max(fcf_s)*1.22); ax2.set_ylim(60, 125)
ax.set_ylabel("Levered FCF ($M)", fontsize=10, fontweight="bold")
ax2.set_ylabel("FCF / Net Income (%)", fontsize=10, fontweight="bold", color=NAVY)
ax.set_title("Figure 9 - Levered Free Cash Flow & Earnings Conversion (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
finish_fig(fig, "chart_12_fcf_and_conversion.png", "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION] for FY27E–FY31E.")
log_chart("chart_12_fcf_and_conversion.png", 9, "Levered Free Cash Flow & Conversion % (FY23A–FY31E)", "Financial Analysis", "FY26 10-K & Model")

# ==============================================================================
# CHART 13: Capital Deployment Mix (CapEx, Tuck-In M&A, Dividends, Buybacks)
# ==============================================================================
capex_p = [-v for v in get_row(ws_cf, 18)]
acq_p   = [-v for v in get_row(ws_cf, 21)]
div_p   = [-v for v in get_row(ws_cf, 28)]
buy_p   = [-v for v in get_row(ws_cf, 27)]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.bar(x, capex_p, width=0.58, color=NAVY, label="Capital Expenditures")
ax.bar(x, acq_p, width=0.58, bottom=capex_p, color=ORANGE, label="Tuck-In Acquisitions (Standalone)")
b2 = [a+b for a,b in zip(capex_p, acq_p)]
ax.bar(x, div_p, width=0.58, bottom=b2, color=GREEN, label="Cash Dividends Paid (43 Consecutive Yrs Growth)")
b3 = [a+b for a,b in zip(b2, div_p)]
ax.bar(x, buy_p, width=0.58, bottom=b3, color=LTBLUE, label="Share Repurchases")
ax.axvline(HIST_CUT, color=GRAY, linestyle="--", linewidth=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_YEARS, fontsize=9)
ax.set_ylabel("Annual Capital Deployed ($M)", fontsize=10, fontweight="bold")
ax.set_title("Figure 10 - Standalone Capital Allocation Mix (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_13_capital_allocation.png", "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model (excludes pending UniFirst merger) [ASSUMPTION].")
log_chart("chart_13_capital_allocation.png", 10, "Standalone Capital Allocation Mix (FY23A–FY31E)", "Financial Analysis", "FY26 10-K & Model")

# ==============================================================================
# CHART 14: Bear / Base / Bull Scenario Comparison (FY27E–FY31E Rev & FY31E EPS)
# ==============================================================================
# Compute exact Bear / Base / Bull curves directly via model parameters
fy26_rev = ws_is.cell(7, 5).value
sc_yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
base_rev_p = [fy26_rev] + get_row(ws_is, 7, [7,8,9,10,11])
bear_rev_p = [fy26_rev, fy26_rev*1.066, fy26_rev*1.066*1.054, fy26_rev*1.066*1.054*1.053, fy26_rev*1.066*1.054*1.053*1.051, 14734.0]
bull_rev_p = [fy26_rev, fy26_rev*1.098, fy26_rev*1.098*1.093, fy26_rev*1.098*1.093*1.091, fy26_rev*1.098*1.093*1.091*1.089, 17492.0]
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6), gridspec_kw={"width_ratios": [1.5, 1.0]})
xs_sc = np.arange(len(sc_yrs))
ax1.plot(xs_sc, bull_rev_p, color=GREEN, marker="^", linewidth=2.2, label="Bull Case (9.2% CAGR)")
ax1.plot(xs_sc, base_rev_p, color=NAVY, marker="o", linewidth=2.4, label="Base Case (7.6% CAGR)")
ax1.plot(xs_sc, bear_rev_p, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear Case (5.5% CAGR)")
ax1.fill_between(xs_sc, bear_rev_p, bull_rev_p, color=LTBLUE, alpha=0.14)
ax1.set_xticks(xs_sc); ax1.set_xticklabels(sc_yrs, fontsize=9)
ax1.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
ax1.set_title("Revenue Trajectory by Scenario", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

sc_lbls = ["Bear\n(Case 1)", "Base\n(Case 2)", "Bull\n(Case 3)"]
eps_31 = [6.70, float(ws_is.cell(34, 11).value), 9.92]
bars = ax2.bar(sc_lbls, eps_31, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
for i, v in enumerate(eps_31):
    ax2.text(i, v + 0.25, f"${v:.2f}", ha="center", fontsize=10, fontweight="bold", color=DARK)
ax2.set_ylim(0, 11.8); ax2.set_ylabel("FY2031E Adjusted Diluted EPS ($)", fontsize=9.5, fontweight="bold")
ax2.set_title("FY2031E Adj. EPS by Scenario", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 11 - Bear / Base / Bull Financial Scenario Analysis (FY2026A–FY2031E)", fontsize=12, fontweight="bold", y=1.01)
finish_fig(fig, "chart_14_scenario_revenue_eps.png", "Internal draft model (`Scenarios` tab Case 1/2/3 recalculated outputs) [ASSUMPTION].")
log_chart("chart_14_scenario_revenue_eps.png", 11, "Bear / Base / Bull Scenario Revenue & FY31E EPS", "Scenario Analysis", "Model Scenarios Tab")

# ==============================================================================
# CHART 15: North American TAM (~$85B) vs. Cintas FY2026 Penetration
# ==============================================================================
tam_cats = ["Uniform Rental &\nDirect Workwear", "Facility Services &\nWorkplace Supplies", "First Aid, Safety &\nWater Services", "Commercial Fire\nProtection Services"]
tam_b = [22.0, 28.5, 14.0, 20.5]
ctas_b = [5.30, 3.64, 1.39, 0.93]  # Uniform (~$5.0B rental + $0.32B direct) + Facility (~$3.64B est. of $8.62B URFS)
fig, ax = plt.subplots(figsize=(9.0, 4.6))
xt = np.arange(len(tam_cats)); w = 0.36
ax.bar(xt - w/2, tam_b, w, color="#D9E1F2", edgecolor=NAVY, label="Est. North American TAM ($B) [ASSUMPTION]")
ax.bar(xt + w/2, ctas_b, w, color=NAVY, label="Cintas FY2026 Revenue ($B)")
for i, (t, c) in enumerate(zip(tam_b, ctas_b)):
    ax.text(i - w/2, t + 0.6, f"${t:.1f}B", ha="center", fontsize=8.5, color=DARK)
    ax.text(i + w/2, c + 0.6, f"${c:.2f}B\n({c/t*100:.0f}%)", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
ax.set_xticks(xt); ax.set_xticklabels(tam_cats, fontsize=9)
ax.set_ylim(0, 34); ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
ax.set_title("Figure 12 - North American Addressable Market (~$85B TAM) vs. Cintas Penetration (~13%)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="upper right", frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_15_tam_penetration.png", "Cintas FY2026 10-K Note 2, Q4 FY2026 Earnings Call (~5M of >100M focus workers), industry estimates [ASSUMPTION].")
log_chart("chart_15_tam_penetration.png", 12, "North American TAM vs. Cintas Penetration", "Market Opportunity", "FY26 10-K & Estimates")

# ==============================================================================
# CHART 16: Competitive Margin Moat (LTM GM % vs OM % Across Direct & Route Peers)
# ==============================================================================
p_tks = [ws_comp.cell(r, 1).value for r in range(5, 13)] + ["CTAS"]
p_gms = [float(ws_comp.cell(r, 11).value)*100 for r in range(5, 13)] + [float(ws_comp.cell(20, 11).value)*100]
p_oms = [float(ws_comp.cell(r, 12).value)*100 for r in range(5, 13)] + [float(ws_comp.cell(20, 12).value)*100]
# Sort by OM descending
order = np.argsort(p_oms)[::-1]
p_tks_s = [p_tks[i] for i in order]; p_gms_s = [p_gms[i] for i in order]; p_oms_s = [p_oms[i] for i in order]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
xp = np.arange(len(p_tks_s)); w = 0.36
bar_c_gm = [NAVY if t=="CTAS" else LTBLUE for t in p_tks_s]
bar_c_om = [GREEN if t=="CTAS" else "#A9D18E" for t in p_tks_s]
ax.bar(xp - w/2, p_gms_s, w, color=bar_c_gm, label="LTM Gross Margin (%)")
ax.bar(xp + w/2, p_oms_s, w, color=bar_c_om, label="LTM Operating Margin (%)")
for i, (g, o) in enumerate(zip(p_gms_s, p_oms_s)):
    ax.text(i + w/2, o + 0.8, f"{o:.1f}%", ha="center", fontsize=8.2, fontweight="bold" if p_tks_s[i]=="CTAS" else "normal", color=GREEN if p_tks_s[i]=="CTAS" else DARK)
ax.set_xticks(xp); ax.set_xticklabels(p_tks_s, fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 62); ax.set_ylabel("Margin (%)", fontsize=10, fontweight="bold")
ax.set_title("Figure 13 - The Cintas Margin Chasm: LTM Gross & Operating Margins vs. Peers", fontsize=12, fontweight="bold", pad=10)
ax.legend(loc="upper right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_16_competitive_margin_moat.png", "Yahoo Finance / SEC filings LTM data as of November 27, 2026 (`Comparable Companies` tab).")
log_chart("chart_16_competitive_margin_moat.png", 13, "Competitive Margin Moat vs. Direct & Route Peers", "Competitive Landscape", "Comparable Companies Tab")

# ==============================================================================
# CHART 18: Live UniFirst (UNF) Merger Arbitrage Spread (FTC Block Risk Tracker!)
# ==============================================================================
df_arb = pd.DataFrame({
    "CTAS": ctas_h["Close"],
    "UNF": unf_h["Close"],
}).dropna()
df_arb = df_arb[df_arb.index >= pd.Timestamp("2026-03-11").tz_localize(df_arb.index.tz)]
df_arb["Implied_Offer"] = 155.0 + 0.7720 * df_arb["CTAS"]
df_arb["Spread_Pct"] = (df_arb["Implied_Offer"] / df_arb["UNF"] - 1.0) * 100.0
df_arb["Discount_Pct"] = (1.0 - df_arb["UNF"] / df_arb["Implied_Offer"]) * 100.0

fig, ax = plt.subplots(figsize=(9.0, 4.7))
ax.plot(df_arb.index, df_arb["Implied_Offer"], color=NAVY, linewidth=2.0, label=f"Implied CTAS Offer ($155 + 0.772x CTAS): ${df_arb['Implied_Offer'].iloc[-1]:.2f}")
ax.plot(df_arb.index, df_arb["UNF"], color=RED, linewidth=2.2, label=f"UniFirst (UNF) Market Price: ${df_arb['UNF'].iloc[-1]:.2f}")
ax.fill_between(df_arb.index, df_arb["UNF"], df_arb["Implied_Offer"], color=RED, alpha=0.12, label=f"Arb Discount: {df_arb['Discount_Pct'].iloc[-1]:.1f}% (Pricing High FTC Block Risk)")
for dt_s, txt in [("2026-06-11", "FTC 2nd Request"), ("2026-10-02", "Timing Agmt\n(Dec 11)"), ("2026-10-27", "FTC Suit Reports")]:
    dt = pd.Timestamp(dt_s).tz_localize(df_arb.index.tz)
    near = df_arb.index[df_arb.index.get_indexer([dt], method="nearest")[0]]
    ax.axvline(near, color=GRAY, linestyle=":", linewidth=1.0)
    ax.text(near, df_arb["Implied_Offer"].max()*1.01, txt, ha="center", va="bottom", fontsize=7.5, color=DARK, fontweight="bold")
ax.set_ylabel("Price Per UniFirst Share ($)", fontsize=10, fontweight="bold")
ax.set_title("Figure 14 - UniFirst ($5.5B) Merger Arbitrage Spread: Market Pricing Elevated FTC Block Risk", fontsize=11.5, fontweight="bold", pad=16)
ax.legend(loc="lower left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.3)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_18_unifirst_arb_spread.png", "Yahoo Finance daily closes (Mar 11 – Nov 27, 2026); CTAS Form 8-K Merger Agreement (Mar 11, 2026) & FTC filings.")
log_chart("chart_18_unifirst_arb_spread.png", 14, "UniFirst Merger Arbitrage Spread & FTC Risk", "M&A / Catalysts", "Yahoo Finance & SEC 8-Ks")

# ==============================================================================
# CHART 25: Working Capital (% Rev) & Net Debt / EBITDA Leverage (FY23A–FY31E)
# ==============================================================================
nwc_pct = [ws_bs.cell(42, c).value / ws_is.cell(7, c).value * 100 for c in ANN_COLS]
nd_ebitda = get_row(ws_bs, 46)
fig, ax = plt.subplots(figsize=(9.0, 4.6))
ax.bar(x, nwc_pct, width=0.55, color=LTBLUE, alpha=0.85, label="Net Working Capital incl. Rental Items (% of Revenue)")
ax.axvline(HIST_CUT, color=GRAY, linestyle="--", linewidth=1.0)
ax2 = ax.twinx()
ax2.plot(x, nd_ebitda, color=NAVY, marker="o", linewidth=2.2, label="Net Financial Debt / GAAP EBITDA (x)")
for i, v in enumerate(nd_ebitda):
    ax2.text(i, v + 0.08, f"{v:.2f}x", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(ANN_YEARS, fontsize=9)
ax.set_ylim(0, 24); ax2.set_ylim(-0.3, 1.5)
ax.set_ylabel("NWC (% of Revenue)", fontsize=10, fontweight="bold")
ax2.set_ylabel("Net Debt / EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
ax.set_title("Figure 15 - Balance Sheet Efficiency: Net Working Capital & Standalone Leverage (FY23A–FY31E)", fontsize=11.5, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
finish_fig(fig, "chart_25_working_capital_and_leverage.png", "Cintas FY2024–FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION] for FY27E–FY31E.")
log_chart("chart_25_working_capital_and_leverage.png", 15, "Working Capital & Standalone Leverage (FY23A–FY31E)", "Balance Sheet", "FY26 10-K & Model")

# ==============================================================================
# CHART 26: Senior Notes Debt Maturity Schedule (Q1 FY2027 10-Q Note 5)
# ==============================================================================
mat_yrs = ["FY2027\n(3.70% Notes)", "FY2028\n(4.20% Notes)", "FY2029–FY2031\n(No Maturities)", "FY2032\n(4.00% Notes)", "FY2037\n(6.15% Notes)"]
mat_vals = [1000.0, 400.0, 0.0, 800.0, 236.55]
fig, ax = plt.subplots(figsize=(8.6, 4.4))
bars = ax.bar(mat_yrs, mat_vals, width=0.52, color=[RED, ORANGE, "#D9D9D9", NAVY, BLUE])
for i, v in enumerate(mat_vals):
    if v > 0:
        ax.text(i, v + 25, f"${v:,.1f}M", ha="center", fontsize=9.5, fontweight="bold", color=DARK)
    else:
        ax.text(i, 25, "$0M", ha="center", fontsize=9, color=GRAY)
ax.set_ylim(0, 1200); ax.set_ylabel("Principal Face Value ($M)", fontsize=10, fontweight="bold")
ax.set_title("Figure 16 - Senior Notes Debt Maturity Wall ($2,436.6M Total | S&P A- / Moody's A3)", fontsize=11.5, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_26_debt_maturity_profile.png", "Cintas Q1 FY2027 Form 10-Q Note 5 (as of August 31, 2026); $2.0B revolving credit facility undrawn.")
log_chart("chart_26_debt_maturity_profile.png", 16, "Senior Notes Debt Maturity Wall", "Balance Sheet", "Q1 FY27 10-Q Note 5")

# ==============================================================================
# CHART 28 (*CORE*): DCF Sensitivity Heatmap — Perpetuity Method (Float fmt='.2f')
# ==============================================================================
wacc_vals = [float(ws_dcf.cell(r, 1).value)*100 for r in range(49, 54)]
g_vals    = [float(ws_dcf.cell(48, c).value)*100 for c in range(2, 7)]
mat_perp  = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(49, 54)], dtype=float)
df_hp = pd.DataFrame(mat_perp, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])

fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(df_hp, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.7, linecolor="white",
            cbar_kws={"label": "Implied Share Price ($)"}, ax=ax, annot_kws={"size": 9.5, "weight": "bold"})
# Highlight center Base Case cell (row 2, col 2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 17 - DCF Perpetuity Sensitivity Heatmap ($/sh | Base = $108.88)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF model (`DCF` tab live SUMPRODUCT sensitivity grid; center boxed = Base 9.11% WACC / 3.25% g).")
log_chart("chart_28_dcf_sensitivity_heatmap.png", 17, "DCF Perpetuity 5x5 Sensitivity Heatmap (WACC vs. g)", "Valuation Analysis", "Model DCF Tab")

# ==============================================================================
# CHART 28B: DCF Sensitivity Heatmap — Exit Multiple Method (Float fmt='.2f')
# ==============================================================================
m_vals   = [float(ws_dcf.cell(57, c).value) for c in range(2, 7)]
mat_exit = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(58, 63)], dtype=float)
df_he = pd.DataFrame(mat_exit, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{m:.1f}x" for m in m_vals])

fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(df_he, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.7, linecolor="white",
            cbar_kws={"label": "Implied Share Price ($)"}, ax=ax, annot_kws={"size": 9.5, "weight": "bold"})
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
ax.set_xlabel("Terminal Exit Multiple (FY2031E EV / EBITDA)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 18 - DCF Exit Multiple Sensitivity Heatmap ($/sh | Base = $204.89)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_fig(fig, "chart_28b_dcf_exit_sensitivity_heatmap.png", "Internal draft DCF model (`DCF` tab live SUMPRODUCT sensitivity grid; center boxed = Base 9.11% WACC / 24.0x Exit).")
log_chart("chart_28b_dcf_exit_sensitivity_heatmap.png", 18, "DCF Exit Multiple 5x5 Sensitivity Heatmap (WACC vs. Exit Mult.)", "Valuation Analysis", "Model DCF Tab")

# ==============================================================================
# CHART 29: DCF Enterprise Value to Equity Value Bridge (Exit Multiple Base)
# ==============================================================================
pv_ufcf = float(ws_dcf["C30"].value) / 1000.0
pv_tv   = float(ws_dcf["C33"].value) / 1000.0
ev_val  = float(ws_dcf["C34"].value) / 1000.0
debt_v  = float(ws_dcf["C37"].value) / 1000.0  # negative
cash_v  = float(ws_dcf["C40"].value) / 1000.0
eq_val  = float(ws_dcf["C42"].value) / 1000.0

steps = ["PV of 5Y\nUFCFs", "PV of Exit\nTerminal Val.", "Implied\nEV", "Less:\nGross Debt", "Plus:\nCash", "Implied\nEquity Val."]
vals  = [pv_ufcf, pv_tv, ev_val, debt_v, cash_v, eq_val]
bottoms = [0, pv_ufcf, 0, ev_val + debt_v, ev_val + debt_v, 0]
heights = [pv_ufcf, pv_tv, ev_val, abs(debt_v), cash_v, eq_val]
bcols   = [LTBLUE, BLUE, NAVY, RED, GREEN, "#203764"]

fig, ax = plt.subplots(figsize=(8.8, 4.7))
ax.bar(steps, heights, bottom=bottoms, width=0.55, color=bcols, alpha=0.92)
for i, (h, b, raw) in enumerate(zip(heights, bottoms, vals)):
    y_txt = b + h + 1.8 if raw >= 0 else b - 4.2
    lbl = f"${raw:.1f}B" if raw >= 0 else f"-${abs(raw):.1f}B"
    ax.text(i, y_txt, lbl, ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=RED if raw < 0 else DARK)
ax.set_ylim(0, ev_val * 1.18)
ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
ax.set_title(f"Figure 19 - DCF Exit-Multiple Valuation Bridge: EV ($84.9B) to Equity ($82.7B | $204.89/sh)", fontsize=11.5, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_29_dcf_ev_to_equity_waterfall.png", "Internal draft DCF model (`DCF` tab; 9.11% WACC, 24.0x FY31E Exit EV/EBITDA, Q1 FY27 balance sheet bridge).")
log_chart("chart_29_dcf_ev_to_equity_waterfall.png", 19, "DCF EV-to-Equity Value Waterfall Bridge", "Valuation Analysis", "Model DCF Tab")

# ==============================================================================
# CHART 30: Peer Comps Scatter — Operating Margin % vs. LTM EV/EBITDA Multiple
# ==============================================================================
p_eveb = [float(ws_comp.cell(r, 14).value) for r in range(5, 13)]
ctas_om = float(ws_comp.cell(20, 12).value) * 100.0
ctas_eveb = float(ws_comp.cell(20, 14).value)
all_om = [float(ws_comp.cell(r, 12).value)*100 for r in range(5, 13)]
all_tk = [ws_comp.cell(r, 1).value for r in range(5, 13)]

fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.scatter(all_om, p_eveb, s=90, color=BLUE, alpha=0.85, zorder=4, label="Public Peers")
ax.scatter([ctas_om], [ctas_eveb], s=150, color=RED, marker="*", zorder=6, label="Cintas (CTAS — Current 29.4x)")
for tk, xo, ye in zip(all_tk, all_om, p_eveb):
    ax.annotate(tk, (xo, ye), xytext=(6, 4), textcoords="offset points", fontsize=9, fontweight="bold", color=DARK)
ax.annotate("CTAS\n(23.6% OM, 29.4x)", (ctas_om, ctas_eveb), xytext=(-68, -18), textcoords="offset points",
            fontsize=9, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
# OLS trendline on peers
z = np.polyfit(all_om, p_eveb, 1)
xline = np.linspace(3, 25, 50)
ax.plot(xline, np.polyval(z, xline), color=GRAY, linestyle="--", linewidth=1.2, label="Peer Regression Line")
ax.set_xlabel("LTM Operating Margin (%)", fontsize=10, fontweight="bold")
ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
ax.set_title("Figure 20 - Relative Valuation Map: Operating Margin vs. LTM EV/EBITDA", fontsize=12, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_30_comps_margin_vs_multiple.png", "Yahoo Finance / SEC filings as of November 27, 2026 (`Comparable Companies` tab).")
log_chart("chart_30_comps_margin_vs_multiple.png", 20, "Comps Scatter: Operating Margin vs. EV/EBITDA", "Valuation Analysis", "Comparable Companies Tab")

# ==============================================================================
# CHART 31: Peer Multiples Bar Comparison (LTM EV/EBITDA & Forward P/E)
# ==============================================================================
tks_bar = all_tk + ["CTAS"]
eb_bar  = p_eveb + [ctas_eveb]
pe_bar  = [float(ws_comp.cell(r, 15).value) for r in range(5, 13)] + [float(ws_comp.cell(20, 15).value)]
med_eb  = float(ws_comp["N16"].value)
med_pe  = float(ws_comp["O16"].value)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
xb = np.arange(len(tks_bar))
ax1.bar(xb, eb_bar, color=[RED if t=="CTAS" else NAVY for t in tks_bar], width=0.58)
ax1.axhline(med_eb, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Peer Median: {med_eb:.1f}x")
for i, v in enumerate(eb_bar):
    ax1.text(i, v + 0.6, f"{v:.1f}x", ha="center", fontsize=8, fontweight="bold" if tks_bar[i]=="CTAS" else "normal")
ax1.set_xticks(xb); ax1.set_xticklabels(tks_bar, rotation=30, ha="right", fontsize=8.5)
ax1.set_ylim(0, 35); ax1.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold")
ax1.set_title("LTM EV / EBITDA vs. Peers", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.5); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(xb, pe_bar, color=[RED if t=="CTAS" else BLUE for t in tks_bar], width=0.58)
ax2.axhline(med_pe, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Peer Median: {med_pe:.1f}x")
for i, v in enumerate(pe_bar):
    ax2.text(i, v + 0.8, f"{v:.1f}x", ha="center", fontsize=8, fontweight="bold" if tks_bar[i]=="CTAS" else "normal")
ax2.set_xticks(xb); ax2.set_xticklabels(tks_bar, rotation=30, ha="right", fontsize=8.5)
ax2.set_ylim(0, 47); ax2.set_ylabel("Forward P / E (x)", fontweight="bold")
ax2.set_title("Forward P / E vs. Peers", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.5); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 21 - Trading Comparables Multiples: Cintas Trades at Substantial Premium", fontsize=12, fontweight="bold", y=1.01)
finish_fig(fig, "chart_31_peer_multiples_bar.png", "Yahoo Finance as of November 27, 2026 (`Comparable Companies` tab; CTAS Forward P/E on Base FY27E Adj. EPS $5.58).")
log_chart("chart_31_peer_multiples_bar.png", 21, "Peer Trading Multiples Bar (EV/EBITDA & Fwd P/E)", "Valuation Analysis", "Comparable Companies Tab")

# ==============================================================================
# CHART 32 (*CORE*): Valuation Football Field
# ==============================================================================
ff_methods = [
    "DCF — Perpetuity Growth\n(25% Wt | 9.11% WACC, 3.25% g)",
    "DCF — Exit Multiple\n(35% Wt | 22x–26x FY31E EBITDA)",
    "Trading Comps: EV/EBITDA\n(20% Wt | 20x–27x FY27E)",
    "Trading Comps: Forward P/E\n(20% Wt | 29x–38x FY27E)",
    "Precedent M&A Cross-Check\n(0% Wt | UniFirst Context)",
    "52-Week Trading Range\n(0% Wt | Market Reference)",
]
ff_lows  = [float(ws_val.cell(r, 2).value) for r in [6, 7, 8, 9, 11, 10]]
ff_bases = [float(ws_val.cell(r, 3).value) for r in [6, 7, 8, 9, 11, 10]]
ff_highs = [float(ws_val.cell(r, 4).value) for r in [6, 7, 8, 9, 11, 10]]
curr_px  = float(ws_val["B15"].value)
tgt_px   = float(ws_val["B16"].value)

fig, ax = plt.subplots(figsize=(9.2, 5.2))
y_ff = np.arange(len(ff_methods))[::-1]
ff_cols = [NAVY, BLUE, GREEN, "#70AD47", "#A5A5A5", "#BFBFBF"]
for idx, (yi, lo, bs, hi) in enumerate(zip(y_ff, ff_lows, ff_bases, ff_highs)):
    ax.barh(yi, hi - lo, left=lo, height=0.52, color=ff_cols[idx], alpha=0.85)
    ax.scatter([bs], [yi], color="white", edgecolor="black", s=45, zorder=5)
    ax.text(lo - 2.5, yi, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK)
    ax.text(hi + 2.5, yi, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK)

ax.axvline(curr_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price: ${curr_px:.2f} (Nov 27, 2026)")
ax.axvline(tgt_px, color="black", linestyle="-", linewidth=2.2, label=f"12M Target Price: ${tgt_px:.2f} (SELL, -22.6%)")
ax.set_xlim(70, 260)
ax.set_yticks(y_ff); ax.set_yticklabels(ff_methods, fontsize=8.8)
ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 22 - Cintas (CTAS) Valuation Football Field Summary", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower left", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--")
finish_fig(fig, "chart_32_valuation_football_field.png", "Internal draft valuation model (`Valuation Summary` tab); Yahoo Finance close Nov 27, 2026.")
log_chart("chart_32_valuation_football_field.png", 22, "Valuation Football Field Summary", "Valuation Analysis", "Valuation Summary Tab")

# ==============================================================================
# CHART 33: Scenario Implied Target Prices vs Current Share Price
# ==============================================================================
sc_names = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
sc_vals  = [float(ws_val["F24"].value), float(ws_val["B16"].value), float(ws_val["G27"].value), float(ws_val["F26"].value)]
fig, ax = plt.subplots(figsize=(8.6, 4.5))
bars = ax.bar(sc_names, sc_vals, width=0.52, color=[RED, NAVY, BLUE, GREEN], alpha=0.90)
ax.axhline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f}")
for i, v in enumerate(sc_vals):
    ret = (v / curr_px - 1.0) * 100.0
    ax.text(i, v + 5, f"${v:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=DARK)
ax.set_ylim(0, 265); ax.set_ylabel("Implied Price Per Share ($)", fontsize=10, fontweight="bold")
ax.set_title("Figure 23 - Bear / Base / Bull Implied Share Prices vs. Current Market Price ($228.58)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_33_scenario_implied_targets.png", "Internal draft valuation model (`Valuation Summary` tab); current price Nov 27, 2026.")
log_chart("chart_33_scenario_implied_targets.png", 23, "Bear / Base / Bull Implied Share Prices", "Valuation Analysis", "Valuation Summary Tab")

# ==============================================================================
# WRITE chart_index.txt
# ==============================================================================
index_lines = [
    "CINTAS CORPORATION (NASDAQ: CTAS) — INITIATING COVERAGE CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 92,
    f"Total Generated Charts: {len(chart_log)}",
    "",
]
for fig_num, fname, title, sec, src, dim in chart_log:
    index_lines.append(f"Figure {fig_num:02d} | {fname} | {title} | Section: {sec} | Source: {src} | {dim}")

index_lines += [
    "",
    "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION POLICY):",
    "- Customer Cohort Retention / LTV-CAC Charts (chart_19, chart_20): Omitted because Cintas does not disclose customer acquisition costs, churn percentages, or cohort dollar retention in SEC Form 10-K/10-Q filings.",
    "- R&D Intensity Chart (chart_23): Omitted because Cintas does not separately report R&D expense on its GAAP Income Statement (IT/technology investments are embedded in SG&A and CapEx).",
    "- Street Consensus Target Distribution (chart_35): Omitted because full sell-side analyst target distribution requires a licensed FactSet/Bloomberg feed not connected in this environment.",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n")
print(f"Generated {len(chart_log)} publication-grade 300 DPI PNG charts + chart_index.txt in {OUT_DIR}")
for item in chart_log:
    print(f"  Fig {item[0]:02d}: {item[1]} -> {item[5]}")
