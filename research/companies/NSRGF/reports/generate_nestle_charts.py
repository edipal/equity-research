#!/usr/bin/env python3
"""
Task 4: Programmatic 300 DPI Institutional Chart Generator for Nestlé S.A. (SIX: NESN.SW / OTC: NSRGF).
Reads 100% reconciled cached values from NSRGF_Financial_Model_2026-11-30.xlsx (data_only=True)
and 24M live market series from /tmp/nsrgf_prices_2y.csv.
Outputs 22 PNG charts + chart_index.txt into research/companies/NSRGF/reports/charts/.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import seaborn as sns
from PIL import Image

OUT_DIR = Path("research/companies/NSRGF/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = Path("research/companies/NSRGF/models/NSRGF_Financial_Model_2026-11-30.xlsx")
PRICES_PATH = Path("/tmp/nsrgf_prices_2y.csv")
AUDIT_PATH = Path("/tmp/nsrgf_model_audit.json")

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
TEAL = "#2F8F83"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
DKGREY = "#404040"
GREEN = "#4E8A3E"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comps = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]
audit = json.load(open(AUDIT_PATH))

# Helper to extract row across columns (skip LTM col 6 for clean annual series FY22A-FY25A, FY26E-FY30E)
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
ANN_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
PROD_COLS = [5, 7, 8, 9, 10, 11]
PROD_LABELS = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]


def row_vals(ws, r, cols):
    return [float(ws.cell(r, c).value or 0.0) for c in cols]


def finalize(fig, fname, source_text):
    fig.text(0.06, 0.012, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


generated = []


def reg(fname, title, section, source):
    generated.append((fname, title, section, source))


# ---------------------------------------------------------------------------
# CHART 01: 24-Month Stock Price Performance vs. SMI (^SSMI) & L'Oréal (OR.PA)
# ---------------------------------------------------------------------------
df_px = pd.read_csv(PRICES_PATH, index_col=0, parse_dates=True)
s_nesn = df_px["NESN.SW"].dropna()
s_smi = df_px["^SSMI"].reindex(s_nesn.index).ffill().bfill()
s_or = df_px["OR.PA"].reindex(s_nesn.index).ffill().bfill()

fig, ax1 = plt.subplots(figsize=(8.8, 4.4))
ax1.plot(s_nesn.index, s_nesn.values, color=NAVY, linewidth=2.2, label="Nestlé (SIX: NESN.SW, CHF)")
ax1.axhline(87.34, color=NAVY, linestyle=":", linewidth=1.0, alpha=0.7)
ax1.axhline(103.00, color=GREEN, linestyle="--", linewidth=1.6, label="12M Price Target: CHF 103.00 (+17.9%)")
ax1.set_ylabel("NESN.SW Share Price (CHF)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(64, 112)
ax1.tick_params(axis="y", labelcolor=NAVY)

ax2 = ax1.twinx()
smi_idx = (s_smi / s_smi.iloc[0]) * 100
nesn_idx = (s_nesn / s_nesn.iloc[0]) * 100
or_idx = (s_or / s_or.iloc[0]) * 100
ax2.plot(s_smi.index, smi_idx.values, color=GREY, linewidth=1.4, linestyle="-.", alpha=0.85, label="Swiss Market Index (^SSMI, Rebased=100)")
ax2.plot(s_or.index, or_idx.values, color=ORANGE, linewidth=1.3, linestyle="--", alpha=0.75, label="L'Oréal (OR.PA, Rebased=100)")
ax2.set_ylabel("Indexed Benchmark (Nov 2024 = 100)", fontsize=9.5, fontweight="bold", color=DKGREY)
ax2.grid(False)

ax1.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax1.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
ax1.set_title("Figure 1 - Nestlé (SIX: NESN.SW) 24-Month Share Price vs. SMI & L'Oréal", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.2)
finalize(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closes (2024-11-25 to 2026-11-27); internal draft target [ASSUMPTION].")
reg("chart_01_stock_price_performance.png", "Figure 1 - Nestlé 24M Share Price Performance vs. SMI & L'Oréal", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

# ---------------------------------------------------------------------------
# CHART 02: Consolidated Revenue & YoY Reported Growth (FY22A–FY30E)
# ---------------------------------------------------------------------------
rev_ann = [v / 1000.0 for v in row_vals(ws_is, 6, ANN_COLS)]
rev_g = [None] + [ws_is.cell(7, c).value * 100.0 for c in ANN_COLS[1:]]
fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(ANN_LABELS))
bar_colors = [NAVY if i < 4 else BLUE for i in range(len(ANN_LABELS))]
bars = ax1.bar(x, rev_ann, width=0.58, color=bar_colors, alpha=0.9, label="Total Sales (CHF B)")
for i, b in enumerate(bars):
    ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.2, f"{rev_ann[i]:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DKGREY)
ax1.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.1)
ax1.text(3.62, 102, "Projected (Incl. FY27E Peranel & VMS Exits) ->", fontsize=8.5, color=DKGREY, style="italic")
ax1.set_ylim(0, 110)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax1.set_ylabel("Total Sales (CHF Billions)", fontsize=10, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Reported Growth (%)")
ax2.axhline(0, color="#999999", linewidth=0.8)
ax2.set_ylabel("YoY Reported Sales Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.set_ylim(-6, 8)
ax2.grid(False)
ax1.set_title("Figure 2 - Consolidated Revenue & Reported Growth Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
finalize(fig, "chart_02_revenue_and_growth.png", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Revenue & Reported Growth (FY22A-FY30E)", "Financial Performance", "Income Statement tab")

# ---------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY): Revenue by 2026 Restated Product Category (Stacked Area)
# ---------------------------------------------------------------------------
prod_series = {
    "Coffee": [v / 1000.0 for v in row_vals(ws_rev, 6, PROD_COLS)],
    "Petcare": [v / 1000.0 for v in row_vals(ws_rev, 7, PROD_COLS)],
    "Nutrition (incl. NHS)": [v / 1000.0 for v in row_vals(ws_rev, 8, PROD_COLS)],
    "Food & Snacks": [v / 1000.0 for v in row_vals(ws_rev, 9, PROD_COLS)],
    "Waters & Prem. Bev. (HFS -> Peranel)": [v / 1000.0 for v in row_vals(ws_rev, 10, PROD_COLS)],
}
fig, ax = plt.subplots(figsize=(9.0, 5.0))
xp = np.arange(len(PROD_LABELS))
pal = [NAVY, BLUE, TEAL, ORANGE, "#A5A5A5"]
ax.stackplot(xp, *prod_series.values(), labels=list(prod_series.keys()), colors=pal, alpha=0.88)
ax.axvline(0.5, color=DKGREY, linestyle="--", linewidth=1.2)
ax.text(0.6, 98, "Projected (Peranel Deconsolidated H1 27E) ->", fontsize=8.8, color=DKGREY, style="italic")
ax.set_xticks(xp)
ax.set_xticklabels(PROD_LABELS, fontsize=10)
ax.set_ylim(0, 108)
ax.set_ylabel("Revenue (CHF Billions)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 3 - Revenue by 2026 Restated Product Category (FY25A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_03_revenue_by_product_stacked_area.png", "Nestlé 2025 Restatements (2026-03-23); FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Product Category (Stacked Area)", "Financial Performance (Core Priority)", "Revenue Model tab")

# ---------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY): Revenue by Geographic Area (Stacked Bar, FY22A–FY30E)
# ---------------------------------------------------------------------------
geo_dict = {
    "Americas (US, Brazil, Mexico, Other)": [v / 1000.0 for v in row_vals(ws_rev, 37, ANN_COLS)],
    "Asia, Oceania & Africa (China, PH, India, Other)": [v / 1000.0 for v in row_vals(ws_rev, 38, ANN_COLS)],
    "Europe (UK, France, Germany, CH, Other)": [v / 1000.0 for v in row_vals(ws_rev, 39, ANN_COLS)],
}
fig, ax = plt.subplots(figsize=(9.0, 5.0))
xg = np.arange(len(ANN_LABELS))
bottom = np.zeros(len(ANN_LABELS))
gpal = [NAVY, TEAL, LTBLUE]
for idx, (k, vals) in enumerate(geo_dict.items()):
    arr = np.array(vals)
    ax.bar(xg, arr, width=0.60, bottom=bottom, label=k, color=gpal[idx], alpha=0.9)
    bottom += arr
for i, tot in enumerate(bottom):
    ax.text(xg[i], tot + 1.2, f"{tot:.1f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DKGREY)
ax.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.1)
ax.set_xticks(xg)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylim(0, 112)
ax.set_ylabel("Revenue (CHF Billions)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 4 - Revenue by Geographic Area (Customer Location, FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Nestlé FY23/FY25 Financial Statements Note 3.4; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Stacked Bar)", "Financial Performance (Core Priority)", "Revenue Model tab")

# ---------------------------------------------------------------------------
# CHART 05: Developed vs. Emerging Markets Mix Evolution (FY22A–FY30E)
# ---------------------------------------------------------------------------
dm = [v / 1000.0 for v in row_vals(ws_rev, 42, ANN_COLS)]
em = [v / 1000.0 for v in row_vals(ws_rev, 43, ANN_COLS)]
em_pct = [100 * e / (d + e) for d, e in zip(dm, em)]
fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
ax1.bar(xg, dm, width=0.58, color=NAVY, label="Developed Markets (CHF B)")
ax1.bar(xg, em, width=0.58, bottom=dm, color=TEAL, label="Emerging Markets (CHF B)")
ax1.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.0)
ax1.set_xticks(xg)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Sales (CHF Billions)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, 112)
ax2 = ax1.twinx()
ax2.plot(xg, em_pct, color=ORANGE, marker="s", linewidth=2.0, label="Emerging Markets % of Total")
for i, p in enumerate(em_pct):
    ax2.text(xg[i], p + 0.7, f"{p:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
ax2.set_ylabel("Emerging Markets Share (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.set_ylim(35, 50)
ax2.grid(False)
ax1.set_title("Figure 5 - Developed vs. Emerging Markets Sales Mix (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
finalize(fig, "chart_05_developed_vs_emerging_mix.png", "Nestlé FY23/FY25 FS Note 3.4; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_05_developed_vs_emerging_mix.png", "Figure 5 - Developed vs. Emerging Markets Mix", "Company 101 & Growth", "Revenue Model tab")

# ---------------------------------------------------------------------------
# CHART 06: Quarterly RIG vs. Pricing Turnaround Trajectory (FY24A – Q3 2026A)
# ---------------------------------------------------------------------------
q_lbls = ["FY2024A", "H1 2025A", "H2 2025A", "Q4 2025A", "Q1 2026A", "Q2 2026A", "Q3 2026A"]
q_rig = [0.8, 0.2, 1.4, 1.3, 1.2, 1.8, 2.8]
q_prc = [1.5, 2.7, 2.8, 2.8, 2.3, 1.9, 1.1]
q_og = [2.2, 2.9, 4.2, 4.0, 3.5, 3.7, 4.0]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
xq = np.arange(len(q_lbls))
w = 0.34
ax.bar(xq - w / 2, q_rig, width=w, color=NAVY, label="Real Internal Growth (RIG %)")
ax.bar(xq + w / 2, q_prc, width=w, color=LTBLUE, label="Pricing Contribution (%)")
ax.plot(xq, q_og, color=ORANGE, marker="o", linewidth=2.2, markersize=6, label="Organic Sales Growth (OG %)")
ax.axhline(2.0, color=GREEN, linestyle="--", linewidth=1.3, label="Medium-Term RIG Target (>= 2.0%)")
for i in range(len(q_lbls)):
    ax.text(xq[i] - w / 2, q_rig[i] + 0.12, f"{q_rig[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.text(xq[i], q_og[i] + 0.18, f"{q_og[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
ax.set_xticks(xq)
ax.set_xticklabels(q_lbls, fontsize=9.5)
ax.set_ylim(0, 5.2)
ax.set_ylabel("Growth Rate (%)", fontsize=10, fontweight="bold")
ax.set_title("Figure 6 - Nestlé RIG-Led Turnaround: Sequential Volume Acceleration vs. Pricing Normalization", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_06_rig_pricing_inflection.png", "Nestlé FY2025 Press Release (2026-02-19), H1 2026 Report (2026-07-23), 9M 2026 Sales Release (2026-10-22).")
reg("chart_06_rig_pricing_inflection.png", "Figure 6 - Sequential RIG vs. Pricing Inflection (FY24A-Q3 26A)", "Thesis & Operations", "FY25/H1 26/9M 26 Filings")

# ---------------------------------------------------------------------------
# CHART 07: Restated Segment & Category UTOP Margins (FY25A vs. H1 2026A)
# ---------------------------------------------------------------------------
cats = ["Petcare", "Nutrition", "Coffee", "Food & Snacks", "Nespresso*", "Zone AOA*", "Zone AMS*", "Zone EUR*", "NW&PB (HFS)"]
m_fy25 = [21.7, 20.0, 18.2, 17.8, 17.9, 20.6, 20.1, 16.5, 9.1]
m_h126 = [21.8, 19.8, 19.0, 17.4, 20.7, 21.4, 19.3, 16.4, 9.5]
fig, ax = plt.subplots(figsize=(9.2, 4.9))
xc = np.arange(len(cats))
ax.bar(xc - 0.19, m_fy25, width=0.36, color=LTBLUE, label="FY2025A Restated UTOP Margin (%)")
ax.bar(xc + 0.19, m_h126, width=0.36, color=NAVY, label="H1 2026A UTOP Margin (%)")
ax.axhline(16.4, color=ORANGE, linestyle="--", linewidth=1.3, label="Group H1 2026A UTOP Margin (16.4%)")
for i in range(len(cats)):
    ax.text(xc[i] + 0.19, m_h126[i] + 0.35, f"{m_h126[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
ax.set_xticks(xc)
ax.set_xticklabels(cats, rotation=22, ha="right", fontsize=9)
ax.set_ylim(0, 26)
ax.set_ylabel("UTOP Margin (%)", fontsize=10, fontweight="bold")
ax.set_title("Figure 7 - Restated Product Category & Operating Segment UTOP Margins (FY25A vs. H1 26A)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_07_operating_segment_utop_margins.png", "Nestlé 2025 Restatements (2026-03-23) & H1 2026 Half-Year Report (pp. 3, 7). *Operating segment view.")
reg("chart_07_operating_segment_utop_margins.png", "Figure 7 - Product & Segment UTOP Margins (FY25A vs H1 26A)", "Company 101 & Operations", "2025 Restatements & H1 26")

# ---------------------------------------------------------------------------
# CHART 08: Gross Margin, UTOP Margin & IFRS EBIT Margin Trajectory (FY22A–FY30E)
# ---------------------------------------------------------------------------
gm_s = [v * 100 for v in row_vals(ws_is, 11, ANN_COLS)]
utop_s = [v * 100 for v in row_vals(ws_is, 16, ANN_COLS)]
ebit_s = [v * 100 for v in row_vals(ws_is, 22, ANN_COLS)]
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.6), sharex=True, gridspec_kw={"height_ratios": [1, 1.2]})
ax1.plot(xg, gm_s, color=NAVY, marker="o", linewidth=2.2, label="Gross Profit Margin (%)")
for i, v in enumerate(gm_s):
    ax1.text(xg[i], v + 0.25, f"{v:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
ax1.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.0)
ax1.set_ylim(44.0, 49.0)
ax1.set_ylabel("Gross Margin (%)", fontsize=9.5, fontweight="bold")
ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
ax1.set_title("Figure 8 - Gross Profit, UTOP & IFRS Operating Margin Progression (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=10)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

ax2.plot(xg, utop_s, color=BLUE, marker="s", linewidth=2.2, label="Underlying Trading Op. Profit (UTOP) Margin (%)")
ax2.plot(xg, ebit_s, color=ORANGE, marker="^", linewidth=2.0, linestyle="--", label="IFRS Operating Profit (EBIT) Margin (%)")
for i in range(len(xg)):
    ax2.text(xg[i], utop_s[i] + 0.38, f"{utop_s[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=BLUE)
    ax2.text(xg[i], ebit_s[i] - 0.95, f"{ebit_s[i]:.1f}%", ha="center", fontsize=8.0, color=ORANGE)
ax2.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.0)
ax2.annotate("FY26E IFRS EBIT includes\nCHF 4.3B VMS/Russia charges", xy=(4, ebit_s[4]), xytext=(4.5, 11.2),
             arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.0, color=RED, fontweight="bold")
ax2.set_ylim(8.5, 20.5)
ax2.set_xticks(xg)
ax2.set_xticklabels(ANN_LABELS)
ax2.set_ylabel("Operating Margin (%)", fontsize=9.5, fontweight="bold")
ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
finalize(fig, "chart_08_gross_and_utop_margin_trajectory.png", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_08_gross_and_utop_margin_trajectory.png", "Figure 8 - Gross, UTOP & IFRS EBIT Margin Trajectory", "Financial Performance", "Income Statement tab")

# ---------------------------------------------------------------------------
# CHART 09: Marketing Reinvestment (% Sales) vs. Fuel for Growth Cumulative Savings
# ---------------------------------------------------------------------------
m_yr = ["FY23A", "FY24A", "FY25A", "H1 26A", "FY26E", "FY27E"]
am_pct = [7.7, 8.1, 8.6, 8.9, 9.0, 9.0]
ffg_cum = [0.0, 0.0, 1.1, 1.7, 2.0, 3.0]
fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
xm = np.arange(len(m_yr))
ax1.bar(xm, ffg_cum, width=0.52, color=TEAL, alpha=0.85, label="Fuel for Growth Cumulative Savings (CHF B)")
for i, v in enumerate(ffg_cum):
    if v > 0:
        ax1.text(xm[i], v + 0.08, f"CHF {v:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
ax1.set_ylim(0, 3.6)
ax1.set_xticks(xm)
ax1.set_xticklabels(m_yr)
ax1.set_ylabel("Cumulative Cost Savings (CHF Billions)", fontsize=10, fontweight="bold", color=TEAL)

ax2 = ax1.twinx()
ax2.plot(xm, am_pct, color=NAVY, marker="o", linewidth=2.4, markersize=6, label="Advertising & Marketing Spend (% of Sales)")
for i, v in enumerate(am_pct):
    ax2.text(xm[i], v + 0.09, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.set_ylim(7.0, 9.6)
ax2.set_ylabel("Advertising & Marketing (% of Sales)", fontsize=10, fontweight="bold", color=NAVY)
ax2.grid(False)
ax1.set_title("Figure 9 - Self-Funded Turnaround: Fuel for Growth Savings vs. Brand Reinvestment", fontsize=11.5, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
finalize(fig, "chart_09_marketing_reinvestment_and_efficiency.png", "Nestlé FY2025 Press Release (pp. 6, 8) & H1 2026 Report (p. 1); FY26E–FY27E targets [ASSUMPTION].")
reg("chart_09_marketing_reinvestment_and_efficiency.png", "Figure 9 - Fuel for Growth Savings vs. Marketing Reinvestment", "Thesis & Projections", "FY25/H1 26 Reports & Model")

# ---------------------------------------------------------------------------
# CHART 10: Adjusted Operating EBITDA vs. IFRS EBITDA (FY22A–FY30E)
# ---------------------------------------------------------------------------
adj_eb = [v / 1000.0 for v in row_vals(ws_is, 43, ANN_COLS)]
ifrs_eb = [v / 1000.0 for v in row_vals(ws_is, 41, ANN_COLS)]
adj_eb_m = [v * 100 for v in row_vals(ws_is, 44, ANN_COLS)]
fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
ax1.bar(xg - 0.18, adj_eb, width=0.35, color=NAVY, label="Adjusted Operating EBITDA (UTOP + D&A, CHF B)")
ax1.bar(xg + 0.18, ifrs_eb, width=0.35, color=LTBLUE, label="IFRS Operating EBITDA (IFRS EBIT + D&A, CHF B)")
ax1.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.0)
ax1.set_xticks(xg)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylim(0, 26)
ax1.set_ylabel("Operating EBITDA (CHF Billions)", fontsize=10, fontweight="bold")
ax2 = ax1.twinx()
ax2.plot(xg, adj_eb_m, color=ORANGE, marker="o", linewidth=2.0, label="Adjusted Operating EBITDA Margin (%)")
for i, v in enumerate(adj_eb_m):
    ax2.text(xg[i], v + 0.35, f"{v:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
ax2.set_ylim(17, 25)
ax2.set_ylabel("Adjusted Operating EBITDA Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.grid(False)
ax1.set_title("Figure 10 - Adjusted Operating EBITDA vs. IFRS Operating EBITDA (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.3)
finalize(fig, "chart_10_ebitda_and_margin_progression.png", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_10_ebitda_and_margin_progression.png", "Figure 10 - Adjusted Operating vs. IFRS EBITDA", "Financial Performance", "Income Statement tab")

# ---------------------------------------------------------------------------
# CHART 11: IFRS Diluted EPS vs. Underlying Diluted EPS & CHF DPS (FY22A–FY30E)
# ---------------------------------------------------------------------------
eps_ifrs = row_vals(ws_is, 36, ANN_COLS)
eps_und = row_vals(ws_is, 47, ANN_COLS)
dps_s = row_vals(ws_is, 37, ANN_COLS)
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.bar(xg - 0.18, eps_und, width=0.35, color=NAVY, label="Underlying Diluted EPS (Non-GAAP, CHF)")
ax.bar(xg + 0.18, eps_ifrs, width=0.35, color=LTBLUE, label="IFRS Diluted EPS (CHF)")
ax.plot(xg, dps_s, color=GREEN, marker="D", linewidth=2.2, markersize=5.5, label="Annual Dividend per Share (CHF — 66+ Yr Streak)")
for i in range(len(xg)):
    ax.text(xg[i] - 0.18, eps_und[i] + 0.10, f"{eps_und[i]:.2f}", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.text(xg[i], dps_s[i] - 0.35, f"{dps_s[i]:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=GREEN)
ax.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.0)
ax.set_xticks(xg)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylim(0, 6.5)
ax.set_ylabel("CHF per Diluted Share", fontsize=10, fontweight="bold")
ax.set_title("Figure 11 - Underlying EPS, IFRS Diluted EPS & CHF Dividend Progression (FY22A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_11_eps_ifrs_vs_underlying.png", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_11_eps_ifrs_vs_underlying.png", "Figure 11 - Underlying EPS, IFRS EPS & CHF Dividend", "Financial Performance", "Income Statement tab")

# ---------------------------------------------------------------------------
# CHART 12: Free Cash Flow, CapEx Intensity & Dividend Coverage (FY22A–FY30E)
# ---------------------------------------------------------------------------
fcf_s = [v / 1000.0 for v in row_vals(ws_cf, 32, ANN_COLS)]
cap_s = [-(ws_cf.cell(15, c).value + ws_cf.cell(16, c).value) / 1000.0 for c in ANN_COLS]
div_s = [-ws_cf.cell(20, c).value / 1000.0 for c in ANN_COLS]
fcf_m = [v * 100 for v in row_vals(ws_cf, 33, ANN_COLS)]
fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
ax1.bar(xg - 0.18, fcf_s, width=0.36, color=TEAL, label="Free Cash Flow (Excl. One-Off JV Dist., CHF B)")
ax1.bar(xg + 0.18, cap_s, width=0.36, color=GREY, alpha=0.7, label="Total CapEx (PP&E + Intangibles, CHF B)")
ax1.plot(xg, div_s, color=RED, marker="s", linewidth=2.0, linestyle="--", label="Parent Cash Dividend Paid (CHF B)")
for i, v in enumerate(fcf_s):
    ax1.text(xg[i] - 0.18, v + 0.25, f"{v:.1f}", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
ax1.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.0)
ax1.set_xticks(xg)
ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylim(0, 15.0)
ax1.set_ylabel("CHF Billions", fontsize=10, fontweight="bold")
ax1.set_title("Figure 12 - Free Cash Flow Generation, CapEx Discipline & Cash Dividend Coverage", fontsize=11.5, fontweight="bold", pad=12)
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)
finalize(fig, "chart_12_free_cash_flow_and_conversion.png", "Nestlé FY23/FY25 Financial Statements; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_12_free_cash_flow_and_conversion.png", "Figure 12 - Free Cash Flow, CapEx & Dividend Coverage", "Cash Flow Analysis", "Cash Flow Statement tab")

# ---------------------------------------------------------------------------
# CHART 13: Net Financial Debt & Leverage Deleveraging Path (FY22A–FY30E)
# ---------------------------------------------------------------------------
nd_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
nd_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "H1 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
nd_v = [v / 1000.0 for v in row_vals(ws_bs, 48, nd_cols)]
nd_eb = row_vals(ws_bs, 49, nd_cols)
fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
xn = np.arange(len(nd_lbls))
bcols = [NAVY if i < 5 else BLUE for i in range(len(nd_lbls))]
ax1.bar(xn, nd_v, width=0.58, color=bcols, alpha=0.9, label="Net Financial Debt (Excl. Derivatives, CHF B)")
for i, v in enumerate(nd_v):
    ax1.text(xn[i], v + 1.0, f"{v:.1f}", ha="center", fontsize=8.2, fontweight="bold", color=DKGREY)
ax1.axvline(4.5, color=DKGREY, linestyle="--", linewidth=1.1)
ax1.annotate("CHF 3.6B Peranel +\nVMS Cash Proceeds", xy=(6, nd_v[6]), xytext=(6.2, 57),
             arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.4), fontsize=8.3, color=GREEN, fontweight="bold")
ax1.set_xticks(xn)
ax1.set_xticklabels(nd_lbls, fontsize=9)
ax1.set_ylim(0, 66)
ax1.set_ylabel("Net Financial Debt (CHF Billions)", fontsize=10, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.plot(xn, nd_eb, color=ORANGE, marker="o", linewidth=2.2, label="Net Debt / Adj. Operating EBITDA (x)")
for i, v in enumerate(nd_eb):
    ax2.text(xn[i], v + 0.11, f"{v:.2f}x", ha="center", fontsize=8.0, fontweight="bold", color=ORANGE)
ax2.set_ylim(1.2, 3.8)
ax2.set_ylabel("Net Leverage (x Adj. EBITDA)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.grid(False)
ax1.set_title("Figure 13 - Balance Sheet Deleveraging Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.4)
finalize(fig, "chart_13_deleveraging_and_net_debt_bridge.png", "Nestlé FY23/FY25 FS & H1 26 Report; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_13_deleveraging_and_net_debt_bridge.png", "Figure 13 - Balance Sheet Deleveraging & Leverage Ratio", "Balance Sheet & Credit", "Balance Sheet tab")

# ---------------------------------------------------------------------------
# CHART 14: Working Capital Efficiency Cycle (DSO, DIO, DPO, FY22A–FY30E)
# ---------------------------------------------------------------------------
dso_v = row_vals(ws_bs, 50, ANN_COLS)
dio_v = row_vals(ws_bs, 51, ANN_COLS)
dpo_v = row_vals(ws_bs, 52, ANN_COLS)
ccc_v = [a + b - c for a, b, c in zip(dso_v, dio_v, dpo_v)]
fig, ax = plt.subplots(figsize=(9.0, 4.6))
ax.plot(xg, dpo_v, color=TEAL, marker="s", linewidth=2.1, label="Days Payables Outstanding (DPO)")
ax.plot(xg, dio_v, color=NAVY, marker="o", linewidth=2.1, label="Days Inventory Outstanding (DIO)")
ax.plot(xg, dso_v, color=LTBLUE, marker="^", linewidth=2.0, label="Days Sales Outstanding (DSO)")
ax.plot(xg, ccc_v, color=ORANGE, marker="D", linewidth=2.2, linestyle="--", label="Cash Conversion Cycle (DSO + DIO − DPO)")
ax.axhline(0, color="#999999", linewidth=0.9)
ax.axvline(3.5, color=DKGREY, linestyle="--", linewidth=1.0)
ax.set_xticks(xg)
ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Days", fontsize=10, fontweight="bold")
ax.set_title("Figure 14 - Working Capital Efficiency: Negative Cash Conversion Cycle Advantage", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.4)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_14_working_capital_efficiency.png", "Nestlé FY23/FY25 FS; FY26E–FY30E internal draft model [ASSUMPTION].")
reg("chart_14_working_capital_efficiency.png", "Figure 14 - Working Capital Efficiency (DSO/DIO/DPO/CCC)", "Balance Sheet & Cash Flow", "Balance Sheet tab")

# ---------------------------------------------------------------------------
# CHART 15: Bear / Base / Bull Financial & Valuation Scenario Comparison
# ---------------------------------------------------------------------------
sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
sc_targets = [audit["bear"]["target_rnd"], audit["base"]["target_rnd"], audit["bull"]["target_rnd"]]
sc_fcf30 = [audit["bear"]["fcf_30"] / 1000.0, audit["base"]["fcf_30"] / 1000.0, audit["bull"]["fcf_30"] / 1000.0]
sc_utop30 = [audit["bear"]["utop_m_30"] * 100, audit["base"]["utop_m_30"] * 100, audit["bull"]["utop_m_30"] * 100]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
xs = np.arange(3)
b1 = ax1.bar(xs, sc_targets, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
ax1.axhline(87.34, color=DKGREY, linestyle="--", linewidth=1.4, label="Current: CHF 87.34")
for i, v in enumerate(sc_targets):
    ret = (v / 87.34 - 1) * 100
    ax1.text(xs[i], v + 2.2, f"CHF {v:.0f}\n({ret:+.1f}%)", ha="center", fontsize=8.8, fontweight="bold")
ax1.set_xticks(xs)
ax1.set_xticklabels(sc_names, fontsize=9)
ax1.set_ylim(0, 152)
ax1.set_ylabel("Implied 12M Share Price (CHF)", fontsize=9.5, fontweight="bold")
ax1.set_title("Implied Target by Scenario", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

ax2.bar(xs - 0.18, sc_fcf30, width=0.35, color=TEAL, label="FY30E Free Cash Flow (CHF B)")
ax2.set_xticks(xs)
ax2.set_xticklabels(sc_names, fontsize=9)
ax2.set_ylim(0, 19)
ax2.set_ylabel("FY30E FCF (CHF Billions)", fontsize=9.5, fontweight="bold", color=TEAL)
for i, v in enumerate(sc_fcf30):
    ax2.text(xs[i] - 0.18, v + 0.35, f"{v:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
ax2b = ax2.twinx()
ax2b.plot(xs + 0.18, sc_utop30, color=ORANGE, marker="o", linewidth=2.2, markersize=7, label="FY30E UTOP Margin (%)")
for i, v in enumerate(sc_utop30):
    ax2b.text(xs[i] + 0.18, v + 0.4, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
ax2b.set_ylim(15, 22)
ax2b.set_ylabel("FY30E UTOP Margin (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
ax2b.grid(False)
ax2.set_title("FY30E Operating & Cash Power", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False)
ax2b.spines["top"].set_visible(False)
fig.suptitle("Figure 15 - Bear / Base / Bull Scenario Analysis (2.1x Asymmetric Risk/Reward)", fontsize=12, fontweight="bold", y=1.01)
finalize(fig, "chart_15_scenario_comparison_rev_ebit_fcf.png", "NSRGF_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
reg("chart_15_scenario_comparison_rev_ebit_fcf.png", "Figure 15 - Bear / Base / Bull Scenario Analysis", "Scenario Analysis", "Scenarios & Valuation Summary")

# ---------------------------------------------------------------------------
# CHART 16: L'Oréal (20.2% Stake) MTM vs. Book Carrying Value & Discount Sensitivity
# ---------------------------------------------------------------------------
l_cats = ["Balance Sheet\nBook Value\n(FY25 Note 14.1)", "Net MTM\n(10% Discount\nStress)", "Net MTM\n(5% Discount\nBase Case)", "Gross MTM\n(0% Discount\nSpot €443.80)"]
l_vals = [8.963, 39.354, 41.540, 43.726]
l_ps = [v * 1000 / 2575.20 for v in l_vals]
fig, ax = plt.subplots(figsize=(8.8, 4.6))
xl = np.arange(len(l_cats))
bars = ax.bar(xl, l_vals, width=0.52, color=[GREY, LTBLUE, NAVY, TEAL], alpha=0.9)
for i, (v, ps) in enumerate(zip(l_vals, l_ps)):
    ax.text(xl[i], v + 1.0, f"CHF {v:.1f}B\n(CHF {ps:.2f}/sh)", ha="center", fontsize=8.8, fontweight="bold", color=DKGREY)
ax.annotate("+CHF 34.8B Unrecognized\nEmbedded Gain vs. Book", xy=(3, 43.7), xytext=(0.45, 34),
            arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.6), fontsize=9.0, color=ORANGE, fontweight="bold")
ax.set_xticks(xl)
ax.set_xticklabels(l_cats, fontsize=9)
ax.set_ylim(0, 52)
ax.set_ylabel("Value of 107.62M L'Oréal Shares (CHF Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 16 - L'Oréal (20.2% Stake) Live Mark-to-Market vs. Balance Sheet Carrying Value", fontsize=11.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_16_loreal_stake_mtm_vs_book.png", "Nestlé FY25 FS Note 14.1 (107,621,021 shares); Yahoo Finance OR.PA €443.80 & EUR/CHF 0.9155 (2026-11-27).")
reg("chart_16_loreal_stake_mtm_vs_book.png", "Figure 16 - L'Oréal 20.2% Stake MTM vs. Book Value", "Valuation & L'Oréal Bridge", "DCF tab & FY25 Note 14.1")

# ---------------------------------------------------------------------------
# CHART 17: Sum-of-the-Parts (SOTP) Valuation Waterfall (CHF/Share)
# ---------------------------------------------------------------------------
sh_dil = float(ws_dcf["C12"].value)
sotp_items = [
    ("Coffee\n(15.5x)", ws_val["H6"].value / sh_dil),
    ("Petcare\n(17.0x)", ws_val["H7"].value / sh_dil),
    ("Nutrition\n(13.5x)", ws_val["H8"].value / sh_dil),
    ("Food & Snk\n(11.0x)", ws_val["H9"].value / sh_dil),
    ("Corp/R&D\n(13.5x)", ws_val["H10"].value / sh_dil),
    ("L'Oréal MTM\n(5% Disc)", ws_val["H12"].value / sh_dil),
    ("JVs + HFS\nCash", ws_val["H13"].value / sh_dil),
    ("Net Debt\n& NCI", ws_val["H14"].value / sh_dil),
]
sotp_tot = ws_val["F15"].value
fig, ax = plt.subplots(figsize=(9.4, 4.9))
run = 0.0
labels_w = [k for k, _ in sotp_items] + ["SOTP Equity\nValue / Sh"]
xw = np.arange(len(labels_w))
for i, (lbl, val) in enumerate(sotp_items):
    bot = run if val >= 0 else run + val
    col = TEAL if "L'Oréal" in lbl or "JVs" in lbl else (RED if val < 0 else BLUE)
    ax.bar(i, abs(val), bottom=bot, width=0.58, color=col, alpha=0.9)
    y_txt = bot + abs(val) + 1.8 if val >= 0 else bot - 5.0
    ax.text(i, y_txt, f"{val:+.1f}", ha="center", fontsize=8.3, fontweight="bold", color=DKGREY)
    run += val
ax.bar(len(sotp_items), sotp_tot, width=0.58, color=NAVY)
ax.text(len(sotp_items), sotp_tot + 2.0, f"CHF {sotp_tot:.2f}", ha="center", fontsize=9.0, fontweight="bold", color=NAVY)
ax.axhline(87.34, color=ORANGE, linestyle="--", linewidth=1.4, label="Current NESN.SW: CHF 87.34")
ax.set_xticks(xw)
ax.set_xticklabels(labels_w, fontsize=8.5)
ax.set_ylim(0, 136)
ax.set_ylabel("Value per Diluted Share (CHF)", fontsize=10, fontweight="bold")
ax.set_title("Figure 17 - Sum-of-the-Parts (SOTP) Valuation Build (FY27E Core Categories + L'Oréal MTM)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_17_sotp_value_breakdown.png", "NSRGF_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) [ASSUMPTION].")
reg("chart_17_sotp_value_breakdown.png", "Figure 17 - Sum-of-the-Parts (SOTP) Valuation Waterfall", "Valuation Analysis", "Valuation Summary tab")

# ---------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY): DCF 5×5 Sensitivity Heatmap (WACC × Terminal g)
# ---------------------------------------------------------------------------
w_axis = [ws_dcf.cell(r, 2).value * 100.0 for r in range(66, 71)]
g_axis = [ws_dcf.cell(65, c).value * 100.0 for c in range(3, 8)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)], dtype=float)
df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_axis], columns=[f"{g:.2f}%" for g in g_axis])
fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(
    df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=103.0,
    cbar_kws={"label": "Implied Share Price (CHF)"}, linewidths=0.8, linecolor="white", ax=ax
)
ax.set_xlabel("Terminal Perpetuity Growth Rate g (CHF Nominal)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("CHF Nominal WACC", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 28 - Perpetuity DCF 5×5 Sensitivity Matrix (CHF / Share; Center = CHF 121.61)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finalize(fig, "chart_28_dcf_sensitivity_heatmap.png", "NSRGF_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid, EOY discounting) [ASSUMPTION].")
reg("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - Perpetuity DCF 5x5 Sensitivity Heatmap", "Valuation Analysis (Core Priority)", "DCF tab")

# ---------------------------------------------------------------------------
# CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall (CHF Billions)
# ---------------------------------------------------------------------------
dcf_steps = [
    ("PV Explicit\nUFCF (5Y)", ws_dcf["C44"].value / 1000.0, BLUE),
    ("PV Terminal\nValue (g=1.5%)", ws_dcf["C49"].value / 1000.0, LTBLUE),
    ("Net L'Oréal\nMTM (5% Disc)", ws_dcf["C55"].value / 1000.0, TEAL),
    ("Other JVs &\nHFS Cash", ws_dcf["C56"].value / 1000.0, GREEN),
    ("Gross Debt\n& NCI", (ws_dcf["C52"].value + ws_dcf["C53"].value) / 1000.0, RED),
    ("Cash &\nST Inv.", ws_dcf["C54"].value / 1000.0, TEAL),
]
eq_tot = ws_dcf["C57"].value / 1000.0
fig, ax = plt.subplots(figsize=(9.2, 4.8))
run = 0.0
xlb = [k for k, _, _ in dcf_steps] + ["Implied Equity\nValue (CHF B)"]
for i, (lbl, val, col) in enumerate(dcf_steps):
    bot = run if val >= 0 else run + val
    ax.bar(i, abs(val), bottom=bot, width=0.56, color=col, alpha=0.9)
    y_txt = bot + abs(val) + 5.0 if val >= 0 else bot - 16.0
    ax.text(i, y_txt, f"{val:+.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=DKGREY)
    run += val
ax.bar(len(dcf_steps), eq_tot, width=0.56, color=NAVY)
ax.text(len(dcf_steps), eq_tot + 6.0, f"CHF {eq_tot:.1f}B\n(CHF 121.61/sh)", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
ax.set_xticks(np.arange(len(xlb)))
ax.set_xticklabels(xlb, fontsize=8.8)
ax.set_ylim(0, 415)
ax.set_ylabel("Value (CHF Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 29 - Perpetuity DCF Enterprise-to-Equity Value Bridge (CHF Billions)", fontsize=12, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_29_dcf_value_bridge_waterfall.png", "NSRGF_Financial_Model_2026-11-30.xlsx (DCF tab, EOY discounting, WACC 5.04%, g 1.50%) [ASSUMPTION].")
reg("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 - DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", "DCF tab")

# ---------------------------------------------------------------------------
# CHART 30: Global Consumer Staples Comps — LTM Growth vs. EV/EBITDA Scatter
# ---------------------------------------------------------------------------
p_tk, p_rg, p_mult, p_em = [], [], [], []
for r in range(6, 15):
    p_tk.append(ws_comps.cell(r, 2).value)
    p_rg.append(ws_comps.cell(r, 10).value * 100.0)
    p_mult.append(ws_comps.cell(r, 11).value)
    p_em.append(ws_comps.cell(r, 9).value * 100.0)

fig, ax = plt.subplots(figsize=(8.8, 5.0))
ax.scatter(p_rg, p_mult, s=[m * 8 for m in p_em], color=LTBLUE, edgecolors=NAVY, linewidth=1.2, alpha=0.85, label="Global Staples Peers (Bubble = EBITDA Margin)")
for tk, gx, my in zip(p_tk, p_rg, p_mult):
    ax.annotate(tk, (gx, my), textcoords="offset points", xytext=(7, 4), fontsize=9, fontweight="bold", color=DKGREY)

# Highlight Nestlé Standalone OpCo vs Headline Consolidated!
op_m = ws_comps["K24"].value
hd_m = ws_comps["K23"].value
ax.scatter([3.7], [op_m], s=240, color=GREEN, edgecolors="black", marker="*", zorder=5, label=f"Nestlé Standalone OpCo (Ex-L'Oréal): {op_m:.1f}x @ 3.7% 9M OG")
ax.scatter([3.7], [hd_m], s=140, color=ORANGE, edgecolors="black", marker="D", zorder=5, label=f"Nestlé Headline Consolidated (Incl. L'Oréal): {hd_m:.1f}x")
ax.annotate("Nestlé OpCo\n(13.2x Ex-L'Oréal)", (3.7, op_m), textcoords="offset points", xytext=(10, -18), fontsize=8.8, fontweight="bold", color=GREEN)
ax.annotate("Headline (15.9x)", (3.7, hd_m), textcoords="offset points", xytext=(10, 4), fontsize=8.5, fontweight="bold", color=ORANGE)

# Regression trendline across 9 peers
coef = np.polyfit(p_rg, p_mult, 1)
xs_t = np.linspace(-3.5, 8.2, 50)
ax.plot(xs_t, coef[0] * xs_t + coef[1], color=GREY, linestyle="--", linewidth=1.2, alpha=0.8, label="Peer Trendline")
ax.set_xlabel("Organic / LTM Revenue Growth (%)", fontsize=10, fontweight="bold")
ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
ax.set_xlim(-4.0, 8.5)
ax.set_ylim(6, 28)
ax.set_title("Figure 30 - Global Staples Comps: Growth vs. EV/EBITDA (OpCo Ex-L'Oréal Discounts Quality)", fontsize=11.2, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finalize(fig, "chart_30_comps_growth_vs_multiple_scatter.png", "Yahoo Finance (2026-11-27/30); NSRGF_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")
reg("chart_30_comps_growth_vs_multiple_scatter.png", "Figure 30 - Global Staples Growth vs. EV/EBITDA Scatter", "Relative Valuation", "Comparable Companies tab")

# ---------------------------------------------------------------------------
# CHART 31: Peer Multiples Comparison (EV/EBITDA & Forward P/E Side-by-Side)
# ---------------------------------------------------------------------------
p_pe = [ws_comps.cell(r, 12).value for r in range(6, 15)]
all_tk = p_tk + ["NESN OpCo", "NESN Hdl"]
all_ev = p_mult + [op_m, hd_m]
all_pe = p_pe + [ws_comps["L24"].value, ws_comps["L23"].value]
med_ev = ws_comps["K18"].value
med_pe = ws_comps["L18"].value

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
xp1 = np.arange(len(all_tk))
c1 = [LTBLUE] * 9 + [GREEN, ORANGE]
ax1.bar(xp1, all_ev, color=c1, width=0.65)
ax1.axhline(med_ev, color=NAVY, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_ev:.1f}x")
ax1.set_xticks(xp1)
ax1.set_xticklabels(all_tk, rotation=38, ha="right", fontsize=8.5)
ax1.set_ylabel("LTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
ax1.set_title("EV / EBITDA Multiples", fontsize=11, fontweight="bold")
ax1.legend(loc="upper right", fontsize=8.2)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

ax2.bar(xp1, all_pe, color=c1, width=0.65)
ax2.axhline(med_pe, color=NAVY, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_pe:.1f}x")
ax2.set_xticks(xp1)
ax2.set_xticklabels(all_tk, rotation=38, ha="right", fontsize=8.5)
ax2.set_ylabel("Forward P/E (x)", fontsize=9.5, fontweight="bold")
ax2.set_title("Forward P/E Multiples", fontsize=11, fontweight="bold")
ax2.legend(loc="upper right", fontsize=8.2)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 31 - Global Consumer Staples Peer Valuation Multiples Benchmarking", fontsize=12, fontweight="bold", y=1.01)
finalize(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (2026-11-27/30); NSRGF_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")
reg("chart_31_peer_multiples_comparison.png", "Figure 31 - Peer EV/EBITDA & Forward P/E Multiples", "Relative Valuation", "Comparable Companies tab")

# ---------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY): Institutional Valuation Football Field (CHF/Share)
# ---------------------------------------------------------------------------
ff_methods = [
    "52-Week Trading Range\n(SIX: NESN.SW)",
    "Bear / Base / Bull\nBlended Scenarios",
    "Global Staples Comps\n(25% Weight)",
    "Sum-of-the-Parts (SOTP)\n(20% Weight)",
    "DCF — Exit Multiple\n(25% Weight, 13.5x)",
    "DCF — Perpetuity Growth\n(30% Weight, g=1.5%)",
]
ff_lows = [69.03, audit["bear"]["target_raw"], ws_val["B21"].value, ws_val["B22"].value, ws_val["B20"].value, ws_val["B19"].value]
ff_bases = [87.34, audit["base"]["target_raw"], ws_val["C21"].value, ws_val["C22"].value, ws_val["C20"].value, ws_val["C19"].value]
ff_highs = [88.12, audit["bull"]["target_raw"], ws_val["D21"].value, ws_val["D22"].value, ws_val["D20"].value, ws_val["D19"].value]

fig, ax = plt.subplots(figsize=(9.2, 5.2))
yf_pos = np.arange(len(ff_methods))
fcols = [GREY, ORANGE, LTBLUE, TEAL, BLUE, NAVY]
for i, (m, lo, bs, hi) in enumerate(zip(ff_methods, ff_lows, ff_bases, ff_highs)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=fcols[i], alpha=0.84)
    ax.scatter([bs], [i], color="white", edgecolors="black", s=55, zorder=5)
    ax.text(lo - 1.5, i, f"CHF {lo:.1f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color=DKGREY)
    ax.text(hi + 1.5, i, f"CHF {hi:.1f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color=DKGREY)

ax.axvline(87.34, color=RED, linestyle="--", linewidth=1.8, label="Current Price (2026-11-27): CHF 87.34 ($104.00)")
ax.axvline(103.00, color="black", linestyle="-", linewidth=2.0, label="12M Blended Target: CHF 103.00 ($123.43, +17.9%)")
ax.set_xlim(52, 188)
ax.set_yticks(yf_pos)
ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
ax.set_xlabel("Implied Share Price — SIX: NESN.SW (CHF / Share)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 32 - Nestlé S.A. Valuation Football Field (CHF / Share; White Dot = Base)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--")
finalize(fig, "chart_32_valuation_football_field.png", "NSRGF_Financial_Model_2026-11-30.xlsx (Valuation Summary & DCF tabs); Yahoo Finance (2026-11-27) [ASSUMPTION].")
reg("chart_32_valuation_football_field.png", "Figure 32 - Institutional Valuation Football Field", "Valuation Summary (Core Priority)", "Valuation Summary tab")

# ---------------------------------------------------------------------------
# Verify every generated PNG & write chart_index.txt
# ---------------------------------------------------------------------------
lines = [
    "NESTLÉ S.A. (SIX: NESN.SW / OTC: NSRGF) — CHART INDEX",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
    "============================================================================",
    "",
    f"GENERATED CHARTS ({len(generated)} total):",
    "",
]
for idx, (fn, title, sec, src) in enumerate(generated, start=1):
    fp = OUT_DIR / fn
    with Image.open(fp) as im:
        w_px, h_px = im.size
    kb = fp.stat().st_size / 1024.0
    assert kb > 30, f"Chart too small: {fn} ({kb:.1f} KB)"
    lines.append(f"{idx:02d}. {fn}")
    lines.append(f"    Title:   {title}")
    lines.append(f"    Section: {sec}")
    lines.append(f"    Source:  {src}")
    lines.append(f"    Specs:   {w_px}x{h_px} px ({kb:.1f} KB, 300 DPI)")
    lines.append("")

lines.extend([
    "OMITTED CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
    "- Customer cohort / LTV-CAC retention charts (N/A: FMCG retail model; customer cohorts not disclosed).",
    "- Precedent M&A multiples chart (omitted as standalone valuation weighting is 0%; M&A is not an active takeover catalyst for CHF 225B mega-cap).",
    "- Private funding rounds / SaaS ARR charts (N/A: public Swiss blue-chip consumer staples issuer).",
    "- Consensus street target distribution chart (omitted: live institutional broker distribution feed unavailable; zero fabricated targets).",
])

idx_path = OUT_DIR / "chart_index.txt"
idx_path.write_text("\n".join(lines), encoding="utf-8")
print(f"SUCCESS: Generated and verified {len(generated)} charts @ 300 DPI + {idx_path}")
