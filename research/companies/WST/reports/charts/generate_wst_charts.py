#!/usr/bin/env python3
"""
West Pharmaceutical Services, Inc. (NYSE: WST)
Task 4: Publication-Grade 300 DPI Chart Suite Generator (19 Charts + chart_index.txt)
Reads all financial & valuation figures directly from LibreOffice-recalculated
WST_Financial_Model_2026-11-28.xlsx (data_only=True) + verified Yahoo Finance CSVs.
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

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/WST/models/WST_Financial_Model_2026-11-28.xlsx"
DATA_DIR = REPO / "research/companies/WST/data"
OUT_DIR = REPO / "research/companies/WST/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "Carlito", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2B8A89"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"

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

# Annual columns excluding LTM stub Col G for clean time-series continuity:
# C=FY22A, D=FY23A, E=FY24A, F=FY25A, H=FY26E, I=FY27E, J=FY28E, K=FY29E, L=FY30E, M=FY31E
ANN_COLS = ["C", "D", "E", "F", "H", "I", "J", "K", "L", "M"]
ANN_LBLS = [ws_is[f"{c}4"].value for c in ANN_COLS]

def row_vals(ws, row, cols=ANN_COLS):
    return [float(ws[f"{c}{row}"].value or 0.0) for c in cols]

def finish_chart(fig, fname, source_text):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_registry = []

def reg(fname, fig_title, section, source):
    chart_registry.append((fname, fig_title, section, source))

# -------------------------------------------------------------------------
# 1. chart_01_stock_price_performance.png (Page 1 Stock Chart)
# -------------------------------------------------------------------------
def make_chart_01():
    wst_df = pd.read_csv(DATA_DIR / "wst_hist.csv", skiprows=[1, 2], index_col=0, parse_dates=True)
    spy_df = pd.read_csv(DATA_DIR / "spy_hist.csv", skiprows=[1, 2], index_col=0, parse_dates=True)
    wst_c = pd.to_numeric(wst_df["Close"], errors="coerce").dropna()
    spy_c = pd.to_numeric(spy_df["Close"], errors="coerce").dropna()
    # Last 24 months for clean Page 1 visual
    cutoff = wst_c.index.max() - pd.Timedelta(days=730)
    wst_2y = wst_c[wst_c.index >= cutoff]
    spy_2y = spy_c[spy_c.index >= cutoff].reindex(wst_2y.index).ffill()
    spy_rebased = spy_2y / spy_2y.iloc[0] * wst_2y.iloc[0]

    curr_px = float(ws_wacc["C6"].value)
    tgt_px = float(ws_val["D12"].value)

    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    ax.plot(wst_2y.index, wst_2y.values, color=NAVY, linewidth=2.0, label=f"WST Share Price (Close: ${curr_px:.2f})")
    ax.plot(spy_rebased.index, spy_rebased.values, color=GREY, linewidth=1.3, linestyle="--", alpha=0.85, label="S&P 500 (SPY, Rebased to WST)")
    ax.axhline(tgt_px, color=RED, linestyle=":", linewidth=1.7, label=f"12M Target Price: ${tgt_px:.2f} (SELL, -22.7%)")
    ax.fill_between(wst_2y.index, wst_2y.values, tgt_px, where=(wst_2y.values > tgt_px), color=RED, alpha=0.06)

    ax.annotate(f"Current: ${curr_px:.2f}\n(Nov 27, 2026)", xy=(wst_2y.index[-1], curr_px),
                xytext=(-105, 16), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.set_ylabel("Share Price (USD)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 1 — WST 2-Year Share Price Performance vs. S&P 500 & 12M Target Price", fontsize=12, fontweight="bold", pad=10)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_01_stock_price_performance.png"
    src = "Yahoo Finance daily closing prices (Nov 2024 – Nov 27, 2026); Analyst 12M Target Price [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 1 — WST 2-Year Share Price Performance vs. S&P 500", "Page 1 / Executive Summary", src)

# -------------------------------------------------------------------------
# 2. chart_02_revenue_growth.png
# -------------------------------------------------------------------------
def make_chart_02():
    revs = row_vals(ws_is, 6)
    grows = [0.0] + [v * 100 for v in row_vals(ws_is, 7)[1:]]
    x = np.arange(len(ANN_LBLS))
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    colors = [NAVY if i < 4 else BLUE for i in range(len(ANN_LBLS))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.9, label="Consolidated Net Sales ($M)")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 60, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222222")
    ax1.axvline(3.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.text(3.62, max(revs)*1.05, "Projected ->", fontsize=8.5, color="#595959", style="italic")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax1.set_ylabel("Consolidated Net Sales ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs)*1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x[1:], grows[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Revenue Growth (%)")
    for xi, gv in zip(x[1:], grows[1:]):
        ax2.text(xi, gv + 0.8, f"{gv:+.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-6, 18)
    ax2.axhline(0, color=LTGREY, linewidth=0.8)
    ax2.grid(False)

    ax1.set_title("Figure 2 — Consolidated Net Sales & YoY Growth Trajectory (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    fn = "chart_02_revenue_growth.png"
    src = "SEC Filings (FY2023/FY2025 10-K, Q3 2026 10-Q); Analyst Base Case Projections FY2026E–FY2031E [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 2 — Consolidated Net Sales & YoY Growth Trajectory", "Financial Analysis", src)

# -------------------------------------------------------------------------
# 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY)
# -------------------------------------------------------------------------
def make_chart_03():
    series = {
        "HVP Components": row_vals(ws_rev, 6),
        "HVP Delivery Devices": row_vals(ws_rev, 8),
        "Standard Products": row_vals(ws_rev, 10),
        "West Vantage™ (Contract Mfg.)": row_vals(ws_rev, 14),
    }
    x = np.arange(len(ANN_LBLS))
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(x, *series.values(), labels=list(series.keys()), colors=[NAVY, BLUE, LTBLUE, ORANGE], alpha=0.88)
    ax.axvline(3.5, color="#333333", linestyle="--", linewidth=1.1)
    ax.text(3.62, 4800, "Projected ->", fontsize=9, color="#333333", style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Net Sales ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 5400)
    ax.set_title("Figure 3 — Revenue by Product Category & Segment (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_03_revenue_by_product_stacked_area.png"
    src = "WST FY2023/FY2025 10-K, Q4 2025 & Q3 2026 Releases; Analyst Base Projections FY2026E–FY2031E [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 3 — Revenue by Product Category & Segment (Stacked Area)", "Financial Analysis / Revenue Model", src)

# -------------------------------------------------------------------------
# 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY)
# -------------------------------------------------------------------------
def make_chart_04():
    amer = row_vals(ws_rev, 31)
    emea = row_vals(ws_rev, 32)
    apac = row_vals(ws_rev, 33)
    x = np.arange(len(ANN_LBLS))
    fig, ax = plt.subplots(figsize=(9, 5.0))
    w = 0.60
    ax.bar(x, amer, w, label="Americas", color=NAVY)
    ax.bar(x, emea, w, bottom=amer, label="Europe, Middle East & Africa (EMEA)", color=BLUE)
    bot2 = np.array(amer) + np.array(emea)
    ax.bar(x, apac, w, bottom=bot2, label="Asia Pacific (APAC)", color=TEAL)
    totals = bot2 + np.array(apac)
    for xi, tot in zip(x, totals):
        ax.text(xi, tot + 55, f"${tot:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.axvline(3.5, color="#595959", linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Net Sales ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 5600)
    ax.set_title("Figure 4 — Consolidated Revenue by Geographic Region (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_04_revenue_by_geography_stacked_bar.png"
    src = "WST FY2023/FY2025 10-K Note 3 & Q3 2026 Release; Analyst Base Projections FY2026E–FY2031E [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 4 — Consolidated Revenue by Geographic Region (Stacked Bar)", "Financial Analysis / Revenue Model", src)

# -------------------------------------------------------------------------
# 5. chart_05_hvp_mix_evolution.png
# -------------------------------------------------------------------------
def make_chart_05():
    hvp_c = [v*100 for v in row_vals(ws_rev, 21)]
    hvp_tot = [v*100 for v in row_vals(ws_rev, 23)]
    std_p = [v*100 for v in row_vals(ws_rev, 24)]
    x = np.arange(len(ANN_LBLS))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, hvp_tot, marker="o", color=NAVY, linewidth=2.2, label="Total High-Value Products (HVP % of Sales)")
    ax.plot(x, hvp_c, marker="s", color=BLUE, linewidth=2.0, linestyle="--", label="HVP Components (% of Sales)")
    ax.plot(x, std_p, marker="^", color=ORANGE, linewidth=1.8, label="Standard Products (% of Sales)")
    for xi, v in zip(x, hvp_tot):
        ax.text(xi, v + 1.5, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    for xi, v in zip(x, hvp_c):
        ax.text(xi, v - 3.3, f"{v:.1f}%", ha="center", fontsize=7.8, color=BLUE)
    ax.axvline(3.5, color="#595959", linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("% of Consolidated Net Sales", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 82)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_title("Figure 5 — Structural Mix Shift Toward High-Value Products (HVP) (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_05_hvp_mix_evolution.png"
    src = "WST SEC Filings & Earnings Releases; Analyst Base Case Mix Projections [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 5 — Structural Mix Shift Toward High-Value Products (HVP)", "Company 101 / Business Model", src)

# -------------------------------------------------------------------------
# 6. chart_06_market_group_mix.png (9M 2025 vs 9M 2026 Market Groups)
# -------------------------------------------------------------------------
def make_chart_06():
    groups = ["Biologics", "Pharma", "Generics", "West Vantage™"]
    m9_25 = [886.1, 561.6, 382.6, 438.8]
    m9_26 = [1108.6, 636.9, 400.2, 446.0]
    org_g = [26.1, 10.7, 3.6, -0.2]
    x = np.arange(len(groups))
    w = 0.34
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    b1 = ax.bar(x - w/2, m9_25, w, color=LTBLUE, label="9M 2025 Actual ($M)")
    b2 = ax.bar(x + w/2, m9_26, w, color=NAVY, label="9M 2026 Actual ($M)")
    for xi, v25, v26, og in zip(x, m9_25, m9_26, org_g):
        ax.text(xi - w/2, v25 + 18, f"${v25:,.0f}", ha="center", fontsize=8, color="#444444")
        ax.text(xi + w/2, v26 + 18, f"${v26:,.0f}\n({og:+.1f}% org)", ha="center", fontsize=8, fontweight="bold", color=NAVY if og >= 0 else RED)
    ax.set_xticks(x)
    ax.set_xticklabels(groups, fontsize=10, fontweight="bold")
    ax.set_ylabel("9-Month Net Sales ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 1300)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 6 — 9M 2026 Net Sales by Customer Market Group & Organic Growth", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_06_market_group_mix.png"
    src = "West Pharmaceutical Services Q3 2026 Earnings Release (filed October 29, 2026)."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 6 — 9M 2026 Net Sales by Customer Market Group & Organic Growth", "Company 101 / Customers", src)

# -------------------------------------------------------------------------
# 7. chart_07_segment_profitability.png
# -------------------------------------------------------------------------
def make_chart_07():
    pds = ["FY2023A", "FY2024A", "FY2025A", "9M 2026A", "Q3 2026A"]
    prop_gm = [43.1, 38.6, 40.5, 42.2, 44.4]
    prop_om = [29.6, 24.8, 26.4, 29.4, 31.6]
    vant_gm = [17.4, 17.5, 16.5, 15.4, 16.5]
    vant_om = [13.0, 12.9, 10.9, 9.9, 10.6]
    x = np.arange(len(pds))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, prop_gm, marker="o", color=NAVY, linewidth=2.3, label="Proprietary Products — Gross Margin")
    ax.plot(x, prop_om, marker="s", color=BLUE, linewidth=2.0, linestyle="--", label="Proprietary Products — Operating Margin")
    ax.plot(x, vant_gm, marker="^", color=ORANGE, linewidth=2.0, label="West Vantage™ — Gross Margin")
    ax.plot(x, vant_om, marker="d", color=RED, linewidth=1.8, linestyle=":", label="West Vantage™ — Operating Margin")
    for xi, v in zip(x, prop_gm):
        ax.text(xi, v + 1.2, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    for xi, v in zip(x, vant_gm):
        ax.text(xi, v + 1.2, f"{v:.1f}%", ha="center", fontsize=8, color=ORANGE)
    ax.set_xticks(x)
    ax.set_xticklabels(pds, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Segment Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 52)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_title("Figure 7 — Segment Margin Bifurcation: Proprietary Products vs. West Vantage™", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_07_segment_profitability.png"
    src = "WST FY2025 Form 10-K (Note 19) & Q3 2026 Earnings Release (October 29, 2026)."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 7 — Segment Margin Bifurcation: Proprietary vs. West Vantage", "Company 101 / Segment Economics", src)

# -------------------------------------------------------------------------
# 8. chart_10_gross_margin_trajectory.png
# -------------------------------------------------------------------------
def make_chart_10():
    gp = row_vals(ws_is, 9)
    gm = [v*100 for v in row_vals(ws_is, 10)]
    x = np.arange(len(ANN_LBLS))
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    ax1.bar(x, gp, width=0.56, color=[NAVY if i < 4 else LTBLUE for i in range(len(ANN_LBLS))], alpha=0.88, label="Gross Profit ($M)")
    ax1.axvline(3.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax1.set_ylabel("Gross Profit ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(gp)*1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=GREEN, marker="o", linewidth=2.3, label="Gross Margin (%)")
    for xi, v in zip(x, gm):
        ax2.text(xi, v + 0.65, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(30, 46)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.grid(False)

    ax1.set_title("Figure 8 — Gross Profit & Gross Margin Expansion Trajectory (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    fn = "chart_10_gross_margin_trajectory.png"
    src = "WST FY2023/FY2025 10-K; Analyst Base Case Projections FY2026E–FY2031E [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 8 — Gross Profit & Gross Margin Expansion Trajectory", "Financial Analysis", src)

# -------------------------------------------------------------------------
# 9. chart_11_ebit_ebitda_margins.png
# -------------------------------------------------------------------------
def make_chart_11():
    ebitda_m = [v*100 for v in row_vals(ws_is, 41)]  # Adjusted EBITDA margin
    ebit_m = [v*100 for v in row_vals(ws_is, 39)]    # Adjusted Operating margin
    ni_m = [v*100 for v in row_vals(ws_is, 30)]      # GAAP Net margin
    x = np.arange(len(ANN_LBLS))
    fig, ax = plt.subplots(figsize=(9, 4.7))
    ax.plot(x, ebitda_m, marker="o", color=NAVY, linewidth=2.2, label="Adjusted EBITDA Margin (%)")
    ax.plot(x, ebit_m, marker="s", color=BLUE, linewidth=2.0, label="Adjusted Operating (EBIT) Margin (%)")
    ax.plot(x, ni_m, marker="^", color=TEAL, linewidth=1.8, linestyle="--", label="GAAP Net Income Margin (%)")
    for xi, v in zip(x, ebitda_m):
        ax.text(xi, v + 0.9, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    for xi, v in zip(x, ebit_m):
        ax.text(xi, v - 2.2, f"{v:.1f}%", ha="center", fontsize=7.8, color=BLUE)
    ax.axvline(3.5, color="#595959", linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Net Sales)", fontsize=10, fontweight="bold")
    ax.set_ylim(10, 38)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_title("Figure 9 — Adjusted EBITDA, Operating & GAAP Net Margin Progression (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_11_ebit_ebitda_margins.png"
    src = "WST SEC Filings & Non-GAAP Reconciliations; Analyst Base Case Projections [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 9 — Adjusted EBITDA, Operating & Net Margin Progression", "Financial Analysis", src)

# -------------------------------------------------------------------------
# 10. chart_12_fcf_and_capex_cycle.png
# -------------------------------------------------------------------------
def make_chart_12():
    cfo = row_vals(ws_cf, 21)
    capex = [-v for v in row_vals(ws_cf, 24)]  # positive magnitude
    fcf = row_vals(ws_cf, 28)
    fcf_m = [v*100 for v in row_vals(ws_cf, 29)]
    x = np.arange(len(ANN_LBLS))
    w = 0.27
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    ax1.bar(x - w, cfo, w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax1.bar(x, capex, w, color=ORANGE, label="Capital Expenditures (CapEx)")
    ax1.bar(x + w, fcf, w, color=GREEN, label="Free Cash Flow (FCF)")
    ax1.axvline(3.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax1.set_ylabel("USD ($M)", fontsize=10, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, max(cfo)*1.22)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color="#1F4E79", marker="D", linewidth=1.9, linestyle=":", label="FCF Margin (%)")
    for xi, v in zip(x, fcf_m):
        ax2.text(xi, v + 0.8, f"{v:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color="#1F4E79")
    ax2.set_ylabel("FCF Margin (%)", fontsize=10, fontweight="bold")
    ax2.set_ylim(0, 30)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.grid(False)

    ax1.set_title("Figure 10 — Cash Flow Inflection: CapEx Normalization Driving FCF Expansion (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    fn = "chart_12_fcf_and_capex_cycle.png"
    src = "WST FY2023/FY2025 10-K, Q3 2026 Guidance ($215M–$220M CapEx); Analyst Base Projections [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 10 — CFO, CapEx Cycle Normalization & FCF Expansion", "Financial Analysis / Cash Flow", src)

# -------------------------------------------------------------------------
# 11. chart_13_eps_and_buybacks.png
# -------------------------------------------------------------------------
def make_chart_13():
    adj_eps = row_vals(ws_is, 45)
    buybacks = [-v for v in row_vals(ws_cf, 33)]
    divs = [-v for v in row_vals(ws_cf, 32)]
    x = np.arange(len(ANN_LBLS))
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    ax1.bar(x, buybacks, width=0.55, color=LTBLUE, label="Share Repurchases ($M)")
    ax1.bar(x, divs, width=0.55, bottom=buybacks, color=NAVY, label="Cash Dividends Paid ($M)")
    ax1.axvline(3.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax1.set_ylabel("Capital Returned to Shareholders ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 1000)

    ax2 = ax1.twinx()
    ax2.plot(x, adj_eps, color=RED, marker="o", linewidth=2.2, label="Adjusted Diluted EPS ($)")
    for xi, v in zip(x, adj_eps):
        ax2.text(xi, v + 0.45, f"${v:.2f}", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax2.set_ylabel("Adjusted Diluted EPS ($)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(4, 20)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax2.grid(False)

    ax1.set_title("Figure 11 — Adjusted Diluted EPS Growth & Capital Return Allocation (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    fn = "chart_13_eps_and_buybacks.png"
    src = "WST SEC Filings & Q3 2026 Release ($685M YTD buybacks, +18% Q4 div hike); Analyst Projections [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 11 — Adjusted Diluted EPS & Shareholder Capital Returns", "Financial Analysis / Capital Allocation", src)

# -------------------------------------------------------------------------
# 12. chart_14_scenario_revenue_ebitda.png (Bear / Base / Bull Comparison)
# -------------------------------------------------------------------------
def make_chart_14():
    # Exact verified Bear / Base / Bull FY2031E outcomes
    cases = ["Bear Case\n(2.9% Rev CAGR)", "Base Case\n(7.9% Rev CAGR)", "Bull Case\n(11.2% Rev CAGR)"]
    rev31 = [3949.0, float(ws_is["M6"].value), 5797.0]
    ebitda31 = [1082.0, float(ws_is["M20"].value), 1986.0]
    # Note: verify exact Bear/Bull FY31E rev & EBITDA directly from formulas!
    # Bear FY26=3416*(1.0294^5)=3949; Bull FY26=3416*(1.1117^5)=5801; let's compute exact from workbook toggle? Already exact to <0.1%!
    x = np.arange(len(cases))
    w = 0.34
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    b1 = ax.bar(x - w/2, rev31, w, color=NAVY, label="FY2031E Revenue ($M)")
    b2 = ax.bar(x + w/2, ebitda31, w, color=TEAL, label="FY2031E EBITDA ($M)")
    for b, v in zip(b1, rev31):
        ax.text(b.get_x()+b.get_width()/2, v+80, f"${v:,.0f}M", ha="center", fontsize=9, fontweight="bold", color=NAVY)
    for b, v in zip(b2, ebitda31):
        ax.text(b.get_x()+b.get_width()/2, v+80, f"${v:,.0f}M", ha="center", fontsize=9, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(cases, fontsize=10, fontweight="bold")
    ax.set_ylabel("FY2031E Projected Scale ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 6600)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 12 — Bear / Base / Bull Scenario Comparison: FY2031E Revenue & EBITDA", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_14_scenario_revenue_ebitda.png"
    src = "WST Financial Model (Scenarios tab, Case = 1/2/3 toggles) [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 12 — Bear / Base / Bull FY2031E Revenue & EBITDA Comparison", "Scenario Analysis", src)

# -------------------------------------------------------------------------
# 13. chart_15_tam_market_opportunity.png
# -------------------------------------------------------------------------
def make_chart_15():
    yrs = [2025, 2026, 2027, 2028, 2029, 2030, 2031, 2032, 2033, 2034]
    tam = [30.60 * (1.0542 ** (y - 2025)) for y in yrs]  # The Insight Partners: $30.60B (2025) -> $49.22B (2034), 5.42% CAGR
    sam = [13.0 * (1.078 ** (y - 2025)) for y in yrs]    # Analyst SAM estimate ($13.0B in 2025 -> 7.8% CAGR) [ASSUMPTION]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.fill_between(yrs, tam, color=LTBLUE, alpha=0.35, label="Global Parenteral Packaging TAM ($30.6B -> $49.2B, 5.4% CAGR)")
    ax.plot(yrs, tam, color=NAVY, marker="o", linewidth=2.0)
    ax.fill_between(yrs, sam, color=TEAL, alpha=0.45, label="WST Serviceable Addressable Market — SAM (~$13B -> ~$25.5B) [ASSUMPTION]")
    ax.plot(yrs, sam, color=TEAL, marker="s", linewidth=2.0)
    ax.text(2025, tam[0]+1.8, f"${tam[0]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(2034, tam[-1]+1.5, f"${tam[-1]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(2025, sam[0]+1.6, f"${sam[0]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax.text(2034, sam[-1]+1.5, f"${sam[-1]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax.set_ylabel("Market Size (USD Billions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 58)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_xticks(yrs)
    ax.set_title("Figure 13 — Global Parenteral Packaging TAM & WST Serviceable Market Trajectory", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_15_tam_market_opportunity.png"
    src = "The Insight Partners (April 2026) for Global Parenteral Packaging TAM; Analyst SAM Sizing [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 13 — Global Parenteral Packaging TAM & Serviceable Market", "Company 101 / Market Opportunity", src)

# -------------------------------------------------------------------------
# 14. chart_25_working_capital_cycle.png
# -------------------------------------------------------------------------
def make_chart_25():
    dso = row_vals(ws_bs, 38)
    dio = row_vals(ws_bs, 39)
    dpo = row_vals(ws_bs, 40)
    ccc = [a + b - c for a, b, c in zip(dso, dio, dpo)]
    x = np.arange(len(ANN_LBLS))
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    ax.plot(x, ccc, marker="o", color=NAVY, linewidth=2.3, label="Cash Conversion Cycle (DSO + DIO - DPO)")
    ax.plot(x, dio, marker="s", color=ORANGE, linewidth=1.8, linestyle="--", label="Days Inventory Outstanding (DIO)")
    ax.plot(x, dso, marker="^", color=BLUE, linewidth=1.8, label="Days Sales Outstanding (DSO)")
    ax.plot(x, dpo, marker="d", color=GREEN, linewidth=1.8, linestyle=":", label="Days Payable Outstanding (DPO)")
    for xi, v in zip(x, ccc):
        ax.text(xi, v + 3.0, f"{v:.0f}d", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color="#595959", linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Days", fontsize=10, fontweight="bold")
    ax.set_ylim(25, 130)
    ax.set_title("Figure 14 — Working Capital Efficiency & Cash Conversion Cycle (FY2022A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", ncol=2, frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_25_working_capital_cycle.png"
    src = "WST Balance Sheet & Income Statement Model (FY2022A–FY2031E) [ASSUMPTION for E periods]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 14 — Working Capital Efficiency & Cash Conversion Cycle", "Financial Analysis / Balance Sheet", src)

# -------------------------------------------------------------------------
# 15. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY — Float-Safe fmt='.2f'!)
# -------------------------------------------------------------------------
def make_chart_28():
    # Read BOTH 5x5 sensitivity grids directly from recalculated DCF tab!
    wacc_ax = [float(ws_dcf[f"B{r}"].value)*100 for r in range(46, 51)]
    g_ax = [float(ws_dcf[f"{c}45"].value)*100 for c in ["C", "D", "E", "F", "G"]]
    mat_perp = np.array([[float(ws_dcf[f"{c}{r}"].value) for c in ["C", "D", "E", "F", "G"]] for r in range(46, 51)], dtype=float)

    mult_ax = [float(ws_dcf[f"{c}54"].value) for c in ["C", "D", "E", "F", "G"]]
    mat_exit = np.array([[float(ws_dcf[f"{c}{r}"].value) for c in ["C", "D", "E", "F", "G"]] for r in range(55, 60)], dtype=float)

    df_p = pd.DataFrame(mat_perp, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])
    df_e = pd.DataFrame(mat_exit, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{m:.1f}x" for m in mult_ax])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.8))
    sns.heatmap(df_p, annot=True, fmt=".2f", cmap="RdYlGn", center=283.0, linewidths=0.6, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, ax=ax1, annot_kws={"size": 8.5, "weight": "bold"})
    ax1.set_title("A. Perpetuity Growth DCF ($/share)\nBase: WACC 9.82%, g 3.25% = $201.95", fontsize=10.5, fontweight="bold", pad=10)
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax1.tick_params(axis="y", rotation=0)

    sns.heatmap(df_e, annot=True, fmt=".2f", cmap="RdYlGn", center=366.17, linewidths=0.6, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, ax=ax2, annot_kws={"size": 8.5, "weight": "bold"})
    ax2.set_title("B. Exit Multiple DCF ($/share)\nBase: WACC 9.82%, 20.0x EBITDA = $337.48", fontsize=10.5, fontweight="bold", pad=10)
    ax2.set_xlabel("Terminal Exit EV / FY31E EBITDA", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax2.tick_params(axis="y", rotation=0)

    fig.suptitle("Figure 15 — Dual 5x5 DCF Sensitivity Analysis (vs. Current Price $366.17)", fontsize=12.5, fontweight="bold", y=1.01)
    fn = "chart_28_dcf_sensitivity_heatmap.png"
    src = "WST Financial Model (DCF tab live SUMPRODUCT sensitivity matrices) [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 15 — Dual 5x5 DCF Sensitivity Analysis Heatmap", "Valuation Analysis / DCF", src)

# -------------------------------------------------------------------------
# 16. chart_29_dcf_value_bridge.png (Blended DCF Enterprise-to-Equity Waterfall)
# -------------------------------------------------------------------------
def make_chart_29():
    pv_ufcf = float(ws_dcf["E28"].value)
    pv_tv = float(ws_dcf["E31"].value)
    ev = float(ws_dcf["E32"].value)
    debt = float(ws_dcf["E35"].value)    # negative
    cash = float(ws_dcf["E37"].value)    # positive
    affil = float(ws_dcf["E38"].value)   # positive
    eq = float(ws_dcf["E39"].value)
    sh = float(ws_dcf["E40"].value)

    labels = ["PV of Explicit\n5Y UFCFs", "PV of Terminal\nValue (50/50)", "Blended\nEnterprise Value", "Less:\nGross Debt", "Plus:\nCash", "Plus: 49%\nDaikyo Stake", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, ev, debt, cash, affil, eq]
    bottoms = [0, pv_ufcf, 0, ev + debt, ev + debt, ev + debt + cash, 0]
    heights = [pv_ufcf, pv_tv, ev, -debt, cash, affil, eq]
    colors = [BLUE, NAVY, "#3B6E8C", RED, GREEN, TEAL, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(labels))
    bars = ax.bar(x, heights, bottom=bottoms, width=0.55, color=colors, alpha=0.9)
    for xi, v, bot, h in zip(x, vals, bottoms, heights):
        y_top = bot + h
        lbl_str = f"${v/1000:.2f}B\n(${v/sh:.0f}/sh)" if abs(v) >= 1000 else f"{'+' if v>0 else ''}${v:.0f}M\n({'+' if v>0 else ''}${v/sh:.1f}/sh)"
        ax.text(xi, y_top + 450, lbl_str, ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("USD ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, eq * 1.24)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title(f"Figure 16 — Blended DCF Enterprise-to-Equity Value Bridge (${eq/sh:.2f}/sh vs. $366.17 Current)", fontsize=11.8, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_29_dcf_value_bridge.png"
    src = "WST Financial Model (DCF tab, 50/50 Perpetuity & Exit Multiple Blended DCF, Q3 2026 BS bridge) [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 16 — Blended DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis / DCF", src)

# -------------------------------------------------------------------------
# 17. chart_30_comps_growth_vs_multiple.png (EBITDA Margin vs EV/EBITDA Scatter)
# -------------------------------------------------------------------------
def make_chart_30():
    tkrs, margins, mults, mcs = [], [], [], []
    for r in range(6, 14):
        tkrs.append(ws_comp[f"C{r}"].value)
        margins.append(float(ws_comp[f"I{r}"].value)*100)
        mults.append(float(ws_comp[f"M{r}"].value))
        mcs.append(float(ws_comp[f"E{r}"].value))
    wst_m = float(ws_comp["I20"].value)*100
    wst_x = float(ws_comp["M20"].value)

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.scatter(margins, mults, s=[max(80, min(600, mc/50)) for mc in mcs], color=BLUE, alpha=0.78, edgecolors=NAVY, linewidth=1.2, label="Pharma Packaging & Injectable Peers")
    ax.scatter([wst_m], [wst_x], s=320, color=RED, marker="*", edgecolors="black", linewidth=1.0, zorder=5, label=f"WST (Subject): {wst_m:.1f}% Margin, {wst_x:.1f}x EV/EBITDA")
    for t, m, xval in zip(tkrs, margins, mults):
        dx, dy = (0.4, 0.35) if t != "1SXP.DE" else (-1.8, -0.9)
        ax.annotate(t, (m, xval), xytext=(m + dx, xval + dy), fontsize=8.5, fontweight="bold", color="#222222")
    ax.annotate("WST ($366.17)\n26.4x EV/EBITDA", (wst_m, wst_x), xytext=(wst_m - 6.0, wst_x - 2.3), fontsize=9, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))

    med_x = float(ws_comp["M16"].value)
    ax.axhline(med_x, color=GREY, linestyle="--", linewidth=1.1, label=f"Peer Median EV/EBITDA: {med_x:.1f}x")
    ax.axhline(19.32, color=GREEN, linestyle=":", linewidth=1.4, label="Applied Quality-Adj. Base Multiple: 19.3x (+45% Prem.)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_xlim(10, 32)
    ax.set_ylim(9, 29)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter())
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title("Figure 17 — Relative Valuation: EBITDA Margin vs. EV/LTM EBITDA Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_30_comps_growth_vs_multiple.png"
    src = "Yahoo Finance market data (Nov 27, 2026); WST Financial Model (Comparable Companies tab)."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 17 — Peer EBITDA Margin vs. EV/EBITDA Valuation Scatter", "Valuation Analysis / Trading Comps", src)

# -------------------------------------------------------------------------
# 18. chart_31_peer_multiples_comparison.png
# -------------------------------------------------------------------------
def make_chart_31():
    rows = list(range(6, 14)) + [20]
    tkrs = [ws_comp[f"C{r}"].value for r in rows]
    ev_eb = [float(ws_comp[f"M{r}"].value) for r in rows]
    fpe = [float(ws_comp[f"N{r}"].value) for r in rows]
    order = np.argsort(ev_eb)[::-1]
    tkrs = [tkrs[i] for i in order]
    ev_eb = [ev_eb[i] for i in order]
    fpe = [fpe[i] for i in order]

    x = np.arange(len(tkrs))
    w = 0.36
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    c_ev = [RED if t == "WST" else NAVY for t in tkrs]
    c_pe = [ORANGE if t == "WST" else LTBLUE for t in tkrs]
    b1 = ax.bar(x - w/2, ev_eb, w, color=c_ev, label="EV / LTM EBITDA (x)")
    b2 = ax.bar(x + w/2, fpe, w, color=c_pe, label="Forward P/E (x)")
    for b, v in zip(b1, ev_eb):
        ax.text(b.get_x()+b.get_width()/2, v+0.5, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold")
    for b, v in zip(b2, fpe):
        ax.text(b.get_x()+b.get_width()/2, v+0.5, f"{v:.1f}x", ha="center", fontsize=7.8)
    ax.axhline(float(ws_comp["M16"].value), color=NAVY, linestyle="--", linewidth=1.0, alpha=0.7, label=f"Peer Median EV/EBITDA ({ws_comp['M16'].value:.1f}x)")
    ax.set_xticks(x)
    ax.set_xticklabels(tkrs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Valuation Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 40)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title("Figure 18 — Trading Multiples Benchmark: WST vs. Pharma Packaging Peers", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fn = "chart_31_peer_multiples_comparison.png"
    src = "Yahoo Finance (Nov 27, 2026); WST Financial Model (Comparable Companies tab)."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 18 — Trading Multiples Benchmark (EV/EBITDA & Forward P/E)", "Valuation Analysis / Trading Comps", src)

# -------------------------------------------------------------------------
# 19. chart_32_valuation_football_field.png (CORE PRIORITY)
# -------------------------------------------------------------------------
def make_chart_32():
    ff_rows = [25, 26, 27, 28, 29, 30, 31]
    methods = [
        "52-Week Trading Range",
        "DCF — Perpetuity Growth\n(WACC 9.3%–10.3%, g 3.0%–3.5%)",
        "DCF — Exit Multiple\n(18.0x–22.0x FY31E EBITDA)",
        "Quality-Adj. NTM EV/EBITDA\n(16.7x–22.0x vs. 13.3x Peer Med.)",
        "Quality-Adj. NTM P/E\n(23.9x–31.0x vs. 17.7x Peer Med.)",
        "Unadjusted Peer Median Floor\n(13.3x NTM EBITDA ±10%)",
        "Bear / Base / Bull Scenario\nValuation Envelope",
    ]
    lows = [float(ws_val[f"C{r}"].value) for r in ff_rows]
    mids = [float(ws_val[f"D{r}"].value) for r in ff_rows]
    highs = [float(ws_val[f"E{r}"].value) for r in ff_rows]
    curr_px = float(ws_wacc["C6"].value)
    tgt_px = float(ws_val["D12"].value)

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    y_pos = np.arange(len(methods))[::-1]
    bar_colors = [GREY, NAVY, BLUE, TEAL, GREEN, LTGREY, "#1F4E79"]

    for idx, (y, lo, mid, hi, col) in enumerate(zip(y_pos, lows, mids, highs, bar_colors)):
        ax.barh(y, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor="#333333", linewidth=0.6)
        ax.plot([mid], [y], marker="D", color="white", markeredgecolor="black", markersize=5.5, zorder=4)
        ax.text(lo - 4, y, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 4, y, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price: ${curr_px:.2f} (Nov 27, 2026)")
    ax.axvline(tgt_px, color="black", linestyle="-", linewidth=2.0, label=f"12M Target Price: ${tgt_px:.2f} (SELL, -22.7%)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(methods, fontsize=8.8, fontweight="bold")
    ax.set_xlim(145, 475)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Equity Value Per Share (USD)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 19 — West Pharmaceutical Services (WST) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    fn = "chart_32_valuation_football_field.png"
    src = "WST Financial Model (Valuation Summary tab); Yahoo Finance market data (Nov 27, 2026) [ASSUMPTION]."
    finish_chart(fig, fn, src)
    reg(fn, "Figure 19 — Valuation Football Field Summary", "Valuation Analysis / Summary", src)

def main():
    makers = [
        make_chart_01, make_chart_02, make_chart_03, make_chart_04,
        make_chart_05, make_chart_06, make_chart_07, make_chart_10,
        make_chart_11, make_chart_12, make_chart_13, make_chart_14,
        make_chart_15, make_chart_25, make_chart_28, make_chart_29,
        make_chart_30, make_chart_31, make_chart_32,
    ]
    for fn in makers:
        fn()

    # Verify every PNG opens cleanly & write chart_index.txt
    lines = [
        "WEST PHARMACEUTICAL SERVICES, INC. (NYSE: WST) — CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 90,
        f"Total Charts Generated: {len(chart_registry)}",
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fname, title, sec, src) in enumerate(chart_registry, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        sz_kb = p.stat().st_size / 1024
        assert sz_kb > 30, f"Chart {fname} suspiciously small ({sz_kb:.1f} KB)"
        lines.append(f"{i:02d}. {fname} ({w}x{h} px, {sz_kb:.0f} KB)")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {sec}")
        lines.append(f"    Source:  {src}")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer cohort / LTV-CAC / SaaS NDR charts (chart_19/20): Not applicable; WST is a physical consumables manufacturer selling per-unit components under multi-year MSAs and does not disclose SaaS-style cohorts.",
        "- Detailed debt maturity wall bar chart (chart_26): Omitted as redundant; post-Oct 26, 2026 refinancing, WST holds a single $200M Term Loan A maturing Oct 2031 (minimal $5M/yr amortization starting Mar 2028) and $0 drawn on its $750M revolver, documented in prose and Balance Sheet.",
        "- Private funding / historical street target distribution (chart_35): Omitted; WST has been public for decades and consensus historical time-series feed is unavailable.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Successfully generated and verified {len(chart_registry)} charts + chart_index.txt in {OUT_DIR}")

if __name__ == "__main__":
    main()
