#!/usr/bin/env python3
"""
Colgate-Palmolive Company (NYSE: CL) — Task 4 Institutional Chart Generator
Generates 20 high-resolution (300 DPI) PNG charts + chart_index.txt directly from:
  - research/companies/CL/models/CL_Financial_Model_2026-11-30.xlsx (LibreOffice-cached values)
  - research/companies/CL/data/model_summary.json & market CSVs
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

DATA_DIR = Path("research/companies/CL/data")
MODEL_PATH = Path("research/companies/CL/models/CL_Financial_Model_2026-11-30.xlsx")
CHART_DIR = Path("research/companies/CL/reports/charts")
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette (Clean Navy / Slate / Steel / Teal / Accent Red-Coral)
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#1B7A78"
GOLD = "#C59B27"
CORAL = "#C0504D"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"
GREEN = "#2E8B57"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
})

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comps = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]
summary = json.loads((DATA_DIR / "model_summary.json").read_text())

chart_index = []


def save_chart(fig, fname, title, source):
    fig.text(0.01, 0.01, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color="#666666", style="italic")
    fig.tight_layout(rect=[0, 0.03, 1, 0.96])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight")
    plt.close(fig)
    chart_index.append((fname, title, source))
    print(f"  Saved {fname}")


# Helper to extract IS/CF/BS annual series (excluding LTM col G -> cols C,D,E,F,H,I,J,K,L)
ANN_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12]
ANN_YEARS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
REV_COLS = [3, 4, 5, 7, 8, 9, 10, 11]
REV_YEARS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]


def row_vals(ws, row, cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


# ---------------------------------------------------------------------------
# CHART 01: 24-Month Indexed Stock Price Performance (CL vs S&P 500, XLP, PG)
# ---------------------------------------------------------------------------
def make_chart_01():
    cl = pd.read_csv(DATA_DIR / "cl_history_5y.csv", index_col=0)
    sp = pd.read_csv(DATA_DIR / "sp500_history_5y.csv", index_col=0)
    xlp = pd.read_csv(DATA_DIR / "xlp_history_5y.csv", index_col=0)
    pg = pd.read_csv(DATA_DIR / "pg_history_5y.csv", index_col=0)
    for df in (cl, sp, xlp, pg):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)
    cutoff = cl.index.max() - pd.Timedelta(days=730)
    df = pd.DataFrame({
        "CL": cl.loc[cl.index >= cutoff, "Close"],
        "S&P 500": sp.loc[sp.index >= cutoff, "Close"],
        "XLP (Staples)": xlp.loc[xlp.index >= cutoff, "Close"],
        "PG": pg.loc[pg.index >= cutoff, "Close"],
    }).dropna()
    idx_df = df / df.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.5, 5.2), gridspec_kw={"height_ratios": [1.3, 1]}, sharex=True)
    fig.suptitle("Colgate-Palmolive (NYSE: CL) — 24-Month Stock Price & Relative Performance", fontsize=12, fontweight="bold", color=NAVY)

    ax1.plot(df.index, df["CL"], color=NAVY, linewidth=2.0, label=f"CL Close ($99.76 as of 2026-11-27)")
    ax1.axhline(103.00, color=GREEN, linestyle="--", linewidth=1.3, label="12M Target Price: $103.00 (+3.25%, Hold)")
    ax1.axhline(101.81, color=SLATE, linestyle=":", linewidth=0.9, alpha=0.8, label="52W High ($101.81) / Low ($75.96)")
    ax1.axhline(75.96, color=SLATE, linestyle=":", linewidth=0.9, alpha=0.8)
    ax1.set_ylabel("CL Share Price ($)", fontsize=9, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", fontsize=7.5, frameon=True, facecolor="white", framealpha=0.9)

    ax2.plot(idx_df.index, idx_df["CL"], color=NAVY, linewidth=2.0, label=f"CL ({idx_df['CL'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["S&P 500"], color=CORAL, linewidth=1.4, label=f"S&P 500 ({idx_df['S&P 500'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["XLP (Staples)"], color=TEAL, linewidth=1.4, label=f"XLP ({idx_df['XLP (Staples)'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["PG"], color=GOLD, linewidth=1.3, linestyle="--", label=f"PG ({idx_df['PG'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#999999", linewidth=0.8)
    ax2.set_ylabel("Indexed (Base = 100)", fontsize=9, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=7.5, ncol=2, frameon=True, facecolor="white", framealpha=0.9)

    save_chart(fig, "chart_01_stock_price_performance.png",
               "24-Month Stock Price & Indexed Relative Performance (CL vs. S&P 500, XLP, PG)",
               "Yahoo Finance daily closing prices through 2026-11-27; internal draft model")


# ---------------------------------------------------------------------------
# CHART 02: Consolidated Net Sales & YoY Growth (FY22A - FY30E)
# ---------------------------------------------------------------------------
def make_chart_02():
    revs = [v / 1000.0 for v in row_vals(ws_is, 7, ANN_COLS)]
    g = [None] + [float(ws_is.cell(8, c).value) * 100 for c in ANN_COLS[1:]]
    # FY22A YoY growth = 17967/17421 - 1 = 3.13%
    g[0] = 3.13
    x = np.arange(len(ANN_YEARS))
    colors = [NAVY]*4 + [LIGHT_BLUE]*5

    fig, ax1 = plt.subplots(figsize=(8.2, 4.6))
    fig.suptitle("Consolidated Net Sales ($B) & YoY Growth Trajectory (FY2022A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY)
    bars = ax1.bar(x, revs, width=0.58, color=colors, edgecolor="white", zorder=3)
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.22)
    ax1.set_ylabel("Net Sales ($ Billions)", fontsize=9, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YEARS, fontsize=8.5)
    ax1.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax1.text(3.6, max(revs)*1.13, "Base Case Forecast [ASSUMPTION] →", fontsize=8, color=SLATE, style="italic")

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, g, color=CORAL, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth (%)", zorder=4)
    for xi, gv in zip(x, g):
        ax2.text(xi, gv + 0.45, f"{gv:+.1f}%", ha="center", va="bottom", fontsize=7.5, color=CORAL, fontweight="bold")
    ax2.set_ylim(0, 11.5)
    ax2.set_ylabel("YoY Net Sales Growth (%)", fontsize=9, fontweight="bold", color=CORAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)

    save_chart(fig, "chart_02_revenue_and_growth.png",
               "Consolidated Net Sales & YoY Growth Trajectory (FY2022A–FY2030E)",
               "CL FY2023 & FY2025 Form 10-Ks; FY2026E–FY2030E Base Case model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY): Revenue by Product Category (Stacked Area)
# ---------------------------------------------------------------------------
def make_chart_03():
    oral = [v / 1000.0 for v in row_vals(ws_rev, 37, REV_COLS)]
    pet = [v / 1000.0 for v in row_vals(ws_rev, 40, REV_COLS)]
    pers = [v / 1000.0 for v in row_vals(ws_rev, 38, REV_COLS)]
    home = [v / 1000.0 for v in row_vals(ws_rev, 39, REV_COLS)]
    x = np.arange(len(REV_YEARS))

    fig, ax = plt.subplots(figsize=(8.4, 4.8))
    fig.suptitle("Revenue by Product Category — Stacked Area (FY2023A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY)
    ax.stackplot(x, oral, pet, pers, home,
                 labels=["Oral Care (44% FY25A)", "Hill's Pet Nutrition (23% FY25A)",
                         "Personal Care (17% FY25A)", "Home Care (16% FY25A)"],
                 colors=[NAVY, TEAL, LIGHT_BLUE, GOLD], alpha=0.88)
    totals = [a+b+c+d for a, b, c, d in zip(oral, pet, pers, home)]
    for xi, tot in zip(x, totals):
        ax.text(xi, tot + 0.4, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color="black", linestyle="--", linewidth=1.0)
    ax.text(2.6, max(totals)*1.08, "Forecast [ASSUMPTION] →", fontsize=8, style="italic", color=SLATE)
    ax.set_xticks(x)
    ax.set_xticklabels(REV_YEARS, fontsize=8.5)
    ax.set_ylim(0, max(totals) * 1.18)
    ax.set_ylabel("Net Sales ($ Billions)", fontsize=9, fontweight="bold")
    ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
               "Revenue by Product Category — Stacked Area (FY2023A–FY2030E)",
               "CL FY2025 Form 10-K Note 1 & Note 14; Base Case projections [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY): Revenue by Recast Division / Geography (Stacked Bar)
# ---------------------------------------------------------------------------
def make_chart_04():
    latam = np.array([v / 1000.0 for v in row_vals(ws_rev, 7, REV_COLS)])
    hills = np.array([v / 1000.0 for v in row_vals(ws_rev, 12, REV_COLS)])
    emea = np.array([v / 1000.0 for v in row_vals(ws_rev, 8, REV_COLS)])
    na = np.array([v / 1000.0 for v in row_vals(ws_rev, 6, REV_COLS)])
    apac = np.array([v / 1000.0 for v in row_vals(ws_rev, 9, REV_COLS)])
    x = np.arange(len(REV_YEARS))

    fig, ax = plt.subplots(figsize=(8.6, 4.9))
    fig.suptitle("Revenue by Recast Operating Division / Geography (FY2023A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY)
    b1 = ax.bar(x, latam, width=0.58, label="Latin America (23.4% FY25A)", color=NAVY)
    b2 = ax.bar(x, hills, width=0.58, bottom=latam, label="Hill's Pet Nutrition (22.6%)", color=TEAL)
    b3 = ax.bar(x, emea, width=0.58, bottom=latam+hills, label="EMEA incl. Skin Health (21.0%)", color=BLUE)
    b4 = ax.bar(x, na, width=0.58, bottom=latam+hills+emea, label="North America (18.0%)", color=LIGHT_BLUE)
    b5 = ax.bar(x, apac, width=0.58, bottom=latam+hills+emea+na, label="Asia Pacific (14.9%)", color=GOLD)

    tots = latam + hills + emea + na + apac
    for xi, tot in zip(x, tots):
        ax.text(xi, tot + 0.35, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.text(2.6, max(tots)*1.08, "Base Case Forecast [ASSUMPTION] →", fontsize=8, color=SLATE, style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(REV_YEARS, fontsize=8.5)
    ax.set_ylim(0, max(tots)*1.20)
    ax.set_ylabel("Net Sales ($ Billions)", fontsize=9, fontweight="bold")
    ax.legend(loc="upper left", ncol=2, fontsize=7.8, frameon=True, facecolor="white")

    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png",
               "Revenue by Recast Operating Division / Geography (FY2023A–FY2030E)",
               "CL March 17, 2026 Segment Recast Form 8-K, Q3 2026 10-Q; Base Case [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 05: Q3 2026 Divisional Organic Growth Drivers (Volume, Pricing, FX)
# ---------------------------------------------------------------------------
def make_chart_05():
    divs = ["North\nAmerica", "Latin\nAmerica", "EMEA", "Asia\nPacific", "Hill's Pet\nNutrition", "Total\nCompany"]
    vol = [-3.7, 3.9, 3.5, 1.9, 1.8, 1.7]
    prc = [2.2, 2.1, -0.9, 2.8, 3.9, 2.0]
    fx = [-0.2, 6.5, -1.2, -1.1, -0.1, 1.0]
    org = [-1.6, 6.0, 2.7, 4.6, 5.7, 3.6]
    x = np.arange(len(divs))
    w = 0.24

    fig, ax = plt.subplots(figsize=(8.5, 4.7))
    fig.suptitle("Q3 2026 Divisional Sales Growth Decomposition (Volume, Pricing & FX)", fontsize=12, fontweight="bold", color=NAVY)
    ax.bar(x - w, vol, width=w, label="Volume (%)", color=NAVY)
    ax.bar(x, prc, width=w, label="Pricing (%)", color=TEAL)
    ax.bar(x + w, fx, width=w, label="Foreign Exchange (%)", color=GOLD)
    ax.scatter(x, org, color=CORAL, s=65, zorder=5, label="Organic Sales Growth (%)")
    for xi, ov in zip(x, org):
        ax.text(xi, ov + (0.6 if ov >= 0 else -1.1), f"{ov:+.1f}%", ha="center", fontsize=8, fontweight="bold", color=CORAL)
    ax.axhline(0, color="black", linewidth=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(divs, fontsize=8.5)
    ax.set_ylabel("YoY Change (%)", fontsize=9, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(-5.5, 8.8)
    ax.legend(loc="upper right", ncol=2, fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_05_q3_2026_organic_growth_drivers.png",
               "Q3 2026 Divisional Sales Growth Decomposition (Volume, Pricing, FX & Organic)",
               "CL Q3 2026 Earnings Release Form 8-K Table 6 (filed 2026-10-30)")


# ---------------------------------------------------------------------------
# CHART 06: Recast Divisional Operating Margins (FY23A - LTM Q3 26A)
# ---------------------------------------------------------------------------
def make_chart_06():
    divs = ["Latin America", "Asia Pacific", "Hill's Pet Nutrition", "EMEA (incl. Skin)", "North America"]
    # Recast OP / Sales from Revenue Model Rows 44..48 / Rows 6..9, 12
    op_rows = [45, 47, 48, 46, 44]
    rev_rows = [7, 9, 12, 8, 6]
    m23 = [ws_rev.cell(o, 3).value / ws_rev.cell(r, 3).value * 100 for o, r in zip(op_rows, rev_rows)]
    m24 = [ws_rev.cell(o, 4).value / ws_rev.cell(r, 4).value * 100 for o, r in zip(op_rows, rev_rows)]
    m25 = [ws_rev.cell(o, 5).value / ws_rev.cell(r, 5).value * 100 for o, r in zip(op_rows, rev_rows)]
    mltm = [ws_rev.cell(o, 6).value / ws_rev.cell(r, 6).value * 100 for o, r in zip(op_rows, rev_rows)]

    x = np.arange(len(divs))
    w = 0.20
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    fig.suptitle("Operating Profit Margin by Recast Division (FY2023A–LTM Q3 2026A)", fontsize=12, fontweight="bold", color=NAVY)
    ax.bar(x - 1.5*w, m23, width=w, label="FY2023A", color=PALE_BLUE)
    ax.bar(x - 0.5*w, m24, width=w, label="FY2024A", color=LIGHT_BLUE)
    ax.bar(x + 0.5*w, m25, width=w, label="FY2025A", color=BLUE)
    b_ltm = ax.bar(x + 1.5*w, mltm, width=w, label="LTM Q3 26A", color=NAVY)
    for b, v in zip(b_ltm, mltm):
        ax.text(b.get_x()+b.get_width()/2, v+0.5, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(divs, fontsize=8.5)
    ax.set_ylabel("Segment Operating Margin (%)", fontsize=9, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 36)
    ax.legend(loc="upper right", ncol=4, fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_06_segment_operating_margins.png",
               "Operating Profit Margin by Recast Division (FY2023A–LTM Q3 2026A)",
               "CL March 17, 2026 Segment Recast Form 8-K & Q3 2026 Form 10-Q")


# ---------------------------------------------------------------------------
# CHART 07: Consolidated Gross Margin Trajectory vs. Peer Median
# ---------------------------------------------------------------------------
def make_chart_07():
    gm = [v * 100 for v in row_vals(ws_is, 11, ANN_COLS)]
    x = np.arange(len(ANN_YEARS))
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    fig.suptitle("Consolidated GAAP Gross Margin Expansion vs. Peer Median (FY2022A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY)
    ax.plot(x[:4], gm[:4], color=NAVY, marker="o", linewidth=2.4, markersize=6.5, label="CL Actual GAAP Gross Margin")
    ax.plot(x[3:], gm[3:], color=LIGHT_BLUE, marker="o", linestyle="--", linewidth=2.2, markersize=6.0, label="CL Base Case Forecast [ASSUMPTION]")
    ax.axhline(44.2, color=CORAL, linestyle=":", linewidth=1.6, label="HPC & Pet Peer Median Gross Margin (44.2%)")
    ax.axhline(50.6, color=GOLD, linestyle="-.", linewidth=1.3, label="Procter & Gamble LTM Gross Margin (50.6%)")
    for xi, v in zip(x, gm):
        ax.text(xi, v + 0.7, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=8.5)
    ax.set_ylim(40, 66)
    ax.set_ylabel("Gross Profit Margin (%)", fontsize=9, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_07_gross_margin_progression.png",
               "Consolidated GAAP Gross Margin Progression vs. Peer Median (FY2022A–FY2030E)",
               "CL FY2023/FY2025 10-Ks, Yahoo Finance (2026-11-27), Base Case model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 08: GAAP EBIT, Base Business EBIT & GAAP EBITDA Margins
# ---------------------------------------------------------------------------
def make_chart_08():
    ebit_m = [v * 100 for v in row_vals(ws_is, 16, ANN_COLS)]
    base_m = [v * 100 for v in row_vals(ws_is, 38, ANN_COLS)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 32, ANN_COLS)]
    x = np.arange(len(ANN_YEARS))

    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    fig.suptitle("Operating Profitability: GAAP EBIT, Base Business EBIT & GAAP EBITDA Margins", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.plot(x, ebitda_m, color=TEAL, marker="s", linewidth=2.1, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, base_m, color=NAVY, marker="o", linewidth=2.2, label="Non-GAAP Base Business EBIT Margin")
    ax.plot(x, ebit_m, color=CORAL, marker="^", linestyle="--", linewidth=1.8, label="GAAP EBIT Margin (incl. Impairments & SGPP)")
    for xi in [0, 2, 3, 4, 8]:
        ax.text(xi, ebitda_m[xi]+0.6, f"{ebitda_m[xi]:.1f}%", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
        ax.text(xi, ebit_m[xi]-1.2, f"{ebit_m[xi]:.1f}%", ha="center", fontsize=7.5, color=CORAL, fontweight="bold")
    ax.annotate("FY25A $919M\nFilorga Impairment", xy=(3, ebit_m[3]), xytext=(2.1, 13.5),
                arrowprops=dict(arrowstyle="->", color=CORAL), fontsize=7.8, color=CORAL, fontweight="bold")
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=8.5)
    ax.set_ylim(12, 30)
    ax.set_ylabel("Margin (% of Net Sales)", fontsize=9, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_08_ebit_ebitda_margins.png",
               "GAAP EBIT, Non-GAAP Base Business EBIT & GAAP EBITDA Margins (FY2022A–FY2030E)",
               "CL SEC Filings & Earnings Releases; Base Case model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 09: Advertising & R&D Brand Reinvestment Engine
# ---------------------------------------------------------------------------
def make_chart_09():
    revs = row_vals(ws_is, 7, ANN_COLS)
    ad = row_vals(ws_is, 35, ANN_COLS)
    rd = row_vals(ws_is, 36, ANN_COLS)
    ad_pct = [a / r * 100 for a, r in zip(ad, revs)]
    x = np.arange(len(ANN_YEARS))

    fig, ax1 = plt.subplots(figsize=(8.3, 4.6))
    fig.suptitle("Brand & Science Reinvestment: Advertising & R&D Spend (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY)
    ax1.bar(x, ad, width=0.55, label="Advertising Expense ($M)", color=NAVY)
    ax1.bar(x, rd, width=0.55, bottom=ad, label="R&D Expense ($M)", color=TEAL)
    for xi, a, r in zip(x, ad, rd):
        ax1.text(xi, a+r+65, f"${a+r:,.0f}M", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 4800)
    ax1.set_ylabel("Annual Investment ($ Millions)", fontsize=9, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YEARS, fontsize=8.5)
    ax1.axvline(3.5, color=SLATE, linestyle="--", linewidth=0.9)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, ad_pct, color=CORAL, marker="o", linewidth=2.1, label="Advertising % of Sales")
    for xi, p in zip(x, ad_pct):
        ax2.text(xi, p + 0.25, f"{p:.1f}%", ha="center", fontsize=7.5, color=CORAL, fontweight="bold")
    ax2.set_ylim(9, 16.5)
    ax2.set_ylabel("Advertising % of Net Sales", fontsize=9, fontweight="bold", color=CORAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_09_advertising_and_rd_investment.png",
               "Advertising & R&D Investment Dollars and Intensity (FY2022A–FY2030E)",
               "CL FY2025 Form 10-K Note 17; FY2026E–FY2030E Base Case [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 10: Diluted EPS Trajectory (GAAP vs. Non-GAAP Base Business)
# ---------------------------------------------------------------------------
def make_chart_10():
    gaap_eps = row_vals(ws_is, 27, ANN_COLS)
    base_eps = row_vals(ws_is, 39, ANN_COLS)
    x = np.arange(len(ANN_YEARS))
    w = 0.36

    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    fig.suptitle("Diluted EPS Trajectory: GAAP vs. Non-GAAP Base Business (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY)
    b1 = ax.bar(x - w/2, gaap_eps, width=w, label="GAAP Diluted EPS ($)", color=NAVY)
    b2 = ax.bar(x + w/2, base_eps, width=w, label="Non-GAAP Base Business EPS ($)", color=TEAL)
    for b, v in zip(b1, gaap_eps):
        ax.text(b.get_x()+b.get_width()/2, v+0.09, f"${v:.2f}", ha="center", fontsize=7.2, color=NAVY, fontweight="bold")
    for b, v in zip(b2, base_eps):
        ax.text(b.get_x()+b.get_width()/2, v+0.09, f"${v:.2f}", ha="center", fontsize=7.2, color=TEAL, fontweight="bold")
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax.text(3.6, 6.0, "Base Case Forecast [ASSUMPTION] →", fontsize=8, style="italic", color=SLATE)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=8.5)
    ax.set_ylim(0, 6.6)
    ax.set_ylabel("Diluted EPS ($)", fontsize=9, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")

    save_chart(fig, "chart_10_eps_trajectory_gaap_base.png",
               "Diluted EPS Trajectory: GAAP vs. Non-GAAP Base Business (FY2022A–FY2030E)",
               "CL SEC Filings & Q4 2025/Q3 2026 Non-GAAP Tables; Base Case [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 11: Operating Cash Flow, CapEx & Levered Free Cash Flow
# ---------------------------------------------------------------------------
def make_chart_11():
    cfo = row_vals(ws_cf, 16, ANN_COLS)
    capex = [-v for v in row_vals(ws_cf, 19, ANN_COLS)]
    fcf = row_vals(ws_cf, 24, ANN_COLS)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 25, ANN_COLS)]
    x = np.arange(len(ANN_YEARS))
    w = 0.28

    fig, ax1 = plt.subplots(figsize=(8.4, 4.6))
    fig.suptitle("Cash Generation Engine: CFO, CapEx & Levered FCF (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY)
    ax1.bar(x - w, cfo, width=w, label="Operating Cash Flow ($M)", color=NAVY)
    ax1.bar(x, fcf, width=w, label="Levered Free Cash Flow ($M)", color=TEAL)
    ax1.bar(x + w, capex, width=w, label="Capital Expenditures ($M)", color=GOLD)
    for xi, fv in zip(x, fcf):
        ax1.text(xi, fv + 110, f"${fv:,.0f}", ha="center", fontsize=7.0, fontweight="bold", color=TEAL)
    ax1.axvline(3.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax1.set_ylim(0, 6600)
    ax1.set_ylabel("USD Millions ($M)", fontsize=9, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YEARS, fontsize=8.5)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, fcf_m, color=CORAL, marker="o", linewidth=2.0, label="Levered FCF Margin (%)")
    ax2.set_ylim(5, 24)
    ax2.set_ylabel("Levered FCF Margin (%)", fontsize=9, fontweight="bold", color=CORAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", ncol=2, fontsize=7.8, frameon=True, facecolor="white")

    save_chart(fig, "chart_11_fcf_and_conversion.png",
               "Operating Cash Flow, Capital Expenditures & Levered FCF Margin (FY2022A–FY2030E)",
               "CL FY2023/FY2025 10-Ks; FY2026E–FY2030E Base Case [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 12: Capital Return Machine (Dividends + Buybacks vs. FCF)
# ---------------------------------------------------------------------------
def make_chart_12():
    divs = [-(ws_cf.cell(28, c).value + ws_cf.cell(29, c).value) for c in ANN_COLS]
    buyb = [-ws_cf.cell(30, c).value for c in ANN_COLS]
    fcf = row_vals(ws_cf, 24, ANN_COLS)
    x = np.arange(len(ANN_YEARS))

    fig, ax = plt.subplots(figsize=(8.3, 4.6))
    fig.suptitle("Capital Return Machine: Dividends (63-Yr Streak) & Share Repurchases vs. FCF", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.bar(x, divs, width=0.55, label="Total Dividends Paid (incl. NCI, $M)", color=NAVY)
    ax.bar(x, buyb, width=0.55, bottom=divs, label="Share Repurchases ($M)", color=LIGHT_BLUE)
    ax.plot(x, fcf, color=CORAL, marker="D", linewidth=2.2, markersize=6, label="Levered Free Cash Flow ($M)")
    for xi, d, b in zip(x, divs, buyb):
        ax.text(xi, d+b+80, f"${d+b:,.0f}M", ha="center", fontsize=7.4, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=8.5)
    ax.set_ylim(0, 5600)
    ax.set_ylabel("USD Millions ($M)", fontsize=9, fontweight="bold")
    ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_12_capital_return_machine.png",
               "Shareholder Capital Returns (Dividends & Share Repurchases) vs. FCF (FY2022A–FY2030E)",
               "CL FY2023/FY2025 10-Ks; FY2026E–FY2030E Base Case [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 13: Working Capital Cycle (DSO, DIO, DPO & Cash Conversion Cycle)
# ---------------------------------------------------------------------------
def make_chart_13():
    dso = row_vals(ws_bs, 39, ANN_COLS)
    dio = row_vals(ws_bs, 40, ANN_COLS)
    dpo = row_vals(ws_bs, 41, ANN_COLS)
    ccc = row_vals(ws_bs, 42, ANN_COLS)
    x = np.arange(len(ANN_YEARS))

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    fig.suptitle("Working Capital Discipline: DSO, DIO, DPO & Cash Conversion Cycle (Days)", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.plot(x, dpo, color=TEAL, marker="s", linewidth=2.1, label="DPO (Payables Days)")
    ax.plot(x, dio, color=GOLD, marker="^", linewidth=2.1, label="DIO (Inventory Days)")
    ax.plot(x, dso, color=LIGHT_BLUE, marker="o", linewidth=2.0, label="DSO (Receivables Days)")
    ax.plot(x, ccc, color=NAVY, marker="D", linewidth=2.4, label="Cash Conversion Cycle (DSO + DIO - DPO)")
    for xi in [0, 3, 8]:
        ax.text(xi, ccc[xi] + 3.0, f"{ccc[xi]:.1f}d", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=8.5)
    ax.set_ylim(10, 115)
    ax.set_ylabel("Days", fontsize=9, fontweight="bold")
    ax.legend(loc="upper right", ncol=2, fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_13_working_capital_cycle.png",
               "Working Capital Cycle: DSO, DIO, DPO & Cash Conversion Cycle (FY2022A–FY2030E)",
               "CL FY2023/FY2025 10-Ks; FY2026E–FY2030E Base Case [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 14: Debt Maturity Schedule & Net Leverage Profile
# ---------------------------------------------------------------------------
def make_chart_14():
    mat_yrs = ["2026", "2027", "2028", "2029", "2030", "Thereafter\n(2031-2078)"]
    mat_amt = [1115, 523, 615, 591, 500, 4495]  # Exact FY2025 10-K Note 6 ($M)
    nd_eb = row_vals(ws_bs, 45, ANN_COLS)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.4))
    fig.suptitle("Balance Sheet Strength: Debt Maturity Wall & Net Leverage Trajectory", fontsize=12, fontweight="bold", color=NAVY)

    bars = ax1.bar(mat_yrs, mat_amt, color=[CORAL, NAVY, NAVY, NAVY, NAVY, TEAL], width=0.58)
    for b, v in zip(bars, mat_amt):
        ax1.text(b.get_x()+b.get_width()/2, v+90, f"${v:,}M", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.set_title("Scheduled LT Debt Maturities (FY25 10-K Note 6)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("USD Millions ($M)", fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, 5200)
    ax1.tick_params(axis="x", labelsize=8)

    x = np.arange(len(ANN_YEARS))
    ax2.plot(x, nd_eb, color=NAVY, marker="o", linewidth=2.2, label="Net Debt / GAAP EBITDA (x)")
    for xi in [0, 3, 4, 8]:
        ax2.text(xi, nd_eb[xi]+0.10, f"{nd_eb[xi]:.2f}x", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.axvline(3.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax2.set_title("Net Debt / GAAP EBITDA Trajectory (FY22A–FY30E)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ANN_YEARS, fontsize=7.5, rotation=30)
    ax2.set_ylim(0, 3.0)
    ax2.set_ylabel("Leverage (x)", fontsize=8.5, fontweight="bold")

    save_chart(fig, "chart_14_debt_maturity_and_leverage.png",
               "Scheduled Long-Term Debt Maturities & Net Debt/EBITDA Trajectory",
               "CL FY2025 Form 10-K Note 6 ($7,839M excl. CP); Base Case model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 15: Bear / Base / Bull Scenario Comparison
# ---------------------------------------------------------------------------
def make_chart_15():
    cases = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    revs30 = [summary[k]["is_summary"]["FY30E"]["rev"]/1000.0 for k in ["bear", "base", "bull"]]
    eps30 = [summary[k]["is_summary"]["FY30E"]["dil_eps"] for k in ["bear", "base", "bull"]]
    tgts = [summary[k]["target_raw"] for k in ["bear", "base", "bull"]]
    cols = [CORAL, NAVY, TEAL]

    fig, axes = plt.subplots(1, 3, figsize=(9.2, 4.3))
    fig.suptitle("Scenario Analysis: Bear vs. Base vs. Bull Outcomes [ASSUMPTION]", fontsize=12, fontweight="bold", color=NAVY)

    for ax, vals, title, fmt, ylim in [
        (axes[0], revs30, "FY2030E Net Sales ($B)", lambda v: f"${v:.1f}B", (0, 33)),
        (axes[1], eps30, "FY2030E GAAP Diluted EPS ($)", lambda v: f"${v:.2f}", (0, 8.2)),
        (axes[2], tgts, "Blended Implied Price ($/sh)", lambda v: f"${v:.2f}", (0, 158)),
    ]:
        bars = ax.bar(cases, vals, color=cols, width=0.52)
        for b, v in zip(bars, vals):
            ax.text(b.get_x()+b.get_width()/2, v + ylim[1]*0.03, fmt(v), ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
        if "Price" in title:
            ax.axhline(99.76, color="black", linestyle="--", linewidth=1.2, label="Current: $99.76")
            ax.legend(loc="upper left", fontsize=7.5)
        ax.set_title(title, fontsize=9.5, fontweight="bold", color=NAVY)
        ax.set_ylim(*ylim)
        ax.tick_params(axis="x", labelsize=8)

    save_chart(fig, "chart_15_scenarios_comparison.png",
               "Bear / Base / Bull Scenario Comparison (FY30E Sales, EPS & Implied Share Price)",
               "CL Financial Model Scenarios tab (dynamic Case switch 1/2/3) [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 16: DCF Enterprise-to-Equity Value Waterfall Bridge
# ---------------------------------------------------------------------------
def make_chart_16():
    pv_ufcf = ws_dcf["C39"].value / 1000.0
    pv_tv = ws_dcf["C41"].value / 1000.0
    ev = ws_dcf["C42"].value / 1000.0
    debt = -ws_dcf["C14"].value / 1000.0
    nci = -ws_dcf["C16"].value / 1000.0
    cash = ws_dcf["C17"].value / 1000.0
    eq = ws_dcf["C49"].value / 1000.0

    labels = ["PV of Explicit\nUFCFs (FY26-30E)", "PV of Terminal\nValue (t=5.0)", "Implied\nEnterprise Value",
              "Less: Gross\nDebt", "Less: Book\nNCI*", "Plus: Cash &\nMkt. Sec.", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, ev, debt, nci, cash, eq]
    bottoms = [0, pv_ufcf, 0, ev + debt, ev + debt + nci, ev + debt + nci, 0]
    heights = [pv_ufcf, pv_tv, ev, -debt, -nci, cash, eq]
    colors = [LIGHT_BLUE, BLUE, NAVY, CORAL, CORAL, TEAL, GREEN]

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    fig.suptitle("Base Case Perpetuity DCF: Enterprise-to-Equity Value Bridge ($103.18 / Share)", fontsize=11.5, fontweight="bold", color=NAVY)
    x = np.arange(len(labels))
    for i in range(len(labels)):
        ax.bar(x[i], heights[i], bottom=bottoms[i], width=0.58, color=colors[i], edgecolor="white")
        y_top = bottoms[i] + heights[i]
        lbl_str = f"${vals[i]:+,.1f}B" if i in (3, 4, 5) else f"${vals[i]:,.1f}B"
        ax.text(x[i], y_top + 1.8, lbl_str, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY if i != 3 else CORAL)
    ax.text(6, eq - 7.5, "$103.18/sh\n(800.2M sh)", ha="center", fontsize=8.2, fontweight="bold", color="white")
    ax.text(4.0, 22, "*Note: Book NCI ($0.4B).\nCL India 49% mkt val ~$2.6B\n(-$2.75/sh incremental)",
            fontsize=7.6, color=SLATE, bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFF8E7", edgecolor=GOLD))
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=7.8)
    ax.set_ylim(0, 104)
    ax.set_ylabel("USD Billions ($B)", fontsize=9, fontweight="bold")

    save_chart(fig, "chart_16_dcf_value_bridge_waterfall.png",
               "Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($B)",
               "CL Financial Model DCF tab (7.38% WACC, 2.75% g, EOY t=5.0) [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
# ---------------------------------------------------------------------------
def make_chart_28():
    grid = np.array(summary["base"]["sens_grid"], dtype=float)
    w_lbls = [f"{w:.2f}%" for w in summary["base"]["sens_w_axes"]]
    g_lbls = [f"{g:.2f}%" for g in summary["base"]["sens_g_axes"]]

    fig, ax = plt.subplots(figsize=(7.6, 5.0))
    fig.suptitle("DCF Implied Share Price Sensitivity: WACC vs. Terminal Growth Rate (g)", fontsize=12, fontweight="bold", color=NAVY)
    sns.heatmap(grid, annot=True, fmt=".2f", cmap="RdYlGn", center=99.76,
                xticklabels=g_lbls, yticklabels=w_lbls, linewidths=1.0, linecolor="white",
                cbar_kws={"label": "Implied Share Price ($)"}, ax=ax, annot_kws={"size": 9.5, "weight": "bold"})
    # Prefix '$' to annotations cleanly
    for t in ax.texts:
        t.set_text("$" + t.get_text())
    # Highlight center cell (2,2) with thick navy rectangle
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g) — Base = 2.75%", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC) — Base = 7.38%", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_title("Center Cell [$103.18] = Base Perpetuity DCF | Color Centered on Current Price ($99.76)", fontsize=8.8, color=SLATE, pad=8)

    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
               "DCF 5×5 Sensitivity Heatmap: Implied Share Price (WACC × Terminal g)",
               "CL Financial Model DCF tab live SUMPRODUCT sensitivity grid [ASSUMPTION]")


# ---------------------------------------------------------------------------
# CHART 30: Peer Gross Margin vs. EV/LTM EBITDA Scatter
# ---------------------------------------------------------------------------
def make_chart_30():
    pts = []
    for r in range(6, 13):  # PG, UL, CHD, CLX, EL, GIS, FRPT (exclude KMB NM)
        tkr = ws_comps.cell(r, 2).value
        gm = ws_comps.cell(r, 8).value * 100
        mult = ws_comps.cell(r, 12).value
        pts.append((tkr, gm, mult, False))
    pts.append(("CL (Subject)", ws_comps.cell(21, 8).value * 100, ws_comps.cell(21, 12).value, True))

    fig, ax = plt.subplots(figsize=(8.0, 4.7))
    fig.suptitle("HPC & Pet Nutrition Peers: Gross Margin (%) vs. EV / LTM EBITDA (x)", fontsize=12, fontweight="bold", color=NAVY)
    for tkr, gm, mult, is_cl in pts:
        ax.scatter(gm, mult, s=180 if is_cl else 95, color=CORAL if is_cl else NAVY,
                   edgecolor="white", linewidth=1.2, zorder=5 if is_cl else 4)
        dx, dy = (1.2, 0.35) if tkr != "FRPT" else (1.2, -0.7)
        ax.text(gm + dx, mult + dy, f"{tkr} ({mult:.1f}x)", fontsize=8.5,
                fontweight="bold" if is_cl else "normal", color=CORAL if is_cl else NAVY)
    ax.axvline(44.2, color=SLATE, linestyle=":", linewidth=1.0, label="Peer Median Gross Margin (44.2%)")
    ax.axhline(16.0, color=TEAL, linestyle="--", linewidth=1.1, label="Peer Median EV/EBITDA (16.0x)")
    ax.set_xlabel("LTM Gross Margin (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(30, 84)
    ax.set_ylim(7, 23)
    ax.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white")

    save_chart(fig, "chart_30_peer_margin_vs_multiple_scatter.png",
               "Peer Benchmarking: Gross Margin (%) vs. EV / LTM EBITDA (x)",
               "Yahoo Finance (2026-11-27); CL Base Business LTM EBITDA ($5,064M)")


# ---------------------------------------------------------------------------
# CHART 31: Peer Multiples Comparison (EV/LTM EBITDA & NTM P/E)
# ---------------------------------------------------------------------------
def make_chart_31():
    ev_data = []
    pe_data = []
    for r in list(range(6, 14)) + [21]:
        tkr = ws_comps.cell(r, 2).value
        ev_m = ws_comps.cell(r, 12).value
        pe_m = ws_comps.cell(r, 13).value
        if isinstance(ev_m, (int, float)):
            ev_data.append((tkr, float(ev_m)))
        if isinstance(pe_m, (int, float)):
            pe_data.append((tkr, float(pe_m)))
    ev_data.sort(key=lambda z: z[1], reverse=True)
    pe_data.sort(key=lambda z: z[1], reverse=True)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
    fig.suptitle("Relative Valuation Multiples: Colgate-Palmolive vs. Global Peers", fontsize=12, fontweight="bold", color=NAVY)

    for ax, dat, med, title in [
        (ax1, ev_data, ws_comps["L17"].value, "EV / LTM EBITDA (x)"),
        (ax2, pe_data, ws_comps["M17"].value, "NTM P/E Ratio (x)"),
    ]:
        tkrs = [z[0] for z in dat]
        vals = [z[1] for z in dat]
        cols = [CORAL if t == "CL" else NAVY for t in tkrs]
        bars = ax.bar(tkrs, vals, color=cols, width=0.58)
        ax.axhline(med, color=TEAL, linestyle="--", linewidth=1.4, label=f"Peer Median: {med:.1f}x")
        for b, v in zip(bars, vals):
            ax.text(b.get_x()+b.get_width()/2, v+0.4, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.set_title(title, fontsize=10, fontweight="bold", color=NAVY)
        ax.set_ylim(0, max(vals)*1.18)
        ax.legend(loc="upper right", fontsize=8)
        ax.tick_params(axis="x", labelsize=8.5)

    save_chart(fig, "chart_31_peer_multiples_comparison.png",
               "Peer Trading Multiples Comparison (EV / LTM EBITDA & NTM P/E)",
               "Yahoo Finance as of 2026-11-27; KMB LTM EV/EBITDA NM post-Kenvue merger")


# ---------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY): Valuation Football Field
# ---------------------------------------------------------------------------
def make_chart_32():
    methods = [
        "52-Week Trading Range\n(0% Wt. Reference)",
        "Trading Comps — Unadj.\nFY27E EV/EBITDA (0% Wt.)",
        "Trading Comps — Quality-Adj.\nBlend +10% Prem. (25% Wt.)",
        "DCF — Exit Multiple\n16.0x FY30E EBITDA (25% Wt.)",
        "DCF — Perpetuity Growth\n7.38% WACC / 2.75% g (50% Wt.)",
        "Blended 12M Valuation\n(50/25/25 Weighted)",
    ]
    rows = [19, 18, 17, 16, 15, 20]
    lows = [float(ws_val.cell(r, 3).value) for r in rows]
    bases = [float(ws_val.cell(r, 4).value) for r in rows]
    highs = [float(ws_val.cell(r, 5).value) for r in rows]
    colors = [LIGHT_GREY, PALE_BLUE, LIGHT_BLUE, TEAL, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    fig.suptitle("Colgate-Palmolive (NYSE: CL) — Valuation Football Field ($ per Share)", fontsize=12, fontweight="bold", color=NAVY)
    y = np.arange(len(methods))

    for i in range(len(methods)):
        ax.barh(y[i], highs[i] - lows[i], left=lows[i], height=0.52, color=colors[i], edgecolor=NAVY, linewidth=0.8)
        ax.scatter(bases[i], y[i], color="white", edgecolor=NAVY, s=55, zorder=5, linewidth=1.5)
        ax.text(lows[i] - 1.2, y[i], f"${lows[i]:.2f}", ha="right", va="center", fontsize=8, fontweight="bold", color=SLATE)
        ax.text(highs[i] + 1.2, y[i], f"${highs[i]:.2f}", ha="left", va="center", fontsize=8, fontweight="bold", color=SLATE)
        ax.text(bases[i], y[i] + 0.31, f"${bases[i]:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.axvline(99.76, color=CORAL, linestyle="--", linewidth=1.8, label="Current Share Price: $99.76 (2026-11-27)")
    ax.axvline(103.00, color=GREEN, linestyle="-", linewidth=2.0, label="12M Target Price: $103.00 (+3.25%, Hold)")
    ax.set_yticks(y)
    ax.set_yticklabels(methods, fontsize=8.3, fontweight="bold")
    ax.set_xlim(62, 146)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price ($ USD)", fontsize=9.5, fontweight="bold")
    ax.legend(loc="lower right", fontsize=8.3, frameon=True, facecolor="white")

    save_chart(fig, "chart_32_valuation_football_field.png",
               "Valuation Football Field Summary vs. Current Price ($99.76) & Target ($103.00)",
               "CL Financial Model Valuation Summary tab; Yahoo Finance (2026-11-27)")


def main():
    print("Generating 20 institutional 300 DPI charts for CL...")
    make_chart_01()
    make_chart_02()
    make_chart_03()
    make_chart_04()
    make_chart_05()
    make_chart_06()
    make_chart_07()
    make_chart_08()
    make_chart_09()
    make_chart_10()
    make_chart_11()
    make_chart_12()
    make_chart_13()
    make_chart_14()
    make_chart_15()
    make_chart_16()
    make_chart_28()
    make_chart_30()
    make_chart_31()
    make_chart_32()

    # Write chart_index.txt
    lines = [
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — CHART INDEX",
        "Date: 2026-11-30 | Market Close: 2026-11-27 | Total Charts: 20 (300 DPI PNG)",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 90,
        "",
    ]
    for i, (fn, ttl, src) in enumerate(chart_index, start=1):
        lines.append(f"Figure {i:02d} | {fn}")
        lines.append(f"          Title:  {ttl}")
        lines.append(f"          Source: {src}")
        lines.append("")
    lines.append("DISCLOSURE-DRIVEN OMISSIONS (No-Fabrication Rule):")
    lines.append("- Customer cohort retention / ARR charts omitted: CL is a consumer staples CPG/pet manufacturer (non-SaaS).")
    lines.append("- Pre-FY2023 recast regional breakdown omitted: CL March 17, 2026 Form 8-K recast covers FY2023-FY2025 + Q1-Q3 2025/2026.")
    lines.append("- Precedent M&A chart omitted: Assigned 0% weight given CL's $86.3B EV (takeover unlikely).")

    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Done! Generated {len(chart_index)} charts and chart_index.txt.")


if __name__ == "__main__":
    main()
