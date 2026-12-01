#!/usr/bin/env python3
"""
Mondelez International, Inc. (NASDAQ: MDLZ) — Task 4 Institutional Chart Generator
Generates 20 high-resolution (300 DPI) PNG charts + chart_index.txt directly from:
  - research/companies/MDLZ/models/MDLZ_Financial_Model_2026-11-30.xlsx (LibreOffice-cached values)
  - research/companies/MDLZ/data/model_summary.json, peer_comps.json & 5Y market/cocoa CSVs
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
import matplotlib.dates as mdates
import seaborn as sns

DATA_DIR = Path("research/companies/MDLZ/data")
MODEL_PATH = Path("research/companies/MDLZ/models/MDLZ_Financial_Model_2026-11-30.xlsx")
CHART_DIR = Path("research/companies/MDLZ/reports/charts")
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette (Navy / Royal Blue / Steel / Teal / Gold / Coral / Slate)
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#1B7A78"
GOLD = "#C59B27"
CORAL = "#C0504D"
PURPLE = "#6A4C93"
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
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]
summary = json.loads((DATA_DIR / "model_summary.json").read_text())
base = summary["base"]
bear = summary["bear"]
bull = summary["bull"]

chart_index = []

ANN_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12]
ANN_YEARS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]


def save_chart(fig, fname: str, title: str, source: str) -> None:
    fig.text(0.01, 0.01, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color="#555555", style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.96])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight")
    plt.close(fig)
    chart_index.append((fname, title, source))
    print(f"  Saved {fname}")


def get_ann(ws, row: int) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in ANN_COLS]


# =============================================================================
# CHART 01: 5-Year Stock Price & Relative Performance (MDLZ vs S&P 500, XLP, HSY)
# =============================================================================
def build_chart_01():
    mdlz = pd.read_csv(DATA_DIR / "mdlz_history_5y.csv", index_col=0, parse_dates=True)
    sp500 = pd.read_csv(DATA_DIR / "sp500_history_5y.csv", index_col=0, parse_dates=True)
    xlp = pd.read_csv(DATA_DIR / "xlp_history_5y.csv", index_col=0, parse_dates=True)
    hsy = pd.read_csv(DATA_DIR / "hsy_history_5y.csv", index_col=0, parse_dates=True)
    for df in (mdlz, sp500, xlp, hsy):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.5, 5.8), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
    ax1.plot(mdlz.index, mdlz["Close"], color=NAVY, lw=1.9, label="MDLZ Close ($)")
    ax1.axhline(69.00, color=GREEN, ls="--", lw=1.3, label="12M Target Price: $69.00 (HOLD)")
    ax1.axhline(67.77, color=CORAL, ls=":", lw=1.0, label="Current Price (2026-11-27): $67.77")
    ax1.fill_between(mdlz.index, mdlz["Close"], mdlz["Close"].min() * 0.96, color=PALE_BLUE, alpha=0.25)
    ax1.set_title("MDLZ 5-Year Share Price Performance & Relative Indexing vs. Benchmarks (2021–2026)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    ax1.annotate("$67.77\n(98.3% of 52W High)", xy=(mdlz.index[-1], 67.77), xytext=(-115, -28),
                 textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
                 bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, alpha=0.9))

    # Relative performance indexed to 100
    common = mdlz.index.intersection(sp500.index).intersection(xlp.index).intersection(hsy.index)
    m_i = mdlz.loc[common, "Close"] / mdlz.loc[common, "Close"].iloc[0] * 100
    s_i = sp500.loc[common, "Close"] / sp500.loc[common, "Close"].iloc[0] * 100
    x_i = xlp.loc[common, "Close"] / xlp.loc[common, "Close"].iloc[0] * 100
    h_i = hsy.loc[common, "Close"] / hsy.loc[common, "Close"].iloc[0] * 100
    ax2.plot(common, m_i, color=NAVY, lw=1.8, label=f"MDLZ ({m_i.iloc[-1]:.0f})")
    ax2.plot(common, s_i, color=SLATE, lw=1.3, ls="--", label=f"S&P 500 ({s_i.iloc[-1]:.0f})")
    ax2.plot(common, x_i, color=TEAL, lw=1.3, label=f"XLP Staples ({x_i.iloc[-1]:.0f})")
    ax2.plot(common, h_i, color=GOLD, lw=1.3, label=f"HSY ({h_i.iloc[-1]:.0f})")
    ax2.set_ylabel("Indexed (Base=100)", fontsize=9, fontweight="bold")
    ax2.legend(loc="upper left", ncol=4, fontsize=8, frameon=True, facecolor="white")
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))

    save_chart(fig, "chart_01_stock_price_performance.png",
               "MDLZ 5-Year Share Price Performance & Relative Benchmarks",
               "Yahoo Finance (2021-11-29 to 2026-11-27); Internal Valuation Model")


# =============================================================================
# CHART 02: Consolidated Net Revenues & YoY Growth (FY22A–FY30E)
# =============================================================================
def build_chart_02():
    revs = [v / 1000.0 for v in get_ann(ws_is, 6)]
    gr = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    x = np.arange(len(ANN_YEARS))
    colors = [NAVY] * 4 + [LIGHT_BLUE] * 5

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    bars = ax1.bar(x, revs, width=0.58, color=colors, edgecolor="white", zorder=3)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.1, zorder=4)
    ax1.text(3.58, max(revs) * 1.07, "Forecast [ASSUMPTION] →", fontsize=8.5, fontweight="bold", color=SLATE)
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.6, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(CORAL)
    gx = x[1:]
    gv = gr[1:]
    ax2.plot(gx, gv, color=CORAL, marker="o", lw=2.0, markersize=5.5, label="YoY Growth (%)", zorder=5)
    for xi, vi in zip(gx, gv):
        ax2.text(xi, vi + 0.7, f"{vi:+.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=CORAL)
    ax2.set_ylim(-2, 20)
    ax2.set_ylabel("YoY Reported Growth (%)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Mondelēz Consolidated Net Revenues & YoY Growth Trajectory (FY2022A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)

    save_chart(fig, "chart_02_revenue_and_growth.png",
               "Consolidated Net Revenues & YoY Growth (FY22A–FY30E)",
               "SEC FY24/FY25 10-Ks, Q3 2026 10-Q; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 03 (CORE PRIORITY): Revenue by Product Category — Stacked Area
# =============================================================================
def build_chart_03():
    cats = [
        ("Biscuits & Baked Snacks", 26, NAVY),
        ("Chocolate", 27, BLUE),
        ("Gum & Candy", 28, TEAL),
        ("Meals (fka Cheese & Grocery)", 30, GOLD),
        ("Beverages", 29, LIGHT_GREY),
    ]
    x = np.arange(len(ANN_YEARS))
    series = [np.array(get_ann(ws_rev, r)) / 1000.0 for _, r, _ in cats]
    labels = [c[0] for c in cats]
    cols = [c[2] for c in cats]

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    ax.stackplot(x, series, labels=labels, colors=cols, alpha=0.92, edgecolor="white", linewidth=0.6)
    ax.axvline(3.5, color="#222222", ls="--", lw=1.2)
    ax.text(3.6, 48.2, "Forecast [ASSUMPTION] →", fontsize=8.5, fontweight="bold", color="#222222")
    totals = np.sum(series, axis=0)
    for xi, tot in zip(x, totals):
        ax.text(xi, tot + 0.8, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax.set_ylim(0, 53)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Net Revenues by Product Category — 91%+ Core Snacking Pure-Play (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=3, fontsize=8.5, frameon=True, facecolor="white")

    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
               "Revenue by Product Category (Stacked Area, FY22A–FY30E)",
               "SEC FY24/FY25 10-K Note 18, Q3 26 10-Q Note 15; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar + Int'l % Line
# =============================================================================
def build_chart_04():
    geos = [
        ("Europe", 6, NAVY),
        ("North America", 8, BLUE),
        ("AMEA", 10, TEAL),
        ("Latin America", 12, GOLD),
    ]
    x = np.arange(len(ANN_YEARS))
    data = [np.array(get_ann(ws_rev, r)) / 1000.0 for _, r, _ in geos]
    intl_pct = [(1.0 - data[1][i] / sum(d[i] for d in data)) * 100 for i in range(len(ANN_YEARS))]

    fig, ax1 = plt.subplots(figsize=(9.5, 5.0))
    bottom = np.zeros(len(ANN_YEARS))
    for (lbl, _, col), arr in zip(geos, data):
        ax1.bar(x, arr, bottom=bottom, width=0.58, color=col, label=lbl, edgecolor="white", linewidth=0.5, zorder=3)
        bottom += arr
    for xi, tot in zip(x, bottom):
        ax1.text(xi, tot + 0.7, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.1, zorder=4)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 54)
    ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(CORAL)
    ax2.plot(x, intl_pct, color=CORAL, marker="D", lw=2.0, markersize=5, label="International Share (Ex-NA %)", zorder=5)
    for xi, vp in zip(x, intl_pct):
        ax2.text(xi, vp + 0.9, f"{vp:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=CORAL)
    ax2.set_ylim(55, 85)
    ax2.set_ylabel("International Share (%)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=3, fontsize=8.3, frameon=True, facecolor="white")
    ax1.set_title("Net Revenues by Geographic Segment & International Revenue Share (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)

    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png",
               "Revenue by Geographic Segment (Stacked Bar, FY22A–FY30E)",
               "SEC FY24/FY25 10-K Note 18, Q3 26 10-Q Note 15; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 05 (SIGNATURE MDLZ): ICE Cocoa Futures (CC=F) vs. MDLZ Gross Margin Cycle
# =============================================================================
def build_chart_05():
    cocoa = pd.read_csv(DATA_DIR / "cocoa_futures_5y.csv", index_col=0, parse_dates=True)
    cocoa.index = pd.to_datetime(cocoa.index, utc=True).tz_localize(None)

    # Annual + Q3 2026 GAAP & Adjusted Gross Margin points
    gm_dates = pd.to_datetime(["2022-07-01", "2023-07-01", "2024-07-01", "2025-07-01", "2026-09-30"])
    gaap_gm = [35.9, 38.2, 39.1, 28.4, 39.4]   # Q3 2026 GAAP GM 39.4% (incl +$543M MTM gain)
    adj_gm = [36.5, 38.0, 37.8, 31.8, 34.2]    # Q3 2026 Adj GM 34.2% (+380 bps YoY!)

    fig, ax1 = plt.subplots(figsize=(9.5, 4.9))
    ax1.fill_between(cocoa.index, cocoa["Close"], color=GOLD, alpha=0.22)
    ax1.plot(cocoa.index, cocoa["Close"], color=GOLD, lw=1.7, label="ICE Cocoa Futures (CC=F, $/MT)")
    peak_idx = cocoa["Close"].idxmax()
    peak_val = cocoa["Close"].max()
    ax1.annotate(f"Peak Cocoa Shock\n${peak_val:,.0f}/MT ({peak_idx.strftime('%b %Y')})",
                 xy=(peak_idx, peak_val), xytext=(28, -4), textcoords="offset points",
                 fontsize=8.2, fontweight="bold", color="#8A6800",
                 arrowprops=dict(arrowstyle="->", color="#8A6800", lw=1.1),
                 bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=GOLD, alpha=0.95))
    ax1.annotate(f"Nov 2026: ${cocoa['Close'].iloc[-1]:,.0f}/MT\n(~57% Below Peak)",
                 xy=(cocoa.index[-1], cocoa["Close"].iloc[-1]), xytext=(-140, -68), textcoords="offset points",
                 fontsize=8.2, fontweight="bold", color=GREEN,
                 arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.1),
                 bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=GREEN, alpha=0.95))
    ax1.set_ylabel("ICE Cocoa Futures ($ / Metric Ton)", fontsize=9.5, fontweight="bold", color="#8A6800")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, peak_val * 1.24)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(NAVY)
    ax2.plot(gm_dates, gaap_gm, color=NAVY, marker="s", lw=2.1, markersize=6.5, label="MDLZ GAAP Gross Margin (%)")
    ax2.plot(gm_dates, adj_gm, color=CORAL, marker="o", lw=2.0, ls="--", markersize=6.0, label="MDLZ Adjusted Gross Margin (%)")
    for dt, gv, av in zip(gm_dates, gaap_gm, adj_gm):
        ax2.text(dt, gv + 0.8, f"{gv:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax2.text(dt, av - 1.6, f"{av:.1f}%", ha="center", fontsize=8, fontweight="bold", color=CORAL)
    ax2.set_ylim(22, 44)
    ax2.set_ylabel("MDLZ Gross Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    ax1.set_title("The Cocoa Cost Cycle: ICE Cocoa Futures (CC=F) vs. MDLZ GAAP & Adjusted Gross Margin", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)

    save_chart(fig, "chart_05_cocoa_futures_vs_gross_margin.png",
               "ICE Cocoa Futures vs. MDLZ GAAP & Adjusted Gross Margin Cycle",
               "Yahoo Finance (CC=F through 2026-11-27); SEC FY22-FY25 10-Ks & Q3 2026 ER")


# =============================================================================
# CHART 06: Organic Net Revenue Inflection — Vol/Mix vs. Pricing (FY25 vs Q3 26)
# =============================================================================
def build_chart_06():
    cats = ["FY2025\nConsol.", "9M 2026\nConsol.", "Q3 2026\nConsol.", "Q3 26\nEurope", "Q3 26\nN. America", "Q3 26\nAMEA", "Q3 26\nLatAm"]
    volmix = [-3.7, 0.6, 1.8, 1.6, 0.0, 5.5, 0.8]
    pricing = [8.0, 1.8, 0.3, -3.7, 1.6, 2.2, 6.1]
    org = [4.3, 2.4, 2.1, -2.1, 1.6, 7.7, 6.9]
    x = np.arange(len(cats))
    w = 0.34

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    b1 = ax.bar(x - w / 2, volmix, w, color=TEAL, label="Volume / Mix (pp)", zorder=3)
    b2 = ax.bar(x + w / 2, pricing, w, color=BLUE, label="Pricing (pp)", zorder=3)
    ax.plot(x, org, color=CORAL, marker="D", lw=2.0, markersize=6, label="Total Organic Growth (%)", zorder=5)
    ax.axhline(0, color="#333333", lw=1.0)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.text(2.6, 9.2, "Q3 2026 Regional Breakdown →", fontsize=8.5, fontweight="bold", color=SLATE)
    for xi, vv, pv, ov in zip(x, volmix, pricing, org):
        ax.text(xi - w / 2, vv + (0.25 if vv >= 0 else -0.65), f"{vv:+.1f}", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
        ax.text(xi + w / 2, pv + (0.25 if pv >= 0 else -0.65), f"{pv:+.1f}", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(cats, fontsize=8.8, fontweight="bold")
    ax.set_ylim(-5.5, 10.5)
    ax.set_ylabel("Percentage Points / YoY %", fontsize=9.5, fontweight="bold")
    ax.set_title("Organic Revenue Inflection: +550 bps Volume/Mix Turnaround from FY2025 to Q3 FY2026", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")

    save_chart(fig, "chart_06_organic_volmix_vs_pricing.png",
               "Organic Net Revenue: Vol/Mix vs. Pricing Decomposition",
               "SEC FY2025 Form 10-K MD&A & Q3 FY2026 Form 8-K Earnings Release (2026-10-29)")


# =============================================================================
# CHART 07: Q3 FY2026 Segment Adjusted OI Growth & Margin Inflection
# =============================================================================
def build_chart_07():
    segs = ["Europe", "AMEA", "Latin America", "North America", "Consolidated"]
    q3_26_m = [12.9, 15.2, 14.1, 18.0, 13.9]
    q3_25_m = [8.2, 12.3, 12.2, 19.5, 12.0]
    yoy_oi = [53.0, 33.3, 29.8, -6.4, 18.2]
    x = np.arange(len(segs))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.5))
    w = 0.35
    ax1.bar(x - w / 2, q3_25_m, w, color=LIGHT_GREY, label="Q3 2025 Adj. OI Margin", zorder=3)
    ax1.bar(x + w / 2, q3_26_m, w, color=NAVY, label="Q3 2026 Adj. OI Margin", zorder=3)
    for xi, v5, v6 in zip(x, q3_25_m, q3_26_m):
        ax1.text(xi + w / 2, v6 + 0.4, f"{v6:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(segs, fontsize=8.5, fontweight="bold", rotation=12)
    ax1.set_ylim(0, 23)
    ax1.set_ylabel("Adjusted OI Margin (%)", fontsize=9, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Q3 2026 vs. Q3 2025 Adj. OI Margin", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=8)

    bar_cols = [GREEN if v >= 0 else CORAL for v in yoy_oi]
    bars = ax2.bar(x, yoy_oi, width=0.52, color=bar_cols, zorder=3)
    ax2.axhline(0, color="#333333", lw=1.0)
    for b, v in zip(bars, yoy_oi):
        ax2.text(b.get_x() + b.get_width() / 2, v + (1.8 if v >= 0 else -4.2), f"{v:+.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=GREEN if v >= 0 else CORAL)
    ax2.set_xticks(x)
    ax2.set_xticklabels(segs, fontsize=8.5, fontweight="bold", rotation=12)
    ax2.set_ylim(-15, 65)
    ax2.set_ylabel("YoY Reported Adj. OI Growth (%)", fontsize=9, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Q3 2026 Adj. Operating Income Growth", fontsize=10.5, fontweight="bold", color=NAVY)

    fig.suptitle("Q3 FY2026 Regional Inflection: Europe & EM Rebound Offsets North America Pressure", fontsize=12, fontweight="bold", color=NAVY, y=0.99)
    save_chart(fig, "chart_07_segment_operating_margins.png",
               "Q3 FY2026 Segment Adjusted OI Margin & YoY Growth Inflection",
               "Q3 FY2026 Form 8-K Earnings Release Non-GAAP Reconciliation (2026-10-29)")


# =============================================================================
# CHART 08: GAAP EBIT vs. Adjusted OI & MTM Derivative Swings (FY22A–FY28E)
# =============================================================================
def build_chart_08():
    yrs = ANN_YEARS[:7]  # FY22A..FY28E
    cols = ANN_COLS[:7]
    gaap_ebit = [float(ws_is.cell(16, c).value) / 1000.0 for c in cols]
    adj_oi = [float(ws_is.cell(42, c).value) / 1000.0 for c in cols]
    mtm = [float(ws_is.cell(41, c).value) / 1000.0 for c in cols]
    x = np.arange(len(yrs))
    w = 0.28

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.bar(x - w, gaap_ebit, w, color=NAVY, label="GAAP Operating Income ($B)", zorder=3)
    ax.bar(x, adj_oi, w, color=TEAL, label="Adjusted Operating Income ($B)", zorder=3)
    mtm_cols = [GREEN if v >= 0 else CORAL for v in mtm]
    ax.bar(x + w, mtm, w, color=mtm_cols, label="MTM Commodity/FX Derivative G/(L) ($B)", zorder=3)
    ax.axhline(0, color="#333333", lw=1.0)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for xi, g, a, m in zip(x, gaap_ebit, adj_oi, mtm):
        ax.text(xi - w, g + 0.15, f"${g:.1f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
        ax.text(xi, a + 0.15, f"${a:.1f}", ha="center", fontsize=7.5, fontweight="bold", color=TEAL)
        if abs(m) > 0.05:
            ax.text(xi + w, m + (0.15 if m > 0 else -0.35), f"{m:+.2f}", ha="center", fontsize=7.5, fontweight="bold", color=GREEN if m >= 0 else CORAL)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9, fontweight="bold")
    ax.set_ylim(-2.0, 8.5)
    ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax.set_title("GAAP vs. Adjusted Operating Income & Mark-to-Market Commodity Derivative Swings", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")

    save_chart(fig, "chart_08_gaap_vs_adjusted_ebit_bridge.png",
               "GAAP vs. Adjusted EBIT & MTM Derivative Swings (FY22A–FY28E)",
               "SEC FY24/FY25 10-Ks, Q3 2026 ER; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 09: Profitability Margins Trajectory (Gross, EBITDA, EBIT — FY22A–FY30E)
# =============================================================================
def build_chart_09():
    gm = [v * 100 for v in get_ann(ws_is, 10)]
    ebitda_m = [v * 100 for v in get_ann(ws_is, 39)]
    ebit_m = [v * 100 for v in get_ann(ws_is, 17)]
    x = np.arange(len(ANN_YEARS))

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
    ax.plot(x, ebitda_m, color=TEAL, marker="s", lw=2.0, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, ebit_m, color=CORAL, marker="^", lw=2.0, label="GAAP EBIT Margin (%)")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.1)
    ax.text(3.6, 41.0, "Post-Cocoa Recovery Forecast [ASSUMPTION] →", fontsize=8.5, fontweight="bold", color=SLATE)
    for xi, g, eb, e in zip(x, gm, ebitda_m, ebit_m):
        ax.text(xi, g + 0.9, f"{g:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xi, eb + 0.8, f"{eb:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
        ax.text(xi, e - 1.9, f"{e:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=CORAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax.set_ylim(5, 44)
    ax.set_ylabel("Margin (% of Net Revenues)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Profitability Margin Recovery: GAAP Gross, EBITDA & EBIT Margins (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")

    save_chart(fig, "chart_09_profitability_margins_trajectory.png",
               "Gross, EBITDA & EBIT Margin Recovery Trajectory (FY22A–FY30E)",
               "SEC FY24/FY25 10-Ks; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 10: GAAP vs. Adjusted Diluted EPS Trajectory (FY22A–FY30E)
# =============================================================================
def build_chart_10():
    geps = get_ann(ws_is, 33)
    aeps = get_ann(ws_is, 44)
    x = np.arange(len(ANN_YEARS))
    w = 0.36

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.bar(x - w / 2, geps, w, color=NAVY, label="GAAP Diluted EPS ($/sh)", zorder=3)
    ax.bar(x + w / 2, aeps, w, color=TEAL, label="Adjusted Diluted EPS ($/sh)", zorder=3)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.1)
    for xi, g, a in zip(x, geps, aeps):
        ax.text(xi - w / 2, g + 0.08, f"${g:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(xi + w / 2, a + 0.08, f"${a:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax.set_ylim(0, 5.8)
    ax.set_ylabel("Diluted EPS ($/share)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax.set_title("GAAP vs. Adjusted Diluted EPS Trajectory — Post-Cocoa Earnings Recovery (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")

    save_chart(fig, "chart_10_eps_gaap_vs_adjusted.png",
               "GAAP vs. Adjusted Diluted EPS Trajectory (FY22A–FY30E)",
               "SEC FY24/FY25 10-Ks, Q3 2026 ER Guidance; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 11: Cash Flow Generation & Free Cash Flow Margin (FY22A–FY30E)
# =============================================================================
def build_chart_11():
    cfo = [v / 1000.0 for v in get_ann(ws_cf, 16)]
    capex = [-v / 1000.0 for v in get_ann(ws_cf, 18)]
    fcf = [v / 1000.0 for v in get_ann(ws_cf, 22)]
    fcf_m = [v * 100 for v in get_ann(ws_cf, 23)]
    x = np.arange(len(ANN_YEARS))
    w = 0.27

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    ax1.bar(x - w, cfo, w, color=NAVY, label="Operating Cash Flow ($B)", zorder=3)
    ax1.bar(x, fcf, w, color=TEAL, label="Levered Free Cash Flow ($B)", zorder=3)
    ax1.bar(x + w, capex, w, color=LIGHT_GREY, label="Capital Expenditures ($B)", zorder=3)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.1)
    for xi, fv in zip(x, fcf):
        ax1.text(xi, fv + 0.15, f"${fv:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 9.0)
    ax1.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(CORAL)
    ax2.plot(x, fcf_m, color=CORAL, marker="o", lw=2.0, label="FCF Margin (%)", zorder=5)
    for xi, fm in zip(x, fcf_m):
        ax2.text(xi, fm + 0.55, f"{fm:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=CORAL)
    ax2.set_ylim(0, 18)
    ax2.set_ylabel("FCF Margin (% of Revenue)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=8.3, frameon=True, facecolor="white")
    ax1.set_title("Cash Flow Resilience & Free Cash Flow Expansion (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)

    save_chart(fig, "chart_11_fcf_and_conversion.png",
               "CFO, CapEx, Levered FCF & FCF Margin (FY22A–FY30E)",
               "SEC FY24/FY25 10-Ks, Q3 2026 ER Guidance (~$3.0B FY26E); Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 12: Capital Allocation — Dividends, Buybacks & CapEx (FY22A–FY30E)
# =============================================================================
def build_chart_12():
    divs = [-v / 1000.0 for v in get_ann(ws_cf, 27)]
    buybacks = [-v / 1000.0 for v in get_ann(ws_cf, 26)]
    capex = [-v / 1000.0 for v in get_ann(ws_cf, 18)]
    x = np.arange(len(ANN_YEARS))

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.bar(x, divs, width=0.56, color=NAVY, label="Cash Dividends Paid ($B)", zorder=3)
    ax.bar(x, buybacks, bottom=divs, width=0.56, color=TEAL, label="Share Repurchases ($B)", zorder=3)
    b2 = np.array(divs) + np.array(buybacks)
    ax.bar(x, capex, bottom=b2, width=0.56, color=PALE_BLUE, label="Capital Expenditures ($B)", zorder=3)
    totals = b2 + np.array(capex)
    for xi, tot, sh_ret in zip(x, totals, b2):
        ax.text(xi, tot + 0.15, f"${tot:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(xi, sh_ret / 2, f"${sh_ret:.1f}B\nRet.", ha="center", va="center", fontsize=7.2, color="white", fontweight="bold")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax.set_ylim(0, 8.8)
    ax.set_ylabel("Capital Deployed ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax.set_title("Capital Allocation Framework: Shareholder Returns & Reinvestment (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")

    save_chart(fig, "chart_12_capital_allocation_returns.png",
               "Capital Allocation: Dividends, Share Buybacks & CapEx (FY22A–FY30E)",
               "SEC FY24/FY25 10-Ks; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 13: Dividend Per Share Growth & FCF Payout Coverage (FY22A–FY30E)
# =============================================================================
def build_chart_13():
    dps = get_ann(ws_is, 34)
    divs = [-v for v in get_ann(ws_cf, 27)]
    fcf = get_ann(ws_cf, 22)
    payout = [d / f * 100 for d, f in zip(divs, fcf)]
    x = np.arange(len(ANN_YEARS))

    fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
    bars = ax1.bar(x, dps, width=0.55, color=[NAVY] * 4 + [BLUE] * 5, label="Dividends Per Share ($/sh)", zorder=3)
    for b, v in zip(bars, dps):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.05, f"${v:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 3.3)
    ax1.set_ylabel("Dividend Per Share ($/sh)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(GOLD)
    ax2.plot(x, payout, color=GOLD, marker="D", lw=2.0, label="Dividend / Levered FCF Payout (%)", zorder=5)
    for xi, pv in zip(x, payout):
        ax2.text(xi, pv + 2.5, f"{pv:.0f}%", ha="center", fontsize=8, fontweight="bold", color="#8A6800")
    ax2.set_ylim(0, 115)
    ax2.set_ylabel("Dividend / FCF Payout Ratio (%)", fontsize=9.5, fontweight="bold", color="#8A6800")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    ax1.set_title("Consistent Dividend Growth ($1.47 → $2.68/sh) & Improving FCF Coverage (FY22A–FY30E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)

    save_chart(fig, "chart_13_dividend_growth_and_yield.png",
               "Dividend Per Share Growth & FCF Payout Coverage (FY22A–FY30E)",
               "SEC FY24/FY25 10-Ks, Q3 2026 10-Q; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 14: Gross Debt, Net Debt & Net Leverage Profile (FY22A–FY30E)
# =============================================================================
def build_chart_14():
    gd = [v / 1000.0 for v in get_ann(ws_bs, 48)]
    nd = [v / 1000.0 for v in get_ann(ws_bs, 49)]
    nd_eb = get_ann(ws_bs, 50)
    x = np.arange(len(ANN_YEARS))
    w = 0.36

    fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
    ax1.bar(x - w / 2, gd, w, color=NAVY, label="Total Gross Debt ($B)", zorder=3)
    ax1.bar(x + w / 2, nd, w, color=LIGHT_BLUE, label="Net Debt ($B)", zorder=3)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.1)
    for xi, n in zip(x, nd):
        ax1.text(xi + w / 2, n + 0.4, f"${n:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 28)
    ax1.set_ylabel("Debt ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_color(CORAL)
    ax2.plot(x, nd_eb, color=CORAL, marker="o", lw=2.0, label="Net Debt / GAAP EBITDA (x)", zorder=5)
    for xi, r in zip(x, nd_eb):
        ax2.text(xi, r + 0.16, f"{r:.1f}x", ha="center", fontsize=8.2, fontweight="bold", color=CORAL)
    ax2.set_ylim(0, 5.5)
    ax2.set_ylabel("Net Leverage (Net Debt / EBITDA)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8.3, frameon=True, facecolor="white")
    ax1.set_title("Balance Sheet Deleveraging: Gross Debt, Net Debt & Leverage Ratio (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)

    save_chart(fig, "chart_14_debt_leverage_deleveraging.png",
               "Gross Debt, Net Debt & Net Debt / EBITDA Trajectory (FY22A–FY30E)",
               "SEC FY24/FY25 10-Ks, Q3 2026 10-Q; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 15: Debt Maturity Schedule & Currency/Coupon Mix (FY2025 10-K Note 8)
# =============================================================================
def build_chart_15():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.5), gridspec_kw={"width_ratios": [1.3, 1.0]})
    mat_yrs = ["2026", "2027", "2028", "2029", "2030", "Thereafter"]
    mat_vals = [1.312, 1.740, 2.121, 2.246, 1.284, 9.975]  # Exact FY25 10-K Note 8 ($B)
    bars = ax1.bar(mat_yrs, mat_vals, color=[BLUE] * 5 + [NAVY], width=0.58, zorder=3)
    for b, v in zip(bars, mat_vals):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.2, f"${v:.2f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 11.8)
    ax1.set_ylabel("Principal Maturities ($ Billions)", fontsize=9, fontweight="bold")
    ax1.set_title("Long-Term Debt Maturity Wall ($18.68B)", fontsize=10.5, fontweight="bold", color=NAVY)

    # Currency & Effective Coupon Mix (FY25 10-K Note 8)
    ccy = ["USD Notes\n(3.66% eff.)", "EUR Notes\n(0.98% eff.)", "CAD Notes\n(4.72% eff.)", "GBP Notes\n(4.15% eff.)", "Fin. Leases\n& Other"]
    ccy_vals = [9.180, 8.092, 0.469, 0.353, 0.423]
    ccy_cols = [NAVY, TEAL, BLUE, GOLD, LIGHT_GREY]
    b2 = ax2.barh(ccy[::-1], ccy_vals[::-1], color=ccy_cols[::-1], height=0.58, zorder=3)
    for b, v in zip(b2, ccy_vals[::-1]):
        ax2.text(v + 0.18, b.get_y() + b.get_height() / 2, f"${v:.2f}B", va="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax2.set_xlim(0, 11.2)
    ax2.set_xlabel("Carrying Value ($ Billions)", fontsize=9, fontweight="bold")
    ax2.set_title("Debt Composition & Effective Coupons", fontsize=10.5, fontweight="bold", color=NAVY)

    fig.suptitle("Debt Maturity Wall & Refinancing Risk: $8.1B Legacy 0.98% EUR Notes (FY2025 10-K Note 8)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
    save_chart(fig, "chart_15_debt_maturity_wall.png",
               "Long-Term Debt Maturity Wall & Currency/Coupon Mix",
               "SEC FY2025 Form 10-K Note 8 (filed 2026-02-04)")


# =============================================================================
# CHART 16: Working Capital Efficiency — DSO, DIO, DPO & Cash Conversion Cycle
# =============================================================================
def build_chart_16():
    revs = get_ann(ws_is, 6)
    cogs = get_ann(ws_is, 8)
    ar = get_ann(ws_bs, 7)
    inv = get_ann(ws_bs, 9)
    ap = get_ann(ws_bs, 24)
    dso = [ar[i] / revs[i] * 365 for i in range(9)]
    dio = [inv[i] / cogs[i] * 365 for i in range(9)]
    dpo = [ap[i] / cogs[i] * 365 for i in range(9)]
    ccc = [dso[i] + dio[i] - dpo[i] for i in range(9)]
    x = np.arange(len(ANN_YEARS))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.plot(x, dpo, color=TEAL, marker="s", lw=2.1, label="DPO (Accounts Payable Days)")
    ax.plot(x, dio, color=GOLD, marker="o", lw=2.0, label="DIO (Inventory Days)")
    ax.plot(x, dso, color=BLUE, marker="^", lw=2.0, label="DSO (Trade Receivables Days)")
    ax.plot(x, ccc, color=CORAL, marker="D", lw=2.2, ls="--", label="Cash Conversion Cycle (Days — Structural Negative!)")
    ax.axhline(0, color="#333333", lw=1.0)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for xi, cv in zip(x, ccc):
        ax.text(xi, cv - 8.5, f"{cv:.0f}d", ha="center", fontsize=8, fontweight="bold", color=CORAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YEARS, fontsize=9, fontweight="bold")
    ax.set_ylim(-85, 185)
    ax.set_ylabel("Days", fontsize=9.5, fontweight="bold")
    ax.set_title("Structural Negative Working Capital Advantage: ~137 DPO Drives Negative Cash Conversion Cycle", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", ncol=2, fontsize=8.2, frameon=True, facecolor="white")

    save_chart(fig, "chart_16_working_capital_efficiency.png",
               "Working Capital Cycle: DSO, DIO, DPO & Cash Conversion Cycle",
               "SEC FY22-FY25 10-Ks; Internal Base Model [ASSUMPTION]")


# =============================================================================
# CHART 17: Peer Valuation Multiples Comparison (EV/EBITDA & Forward P/E)
# =============================================================================
def build_chart_17():
    rows = []
    for r in range(6, 14):
        rows.append((ws_comp.cell(r, 2).value, float(ws_comp.cell(r, 10).value), float(ws_comp.cell(r, 11).value)))
    # Add MDLZ (FY27E Normalized)
    rows.append(("MDLZ\n(27E)", float(ws_comp.cell(23, 10).value), float(ws_comp.cell(23, 11).value)))

    tks = [x[0] for x in rows]
    ev_eb = [x[1] for x in rows]
    fpe = [x[2] for x in rows]
    med_eb = float(ws_comp.cell(17, 10).value)
    med_pe = float(ws_comp.cell(17, 11).value)
    x = np.arange(len(tks))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
    c1 = [NAVY if "MDLZ" in t else (TEAL if t in ("HSY", "PEP", "NESN.SW", "LISN.SW") else LIGHT_GREY) for t in tks]
    b1 = ax1.bar(x, ev_eb, color=c1, width=0.6, zorder=3)
    ax1.axhline(med_eb, color=CORAL, ls="--", lw=1.3, label=f"All-Peer Median: {med_eb:.1f}x")
    for b, v in zip(b1, ev_eb):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.35, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(tks, fontsize=7.8, fontweight="bold", rotation=25)
    ax1.set_ylim(0, 21)
    ax1.set_ylabel("EV / EBITDA (x)", fontsize=9, fontweight="bold")
    ax1.set_title("EV / EBITDA (Teal = Global Snacking Tier)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=8)

    b2 = ax2.bar(x, fpe, color=c1, width=0.6, zorder=3)
    ax2.axhline(med_pe, color=CORAL, ls="--", lw=1.3, label=f"All-Peer Median: {med_pe:.1f}x")
    for b, v in zip(b2, fpe):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.45, f"{v:.1f}x", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.set_xticks(x)
    ax2.set_xticklabels(tks, fontsize=7.8, fontweight="bold", rotation=25)
    ax2.set_ylim(0, 29)
    ax2.set_ylabel("Forward P/E (x)", fontsize=9, fontweight="bold")
    ax2.set_title("Forward P/E (MDLZ on FY27E Adj. EPS)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", fontsize=8)

    fig.suptitle("Global Snacking & Packaged Food Trading Multiples Benchmarking (as of 2026-11-27)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
    save_chart(fig, "chart_17_peer_multiples_comparison.png",
               "Peer Trading Multiples: EV/EBITDA & Forward P/E Benchmarking",
               "Yahoo Finance (2026-11-27); Internal Model Comparable Companies Tab")


# =============================================================================
# CHART 18: Peer Positioning Scatter — Gross Margin vs. EV/EBITDA
# =============================================================================
def build_chart_18():
    pts = []
    for r in range(6, 14):
        pts.append((ws_comp.cell(r, 2).value, float(ws_comp.cell(r, 6).value) * 100, float(ws_comp.cell(r, 10).value), r < 10))
    pts.append(("MDLZ (27E)", float(ws_comp.cell(23, 6).value) * 100, float(ws_comp.cell(23, 10).value), "SUBJ"))

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    for tk, gm, mult, tier in pts:
        if tier == "SUBJ":
            ax.scatter(gm, mult, s=220, color=CORAL, marker="*", edgecolor="black", lw=0.8, zorder=6, label="Mondelēz (FY27E)")
            ax.annotate(tk, (gm, mult), xytext=(8, 6), textcoords="offset points", fontsize=9, fontweight="bold", color=CORAL)
        elif tier:
            ax.scatter(gm, mult, s=110, color=NAVY, alpha=0.9, zorder=5)
            ax.annotate(tk, (gm, mult), xytext=(6, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY)
        else:
            ax.scatter(gm, mult, s=100, color=SLATE, alpha=0.75, zorder=4)
            ax.annotate(tk, (gm, mult), xytext=(6, -10), textcoords="offset points", fontsize=8.5, color=SLATE)

    # Trendline across peers
    gx = np.array([p[1] for p in pts[:-1]])
    gy = np.array([p[2] for p in pts[:-1]])
    coef = np.polyfit(gx, gy, 1)
    xs = np.linspace(26, 64, 50)
    ax.plot(xs, np.polyval(coef, xs), color=LIGHT_BLUE, ls="--", lw=1.4, label=f"Peer Regression (R² = {np.corrcoef(gx, gy)[0,1]**2:.2f})")
    ax.set_xlim(25, 67)
    ax.set_ylim(7, 20)
    ax.set_xlabel("Gross Profit Margin (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title("Peer Valuation vs. Profitability: Confectionery/Snacking Premium vs. Legacy Center-Store", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")

    save_chart(fig, "chart_18_peer_margins_vs_valuation.png",
               "Peer Positioning: Gross Margin vs. EV/EBITDA Valuation",
               "Yahoo Finance (2026-11-27); Internal Model Comparable Companies Tab")


# =============================================================================
# CHART 28 (CORE PRIORITY): DCF 5×5 Two-Way Sensitivity Heatmap (WACC × g)
# =============================================================================
def build_chart_28():
    grid = np.array(base["sens_perp"]["grid"], dtype=float)
    w_labels = [f"{w*100:.2f}%" for w in base["sens_perp"]["wacc"]]
    g_labels = [f"{g*100:.2f}%" for g in base["sens_perp"]["g"]]

    fig, ax = plt.subplots(figsize=(8.8, 5.2))
    cmap = sns.diverging_palette(10, 145, s=75, l=55, as_cmap=True)
    sns.heatmap(
        grid, annot=True, fmt=".2f", cmap=cmap, center=67.77,
        xticklabels=g_labels, yticklabels=w_labels,
        linewidths=1.0, linecolor="white",
        cbar_kws={"label": "Implied Share Price ($/sh) | Center = $67.77 Current"},
        annot_kws={"size": 10, "weight": "bold"},
        ax=ax,
    )
    # Prefix $ on cell annotations
    for txt in ax.texts:
        txt.set_text(f"${txt.get_text()}")
    # Highlight Base Center Cell (row 2, col 2)
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0)
    ax.add_patch(rect)
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_title("DCF Two-Way Sensitivity Heatmap: Implied Share Price ($/sh) — Base Center = $70.08", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)

    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
               "DCF Sensitivity 2-Way Heatmap (WACC × Terminal Growth g)",
               "Audited MDLZ Financial Model (DCF!C54:G58, EOY t=5.0) [ASSUMPTION]")


# =============================================================================
# CHART 32 (CORE PRIORITY): Valuation Football Field & Scenario Range
# =============================================================================
def build_chart_32():
    fb = base["football"]
    methods = [
        ("DCF — Perpetuity Growth\n(50% Weight)", fb["dcf_perp"][0], fb["dcf_perp"][1], fb["dcf_perp"][2], NAVY),
        ("DCF — Exit Multiple\n(25% Weight)", fb["dcf_exit"][0], fb["dcf_exit"][1], fb["dcf_exit"][2], BLUE),
        ("Comps — EV / FY27E EBITDA\n(25% Weight)", fb["comps_ebitda"][0], fb["comps_ebitda"][1], fb["comps_ebitda"][2], TEAL),
        ("Comps — Forward P/E\n(0% Cross-Check)", fb["comps_pe"][0], fb["comps_pe"][1], fb["comps_pe"][2], LIGHT_BLUE),
        ("Precedent Snacking M&A\n(0% Takeover Ref.)", fb["precedent_ma"][0], fb["precedent_ma"][1], fb["precedent_ma"][2], SLATE),
        ("Bear / Base / Bull Scenarios\n(20% / 60% / 20%)", bear["target_raw"], base["target_raw"], bull["target_raw"], GOLD),
        ("52-Week Trading Range\n(Nov 2025 – Nov 2026)", fb["w52_range"][0], fb["w52_range"][1], fb["w52_range"][2], LIGHT_GREY),
    ]
    methods = methods[::-1]  # Top-to-bottom order

    fig, ax = plt.subplots(figsize=(9.8, 5.4))
    y = np.arange(len(methods))
    for i, (lbl, lo, mid, hi, col) in enumerate(methods):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor="#333333", lw=0.6, zorder=3)
        ax.scatter(mid, i, color="white", edgecolor="#111111", s=65, zorder=5, lw=1.2)
        ax.text(lo - 1.0, i, f"${lo:.2f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color="#333333")
        ax.text(hi + 1.0, i, f"${hi:.2f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color="#333333")
        ax.text(mid, i + 0.33, f"${mid:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.axvline(67.77, color=CORAL, ls="--", lw=1.8, zorder=6, label="Current Price (2026-11-27): $67.77")
    ax.axvline(69.00, color=GREEN, ls="-", lw=2.0, zorder=6, label="12M Target Price (HOLD): $69.00 (+1.8%)")
    ax.set_yticks(y)
    ax.set_yticklabels([m[0] for m in methods], fontsize=8.8, fontweight="bold")
    ax.set_xlim(38, 102)
    ax.set_xlabel("Implied Share Price ($ USD / Share)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Mondelēz International (MDLZ) — Multi-Methodology Valuation Football Field", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", fontsize=8.8, frameon=True, facecolor="white")

    save_chart(fig, "chart_32_valuation_football_field.png",
               "Valuation Football Field & Scenario Range",
               "Audited MDLZ Financial Model (Valuation Summary Tab); Yahoo Finance (2026-11-27)")


if __name__ == "__main__":
    print("Generating 20 institutional 300-DPI charts for MDLZ...")
    build_chart_01()
    build_chart_02()
    build_chart_03()
    build_chart_04()
    build_chart_05()
    build_chart_06()
    build_chart_07()
    build_chart_08()
    build_chart_09()
    build_chart_10()
    build_chart_11()
    build_chart_12()
    build_chart_13()
    build_chart_14()
    build_chart_15()
    build_chart_16()
    build_chart_17()
    build_chart_18()
    build_chart_28()
    build_chart_32()

    # Write chart_index.txt
    lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "MONDELEZ INTERNATIONAL, INC. (NASDAQ: MDLZ) — CHART INDEX",
        "Date: 2026-11-30 | Resolution: 300 DPI PNG | Total Charts Generated: 20",
        "========================================================================",
        "",
    ]
    for idx, (fname, title, src) in enumerate(chart_index, 1):
        lines.append(f"{idx:02d}. {fname}")
        lines.append(f"    Title : {title}")
        lines.append(f"    Source: {src}")
        lines.append("")
    lines.extend([
        "OMITTED NON-DISCLOSED CHARTS (Per No-Fabrication Guardrail):",
        "- SaaS/Cohort charts (ARR, NDR, LTV/CAC, Rule of 40): Not applicable to CPG/snacking business model.",
        "- Private funding rounds / unit store economics: Public issuer; does not operate retail stores.",
        "- Customer concentration pie chart: No single customer >= 10% of consolidated revenue (FY2025 10-K Item 1).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines))
    print(f"Done! Generated {len(chart_index)} charts and chart_index.txt in {CHART_DIR}")
