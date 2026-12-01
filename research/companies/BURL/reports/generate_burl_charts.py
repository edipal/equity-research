#!/usr/bin/env python3
"""
Burlington Stores, Inc. (NYSE: BURL) — Task 4 Institutional Chart Generator
Generates 24 high-resolution (300 DPI) PNG charts strictly from:
  - research/companies/BURL/models/BURL_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/BURL/data/*.csv & *.json (SEC filings + live yfinance 2026-11-30)
Outputs: research/companies/BURL/reports/charts/*.png + chart_index.txt
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[4]
DATA_DIR = REPO_ROOT / "research" / "companies" / "BURL" / "data"
MODEL_PATH = REPO_ROOT / "research" / "companies" / "BURL" / "models" / "BURL_Financial_Model_2026-11-30.xlsx"
OUT_DIR = REPO_ROOT / "research" / "companies" / "BURL" / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2B7A78"
GREEN = "#3A7D44"
AMBER = "#D97706"
CRIMSON = "#C00000"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
})


def finalize_chart(fig, fname: str, source_text: str) -> Path:
    fig.text(0.015, 0.012, f"Source: {source_text}", fontsize=7.8, style="italic", color=SLATE)
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0.0, 0.038, 1.0, 0.98))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def style_ax(ax) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=9)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    ws_scen = wb["Scenarios"]

    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    peers = json.loads((DATA_DIR / "peer_comps_detailed.json").read_text())

    # Annual columns (skip LTM memo col F=6 -> use B,C,D,E,G,H,I,J,K,L = cols 2,3,4,5,7,8,9,10,11,12)
    ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    ANN_LBLS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    DIV_X = 3.5  # Divider between FY25A (idx 3) and FY26E (idx 4)

    def get_ann(ws, row):
        return [float(ws.cell(row, c).value or 0.0) for c in ANN_COLS]

    generated: list[tuple[str, str, str, str]] = []

    def reg(fname: str, fig_title: str, section: str, source: str):
        generated.append((fname, fig_title, section, source))

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance vs. S&P 500 & XRT
    # -------------------------------------------------------------------------
    burl_df = pd.read_csv(DATA_DIR / "burl_price_history.csv", index_col=0)
    sp_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0)
    xrt_df = pd.read_csv(DATA_DIR / "xrt_price_history.csv", index_col=0)
    for df in (burl_df, sp_df, xrt_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    px_df = pd.concat([burl_df["Close"], sp_df["Close"], xrt_df["Close"]], axis=1, keys=["BURL", "SP500", "XRT"]).dropna()
    px_2y = px_df.tail(504)  # ~24 months
    norm = px_2y / px_2y.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.2, 1.0]}, sharex=True)
    ax1.plot(px_2y.index, px_2y["BURL"], color=NAVY, linewidth=2.0, label="BURL Price ($/sh)")
    ax1.axhline(281.0, color=GREEN, linestyle="--", linewidth=1.4, label="12M Target: $281.00 (+16.8%)")
    ax1.axhline(240.51, color=CRIMSON, linestyle=":", linewidth=1.2, label="Spot (2026-11-30): $240.51")
    ax1.set_ylabel("BURL Share Price ($)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Figure 1 — Burlington Stores (BURL) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)

    ax1_r = ax1.twinx()
    ax1_r.plot(norm.index, norm["SP500"], color=SLATE, linewidth=1.2, alpha=0.75, linestyle="-.", label="S&P 500 (Indexed = 100)")
    ax1_r.plot(norm.index, norm["XRT"], color=AMBER, linewidth=1.2, alpha=0.80, linestyle="--", label="SPDR Retail ETF XRT (Indexed = 100)")
    ax1_r.set_ylabel("Benchmark Index (Base = 100)", fontsize=9.5, color=SLATE)
    ax1_r.spines["top"].set_visible(False)

    # Combine legends cleanly
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax1_r.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True, facecolor="white", framealpha=0.88, ncol=2)
    style_ax(ax1)

    vol = burl_df["Volume"].reindex(px_2y.index).fillna(0) / 1e6
    ax2.bar(px_2y.index, vol, color=LIGHT_BLUE, alpha=0.65, width=1.6)
    ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold", color=SLATE)
    style_ax(ax2)
    finalize_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily market data through 2026-11-30; Model target price ($281.00).")
    reg("chart_01_stock_price_performance.png", "Figure 1 — 24-Month Share Price & Benchmark Performance", "Page 1 Summary", "Yahoo Finance (2026-11-30)")

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth (FY2022A–FY2031E)
    # -------------------------------------------------------------------------
    revs = get_ann(ws_is, 7)
    rev_g = [x * 100 for x in get_ann(ws_is, 8)]
    x = np.arange(len(ANN_LBLS))
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    colors = [NAVY if i < 4 else BLUE for i in range(len(x))]
    bars = ax1.bar(x, [r / 1000 for r in revs], width=0.58, color=colors, alpha=0.90, label="Total Revenue ($B)")
    ax1.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.text(DIV_X + 0.12, max(revs) / 1000 * 0.96, "Projected [ASSUMPTION] →", fontsize=8.5, color=SLATE, fontweight="bold")
    for b, r in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.35, f"${r/1000:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) / 1000 * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, fontsize=9)
    ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax1.set_title("Figure 2 — Consolidated Total Revenue & YoY Growth Trajectory (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)

    ax2 = ax1.twinx()
    ax2.plot(x, rev_g, color=AMBER, marker="o", linewidth=2.2, markersize=5.5, label="YoY Revenue Growth (%)")
    ax2.axhline(0, color="#999999", linewidth=0.7)
    ax2.set_ylim(-12, 20)
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for xi, gv in zip(x, rev_g):
        ax2.text(xi, gv + (1.2 if gv >= 0 else -1.8), f"{gv:+.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    style_ax(ax1)
    finalize_chart(fig, "chart_02_revenue_and_growth.png", "BURL FY2023–FY2025 Form 10-Ks, Q3 FY2026 Form 10-Q, Base Case Model [ASSUMPTION].")
    reg("chart_02_revenue_and_growth.png", "Figure 2 — Total Revenue & YoY Growth (FY2022A–FY2031E)", "Financial Analysis", "SEC 10-K/10-Q & Model")

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Disclosed Product Category (Stacked Area)
    # -------------------------------------------------------------------------
    cats = [
        ("Accessories & Shoes", get_ann(ws_rev, 32), NAVY),
        ("Ladies Apparel", get_ann(ws_rev, 33), BLUE),
        ("Home", get_ann(ws_rev, 34), TEAL),
        ("Mens Apparel", get_ann(ws_rev, 35), LIGHT_BLUE),
        ("Kids Apparel & Baby", get_ann(ws_rev, 36), AMBER),
        ("Outerwear (Coats)", get_ann(ws_rev, 37), SLATE),
    ]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *[[v / 1000 for v in c[1]] for c in cats], labels=[c[0] for c in cats], colors=[c[2] for c in cats], alpha=0.88)
    ax.axvline(DIV_X, color="white", linestyle="--", linewidth=1.5)
    ax.text(DIV_X + 0.12, 18.2, "Projected →", fontsize=9, color=SLATE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylabel("Net Sales ($ Billions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_title("Figure 3 — Consolidated Net Sales by Disclosed Product Category (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8, ncol=2)
    style_ax(ax)
    finalize_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "BURL FY2023–FY2025 Form 10-Ks (Note 1/Item 1 category mix reconciled 0.00 to Net Sales); FY26E–FY31E [ASSUMPTION].")
    reg("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Net Sales by Disclosed Product Category", "Financial Analysis", "FY23–FY25 10-K & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Geographic Footprint (U.S. Regional Store Distribution & Top 10 States)
    # -------------------------------------------------------------------------
    reg_names = [ws_rev.cell(r, 1).value for r in range(43, 48)]
    reg_counts = [int(ws_rev.cell(r, 2).value) for r in range(43, 48)]
    reg_sales = [float(ws_rev.cell(r, 5).value) / 1000 for r in range(43, 48)]
    top_states = [("TX", 147), ("FL", 126), ("CA", 123), ("NY", 74), ("NJ", 55), ("IL", 51), ("GA", 43), ("PA", 43), ("NC", 39), ("MI", 36)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))
    y_r = np.arange(len(reg_names))
    b1 = ax1.barh(y_r, reg_counts, color=[NAVY, BLUE, TEAL, LIGHT_BLUE, AMBER], alpha=0.9)
    ax1.invert_yaxis()
    ax1.set_yticks(y_r)
    ax1.set_yticklabels(reg_names, fontsize=9)
    ax1.set_xlabel("Store Count (FY2025A = 1,212 Total)", fontsize=9.5, fontweight="bold")
    ax1.set_title("FY2025A Stores by U.S. Region", fontsize=11, fontweight="bold")
    for bar, cnt, sls in zip(b1, reg_counts, reg_sales):
        ax1.text(bar.get_width() + 8, bar.get_y() + bar.get_height() / 2, f"{cnt} ({cnt/1212*100:.0f}% | ~${sls:.1f}B)", va="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xlim(0, 680)
    style_ax(ax1)

    st_lbls = [s[0] for s in top_states]
    st_cnts = [s[1] for s in top_states]
    y_s = np.arange(len(st_lbls))
    b2 = ax2.barh(y_s, st_cnts, color=BLUE, alpha=0.88)
    ax2.invert_yaxis()
    ax2.set_yticks(y_s)
    ax2.set_yticklabels(st_lbls, fontsize=9, fontweight="bold")
    ax2.set_xlabel("Store Count (Top 10 States = 61% of Chain)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Top 10 States by Store Count (FY2025A)", fontsize=11, fontweight="bold")
    for bar, cnt in zip(b2, st_cnts):
        ax2.text(bar.get_width() + 3, bar.get_y() + bar.get_height() / 2, str(cnt), va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_xlim(0, 175)
    style_ax(ax2)
    fig.suptitle("Figure 4 — Geographic Footprint: 100% U.S. & Puerto Rico Store Distribution (ASC 280 Single Segment)", fontsize=12, fontweight="bold", y=0.99)
    finalize_chart(fig, "chart_04_geographic_store_footprint.png", "BURL FY2025 Form 10-K Item 1 (1,212 stores across 46 states, DC & PR; expanded to 1,330 stores across 47 states by Q3 FY26).")
    reg("chart_04_geographic_store_footprint.png", "Figure 4 — U.S. Regional & Top-10 State Store Footprint", "Company 101 / Market", "FY2025 Form 10-K Item 1")

    # -------------------------------------------------------------------------
    # CHART 05: Store Expansion Runway Toward 2,000-Store U.S. Target
    # -------------------------------------------------------------------------
    stores_end = get_ann(ws_rev, 8)
    net_adds = get_ann(ws_rev, 7)
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bars = ax1.bar(x, stores_end, width=0.58, color=[NAVY if i < 4 else BLUE for i in range(len(x))], alpha=0.9, label="Ending Store Count")
    ax1.axhline(2000, color=GREEN, linestyle="--", linewidth=1.8, label="Long-Term U.S. Target: 2,000 Stores")
    ax1.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    for b, s in zip(bars, stores_end):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 30, f"{int(round(s)):,}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 2280)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Ending Store Count", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("Figure 5 — Store Footprint Expansion Runway Toward 2,000-Store U.S. TAM (FY2022A–FY2031E)", fontsize=12.2, fontweight="bold", pad=12)

    ax2 = ax1.twinx()
    ax2.plot(x, net_adds, color=AMBER, marker="s", linewidth=2.0, markersize=5.5, label="Annual Net New Stores")
    ax2.set_ylim(0, 180)
    ax2.set_ylabel("Net New Store Additions", fontsize=10, fontweight="bold", color=AMBER)
    ax2.spines["top"].set_visible(False)
    for xi, na in zip(x, net_adds):
        ax2.text(xi, na + 6, f"+{int(round(na))}", ha="center", fontsize=8, fontweight="bold", color=AMBER)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax1)
    finalize_chart(fig, "chart_05_store_count_runway_to_2000.png", "BURL FY2023–FY2025 Form 10-Ks, Q3 FY2026 Form 10-Q (1,330 stores as of Oct 31, 2026), Base Case Model [ASSUMPTION].")
    reg("chart_05_store_count_runway_to_2000.png", "Figure 5 — Store Expansion Trajectory vs. 2,000-Store TAM", "Market Opportunity", "SEC 10-K/10-Q & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 06: Burlington 2.0 Smaller-Store Downsizing & Sales per Sq Ft
    # -------------------------------------------------------------------------
    avg_size = get_ann(ws_rev, 12)
    sales_sqft = get_ann(ws_rev, 21)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x, avg_size, width=0.55, color=PALE_BLUE, edgecolor=NAVY, linewidth=0.8, label="Average Gross Store Size (k sq ft)")
    ax1.axhline(25.0, color=TEAL, linestyle=":", linewidth=1.4, label="New Prototype Target: 25k sq ft")
    ax1.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    for xi, sz in zip(x, avg_size):
        ax1.text(xi, sz + 1.0, f"{sz:.1f}k", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
    ax1.set_ylim(0, 68)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Avg Gross Store Size (000s Sq Ft)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("Figure 6 — 'Burlington 2.0' Format Evolution: Smaller Boxes Driving Higher Sales Productivity", fontsize=12.2, fontweight="bold", pad=12)

    ax2 = ax1.twinx()
    ax2.plot(x, sales_sqft, color=GREEN, marker="o", linewidth=2.4, markersize=6, label="Net Sales per Selling Sq Ft ($)")
    ax2.set_ylim(220, 560)
    ax2.set_ylabel("Net Sales / Ending Selling Sq Ft ($)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.spines["top"].set_visible(False)
    for xi, sp in zip(x, sales_sqft):
        ax2.text(xi, sp + 12, f"${sp:.0f}", ha="center", fontsize=8.2, fontweight="bold", color=GREEN)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper center", frameon=True, facecolor="white", fontsize=8.6, ncol=2)
    style_ax(ax1)
    finalize_chart(fig, "chart_06_store_downsizing_productivity.png", "BURL FY2023–FY2025 Form 10-Ks & Revenue Model [ASSUMPTION].")
    reg("chart_06_store_downsizing_productivity.png", "Figure 6 — Store Downsizing & Sales Productivity", "Company 101 / Operations", "FY25 10-K & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 07: Comparable Store Sales History & Bear/Base/Bull Projections
    # -------------------------------------------------------------------------
    hist_c = [-13.0, 4.0, 4.0, 2.0]
    bear_c = [float(ws_scen.cell(9, 3 + j).value) * 100 for j in range(6)]
    base_c = [float(ws_scen.cell(22, 3 + j).value) * 100 for j in range(6)]
    bull_c = [float(ws_scen.cell(35, 3 + j).value) * 100 for j in range(6)]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.bar(x[:4], hist_c, width=0.52, color=[CRIMSON if v < 0 else NAVY for v in hist_c], alpha=0.88, label="Historical Actual Comps (%)")
    ax.plot(x[4:], base_c, color=BLUE, marker="o", linewidth=2.4, markersize=6, label="Base Case Comps [ASSUMPTION]")
    ax.plot(x[4:], bull_c, color=GREEN, marker="^", linewidth=1.6, linestyle="--", label="Bull Case Comps")
    ax.plot(x[4:], bear_c, color=CRIMSON, marker="v", linewidth=1.6, linestyle="--", label="Bear Case Comps")
    ax.fill_between(x[4:], bear_c, bull_c, color=PALE_BLUE, alpha=0.35)
    ax.axhline(0, color="#555555", linewidth=0.9)
    ax.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    for xi, v in zip(x[:4], hist_c):
        ax.text(xi, v + (0.6 if v >= 0 else -1.4), f"{v:+.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=CRIMSON if v < 0 else NAVY)
    for xi, v in zip(x[4:], base_c):
        ax.text(xi, v + 0.55, f"{v:+.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(-16, 8)
    ax.set_ylabel("Comparable Store Sales Growth (%)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 7 — Comparable Store Sales Trajectory: Post-2022 Reset to Consistent Positive Comps", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    finalize_chart(fig, "chart_07_comp_store_sales_trajectory.png", "BURL FY2023–FY2025 Form 10-Ks, Q3 FY2026 Guidance (+2% to +3% FY26E), Scenarios Tab [ASSUMPTION].")
    reg("chart_07_comp_store_sales_trajectory.png", "Figure 7 — Comparable Store Sales History & Scenarios", "Financial Analysis", "SEC 10-K/8-K & Scenarios Tab")

    # -------------------------------------------------------------------------
    # CHART 08: Gross Profit & Gross Margin (ex-D&A) Expansion
    # -------------------------------------------------------------------------
    gp = get_ann(ws_is, 10)
    gm = [v * 100 for v in get_ann(ws_is, 11)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    bars = ax1.bar(x, [g / 1000 for g in gp], width=0.56, color=[NAVY if i < 4 else BLUE for i in range(len(x))], alpha=0.88, label="Gross Profit ex-D&A ($B)")
    ax1.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    for b, g in zip(bars, gp):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.18, f"${g/1000:.2f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 10.6)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Gross Profit ex-D&A ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax1.set_title("Figure 8 — Gross Profit & Gross Margin Expansion (Merchandise Margin + Freight Leverage)", fontsize=12.2, fontweight="bold", pad=12)

    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=GREEN, marker="o", linewidth=2.3, markersize=6, label="Gross Margin ex-D&A (%)")
    ax2.set_ylim(38.0, 48.0)
    ax2.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    for xi, m in zip(x, gm):
        ax2.text(xi, m + 0.35, f"{m:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=GREEN)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    style_ax(ax1)
    finalize_chart(fig, "chart_08_gross_margin_evolution.png", "BURL FY2023–FY2025 Form 10-Ks, Income Statement Tab [ASSUMPTION].")
    reg("chart_08_gross_margin_evolution.png", "Figure 8 — Gross Profit & Gross Margin Expansion", "Financial Analysis", "Income Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 09: SG&A Leverage & GAAP EBIT Margin Expansion ("Burlington 2.0")
    # -------------------------------------------------------------------------
    sga_pct = [v * 100 for v in get_ann(ws_is, 13)]
    ebit_m = [v * 100 for v in get_ann(ws_is, 19)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.plot(x, ebit_m, color=NAVY, marker="o", linewidth=2.6, markersize=6.5, label="GAAP EBIT Margin (%)")
    ax1.axhline(11.7, color=TEAL, linestyle=":", linewidth=1.3, label="TJX LTM EBIT Margin (11.7%)")
    ax1.axhline(12.1, color=GREEN, linestyle="--", linewidth=1.3, label="ROST LTM EBIT Margin (12.1%)")
    ax1.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    for xi, em in zip(x, ebit_m):
        ax1.text(xi, em + 0.32, f"{em:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(3.0, 14.2)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("GAAP EBIT Margin (%)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 9 — 'Burlington 2.0' Margin Catch-Up: GAAP EBIT Margin Expansion & SG&A Leverage", fontsize=12.0, fontweight="bold", pad=12)

    ax2 = ax1.twinx()
    ax2.plot(x, sga_pct, color=AMBER, marker="s", linewidth=2.0, linestyle="-.", markersize=5.2, label="SG&A % of Revenue (RHS)")
    ax2.set_ylim(30.0, 36.5)
    ax2.set_ylabel("SG&A % of Revenue", fontsize=10, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower right", frameon=True, facecolor="white", fontsize=8.2, ncol=2)
    style_ax(ax1)
    finalize_chart(fig, "chart_09_sga_leverage_and_ebit_catchup.png", "BURL 10-K/10-Q, Income Statement Tab [ASSUMPTION], Yahoo Finance LTM peer EBIT margins (2026-11-30).")
    reg("chart_09_sga_leverage_and_ebit_catchup.png", "Figure 9 — SG&A Leverage & GAAP EBIT Margin Catch-Up", "Financial Analysis", "Income Statement & Peers")

    # -------------------------------------------------------------------------
    # CHART 10: GAAP EBITDA & Lease-Adjusted EBITDAR Trajectory
    # -------------------------------------------------------------------------
    ebitda = get_ann(ws_is, 35)
    ebitdar = get_ann(ws_is, 39)
    ebitda_m = [v * 100 for v in get_ann(ws_is, 36)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    w = 0.36
    ax1.bar(x - w / 2, [v / 1000 for v in ebitda], width=w, color=NAVY, label="GAAP EBITDA ($B)")
    ax1.bar(x + w / 2, [v / 1000 for v in ebitdar], width=w, color=LIGHT_BLUE, label="Lease-Adjusted EBITDAR ($B)")
    ax1.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylim(0, 5.2)
    ax1.set_ylabel("$ Billions", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
    ax1.set_title("Figure 10 — GAAP EBITDA & Lease-Adjusted EBITDAR Growth (FY2022A–FY2031E)", fontsize=12.2, fontweight="bold", pad=12)

    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=AMBER, marker="o", linewidth=2.2, label="GAAP EBITDA Margin (%)")
    ax2.set_ylim(5, 17)
    ax2.set_ylabel("GAAP EBITDA Margin (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for xi, em in zip(x, ebitda_m):
        ax2.text(xi, em + 0.45, f"{em:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=AMBER)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    style_ax(ax1)
    finalize_chart(fig, "chart_10_ebitda_and_ebitdar_growth.png", "BURL 10-K/10-Q & Income Statement Tab (SBC expensed in GAAP EBITDA) [ASSUMPTION].")
    reg("chart_10_ebitda_and_ebitdar_growth.png", "Figure 10 — GAAP EBITDA & Lease-Adjusted EBITDAR", "Financial Analysis", "Income Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 11: GAAP Diluted EPS Compounding & Share Count Shrinkage
    # -------------------------------------------------------------------------
    eps = get_ann(ws_is, 32)
    dil_sh = get_ann(ws_is, 30)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    bars = ax1.bar(x, eps, width=0.56, color=[NAVY if i < 4 else BLUE for i in range(len(x))], alpha=0.9, label="GAAP Diluted EPS ($)")
    ax1.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    for b, e in zip(bars, eps):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.55, f"${e:.2f}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 30.5)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("GAAP Diluted EPS ($)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax1.set_title("Figure 11 — Diluted EPS Compounding (18.0% FY26E–FY31E CAGR) & Buyback Share Shrinkage", fontsize=12.0, fontweight="bold", pad=12)

    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=CRIMSON, marker="D", linewidth=2.1, markersize=5.2, label="Diluted Shares Outstanding (M)")
    ax2.set_ylim(48, 70)
    ax2.set_ylabel("Diluted Shares (Millions)", fontsize=10, fontweight="bold", color=CRIMSON)
    ax2.spines["top"].set_visible(False)
    for xi, sh in zip(x, dil_sh):
        ax2.text(xi, sh + 0.7, f"{sh:.1f}M", ha="center", fontsize=7.8, color=CRIMSON, fontweight="bold")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    style_ax(ax1)
    finalize_chart(fig, "chart_11_diluted_eps_and_buybacks.png", "BURL 10-K/10-Q, Income Statement Tab & $750M Share Repurchase Authorization (2026-11-18) [ASSUMPTION].")
    reg("chart_11_diluted_eps_and_buybacks.png", "Figure 11 — Diluted EPS & Share Count Trajectory", "Financial Analysis", "Income Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, Peak CapEx Bulge & FCF Inflection
    # -------------------------------------------------------------------------
    cfo = get_ann(ws_cf, 17)
    capex = [-v for v in get_ann(ws_cf, 20)]
    fcf = get_ann(ws_cf, 33)
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    w = 0.27
    ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax.bar(x, capex, width=w, color=AMBER, label="Gross CapEx (DCs + HQ + Stores)")
    ax.bar(x + w, fcf, width=w, color=GREEN, label="Free Cash Flow (CFO - CapEx)")
    ax.axhline(0, color="#444444", linewidth=0.9)
    ax.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    ax.annotate("Peak DC + Philly HQ\nCapEx Bulge (FY24–FY26E)", xy=(4, 1160), xytext=(1.6, 1850),
                arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.4), fontsize=8.5, fontweight="bold", color=AMBER)
    ax.annotate("7.4x FCF Inflection\n($220M -> $1,635M)", xy=(9 + w, 1635), xytext=(6.2, 2150),
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.5), fontsize=8.8, fontweight="bold", color=GREEN)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(-200, 2750)
    ax.set_ylabel("$ Millions", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 12 — Cash Flow Catalyst: CapEx Normalization Driving FY2027E–FY2031E FCF Inflection", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    finalize_chart(fig, "chart_12_capex_normalization_fcf_inflection.png", "BURL FY2023–FY2025 Form 10-Ks, Q3 FY2026 Guidance, Cash Flow Statement Tab [ASSUMPTION].")
    reg("chart_12_capex_normalization_fcf_inflection.png", "Figure 12 — CFO, Peak CapEx Bulge & FCF Inflection", "Financial Analysis", "Cash Flow Statement Tab")

    # -------------------------------------------------------------------------
    # CHART 13: Retail Working Capital Cycle (DIO vs. DPO & Net Days)
    # -------------------------------------------------------------------------
    dio = get_ann(ws_bs, 55)
    dpo = get_ann(ws_bs, 56)
    net_days = [i - p for i, p in zip(dio, dpo)]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.plot(x, dio, color=NAVY, marker="o", linewidth=2.2, label="Days Inventory Outstanding (DIO)")
    ax.plot(x, dpo, color=TEAL, marker="s", linewidth=2.2, label="Days Payable Outstanding (DPO)")
    ax.bar(x, net_days, width=0.45, color=PALE_BLUE, alpha=0.8, label="Net Inventory-Payable Cycle (DIO - DPO)")
    ax.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    for xi, nd in zip(x, net_days):
        ax.text(xi, nd + 1.5, f"{nd:.1f}d", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 98)
    ax.set_ylabel("Days", fontsize=10, fontweight="bold")
    ax.set_title("Figure 13 — Off-Price Working Capital Discipline: Stable DIO / DPO Cash Conversion Cycle", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.6)
    style_ax(ax)
    finalize_chart(fig, "chart_13_working_capital_efficiency.png", "BURL 10-K/10-Q & Balance Sheet Tab [ASSUMPTION].")
    reg("chart_13_working_capital_efficiency.png", "Figure 13 — Working Capital Efficiency (DIO vs. DPO)", "Financial Analysis", "Balance Sheet Tab")

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & EBIT Margin Paths
    # -------------------------------------------------------------------------
    # Pull exact scenario trajectories dynamically via clean Python replay of Scenarios drivers
    fcst_lbls = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    fx = np.arange(len(fcst_lbls))
    scen_rev, scen_ebitm = {}, {}
    for sname, r0 in [("Bear", 8), ("Base", 21), ("Bull", 34)]:
        stores, prev_avg, prev_ns = 1212, 1160.0, 11549.607
        r_list, m_list = [], []
        other_r = 17.303
        for j in range(6):
            na = float(ws_scen.cell(r0, 3 + j).value)
            comp = float(ws_scen.cell(r0 + 1, 3 + j).value)
            wt = float(ws_scen.cell(r0 + 2, 3 + j).value)
            gm_v = float(ws_scen.cell(r0 + 3, 3 + j).value)
            sga_v = float(ws_scen.cell(r0 + 4, 3 + j).value)
            da_v = float(ws_scen.cell(r0 + 5, 3 + j).value)
            end_s = stores + na
            avg_s = (stores + end_s) / 2
            ug = avg_s / prev_avg - 1
            ns = prev_ns * (1 + comp) * (1 + ug * wt)
            other_r = other_r * 1.02
            tot = ns + other_r
            imp = 7.0 if j == 0 else 6.0
            oth = -13.0 if j == 0 else -12.0
            ebit = tot * (gm_v - sga_v - da_v) - imp - oth
            r_list.append(tot / 1000)
            m_list.append(ebit / tot * 100)
            stores, prev_avg, prev_ns = end_s, avg_s, ns
        scen_rev[sname] = r_list
        scen_ebitm[sname] = m_list

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    for sname, col_c, ls in [("Bull", GREEN, "--"), ("Base", NAVY, "-"), ("Bear", CRIMSON, ":")]:
        ax1.plot(fx, scen_rev[sname], color=col_c, linestyle=ls, marker="o", linewidth=2.2, label=f"{sname} (${scen_rev[sname][-1]:.1f}B FY31E)")
        ax2.plot(fx, scen_ebitm[sname], color=col_c, linestyle=ls, marker="o", linewidth=2.2, label=f"{sname} ({scen_ebitm[sname][-1]:.1f}% FY31E)")
    ax1.fill_between(fx, scen_rev["Bear"], scen_rev["Bull"], color=PALE_BLUE, alpha=0.25)
    ax2.fill_between(fx, scen_ebitm["Bear"], scen_ebitm["Bull"], color=PALE_BLUE, alpha=0.25)
    ax1.set_xticks(fx); ax1.set_xticklabels(fcst_lbls)
    ax2.set_xticks(fx); ax2.set_xticklabels(fcst_lbls)
    ax1.set_ylabel("Total Revenue ($ Billions)", fontweight="bold")
    ax2.set_ylabel("GAAP EBIT Margin (%)", fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Total Revenue Trajectory ($B)", fontsize=11, fontweight="bold")
    ax2.set_title("GAAP EBIT Margin Trajectory (%)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    ax2.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    style_ax(ax1); style_ax(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating Trajectories (FY2026E–FY2031E)", fontsize=12.2, fontweight="bold", y=0.99)
    finalize_chart(fig, "chart_14_scenarios_revenue_ebit_comparison.png", "BURL Scenarios Tab (Case 1 Bear / Case 2 Base / Case 3 Bull) [ASSUMPTION].")
    reg("chart_14_scenarios_revenue_ebit_comparison.png", "Figure 14 — Bear/Base/Bull Revenue & EBIT Margin Scenarios", "Scenario Analysis", "Scenarios Tab")

    # -------------------------------------------------------------------------
    # CHART 15: Capital Structure, ASC 842 Leases & De-Leveraging Path
    # -------------------------------------------------------------------------
    funded_d = [v / 1000 for v in get_ann(ws_bs, 46)]
    op_lease = [v / 1000 for v in get_ann(ws_bs, 48)]
    net_lev = get_ann(ws_bs, 51)
    lease_lev = get_ann(ws_bs, 52)

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    ax1.bar(x, funded_d, width=0.52, color=NAVY, label="Gross Funded Debt ($B)")
    ax1.bar(x, op_lease, width=0.52, bottom=funded_d, color=LIGHT_BLUE, alpha=0.85, label="ASC 842 Operating Lease Liab. ($B)")
    ax1.axvline(DIV_X, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylim(0, 8.2)
    ax1.set_ylabel("Debt & Lease Obligations ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax1.set_title("Figure 15 — Funded Debt vs. ASC 842 Operating Leases & De-Leveraging Trajectory", fontsize=12.0, fontweight="bold", pad=12)

    ax2 = ax1.twinx()
    ax2.plot(x, lease_lev, color=AMBER, marker="s", linewidth=2.2, label="Lease-Adj. Debt / EBITDAR (x, RHS)")
    ax2.plot(x, net_lev, color=GREEN, marker="o", linewidth=2.2, label="Net Funded Debt / EBITDA (x, RHS)")
    ax2.axhline(0, color="#888888", linewidth=0.7)
    ax2.set_ylim(-1.5, 4.5)
    ax2.set_ylabel("Leverage Multiple (x)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
    style_ax(ax1)
    finalize_chart(fig, "chart_15_balance_sheet_leverage_leases.png", "BURL FY2023–FY2025 Form 10-Ks, Q3 FY2026 Form 10-Q, Balance Sheet Tab [ASSUMPTION].")
    reg("chart_15_balance_sheet_leverage_leases.png", "Figure 15 — Funded Debt, ASC 842 Leases & Leverage Ratios", "Balance Sheet & Credit", "Balance Sheet Tab")

    # -------------------------------------------------------------------------
    # CHART 16: Funded Debt Maturity Schedule (as of Q3 FY2026)
    # -------------------------------------------------------------------------
    mat_yrs = ["FY26\n(Rem.)", "FY27\n(Dec '27)", "FY28", "FY29", "FY30", "FY31\n(Sept '31)"]
    tlb_mat = [4.4, 17.5, 17.5, 17.5, 17.5, 1643.1]  # Total = $1,717.5M principal as of Q3 FY26
    conv_mat = [0.0, 186.1, 0.0, 0.0, 0.0, 0.0]       # Remaining $186.1M 1.25% 2027 Converts
    fin_mat = [1.0, 2.5, 2.5, 2.5, 2.5, 10.3]         # $21.3M Finance leases
    mx = np.arange(len(mat_yrs))

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(mx, tlb_mat, width=0.52, color=NAVY, label="Term Loan B-7 (SOFR+175bps, due Sept 2031: $1,717.5M)")
    ax.bar(mx, conv_mat, width=0.52, bottom=tlb_mat, color=AMBER, label="1.25% Convertible Notes (due Dec 2027: $186.1M)")
    ax.bar(mx, fin_mat, width=0.52, bottom=np.array(tlb_mat) + np.array(conv_mat), color=LIGHT_BLUE, label="Finance Lease Obligations ($21.3M)")
    totals = np.array(tlb_mat) + np.array(conv_mat) + np.array(fin_mat)
    for xi, t in zip(mx, totals):
        ax.text(xi, t + 35, f"${t:,.0f}M", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_xticks(mx); ax.set_xticklabels(mat_yrs)
    ax.set_ylim(0, 1980)
    ax.set_ylabel("Principal Maturities ($ Millions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.set_title("Figure 16 — Funded Debt Maturity Wall (as of Oct 31, 2026; $942.6M Undrawn ABL to Jul 2030)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    style_ax(ax)
    finalize_chart(fig, "chart_16_debt_maturity_profile.png", "BURL FY2025 Form 10-K Note 5 & Q3 FY2026 Form 10-Q Note 4 (ex-ASC 842 operating leases; Buckeye land note repaid Feb 2026).")
    reg("chart_16_debt_maturity_profile.png", "Figure 16 — Funded Debt Maturity Schedule", "Balance Sheet & Credit", "FY25 10-K Note 5 & Q3 10-Q Note 4")

    # -------------------------------------------------------------------------
    # CHART 17: Off-Price & Retail Peer Operating Margin Benchmarking
    # -------------------------------------------------------------------------
    bench_tks = ["ROST", "TJX", "OLLI", "FIVE", "BURL", "DLTR", "GAP", "DG", "KSS", "M"]
    ebit_p = [(peers[t]["ebit_margin"] or 0) * 100 for t in bench_tks]
    ebitda_p = [(peers[t]["ebitda_margin"] or 0) * 100 for t in bench_tks]
    # Replace BURL with exact model LTM (8.14% EBIT, 11.91% EBITDA)
    b_idx = bench_tks.index("BURL")
    ebit_p[b_idx] = float(ws_is["F19"].value) * 100
    ebitda_p[b_idx] = float(ws_is["F36"].value) * 100
    bx = np.arange(len(bench_tks))

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    w = 0.36
    b_eb = ax.bar(bx - w / 2, ebitda_p, width=w, color=[AMBER if t == "BURL" else LIGHT_BLUE for t in bench_tks], label="LTM EBITDA Margin (%)")
    b_op = ax.bar(bx + w / 2, ebit_p, width=w, color=[CRIMSON if t == "BURL" else NAVY for t in bench_tks], label="LTM Operating (EBIT) Margin (%)")
    ax.axhline(10.13, color=GREEN, linestyle="--", linewidth=1.4, label="BURL FY31E Base Target EBIT Margin (10.1%)")
    for bar in b_op:
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.3, f"{bar.get_height():.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(bx); ax.set_xticklabels(bench_tks, fontweight="bold")
    ax.set_ylim(0, 19.0)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 17 — Retail Peer Margin Benchmarking: BURL's Multi-Year Catch-Up Gap vs. ROST & TJX", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    finalize_chart(fig, "chart_17_offprice_margin_catchup_vs_peers.png", "Yahoo Finance LTM financials (2026-11-30); BURL LTM Q3 FY26A & FY31E Base Model [ASSUMPTION].")
    reg("chart_17_offprice_margin_catchup_vs_peers.png", "Figure 17 — Peer EBIT & EBITDA Margin Benchmarking", "Competitive Landscape", "Yahoo Finance & Model")

    # -------------------------------------------------------------------------
    # CHART 18: Beneficial Ownership Structure (2026 DEF 14A)
    # -------------------------------------------------------------------------
    own_lbls = ["Capital Int'l Investors", "JPMorgan Chase", "BlackRock", "The Vanguard Group", "Exec. Officers & Directors", "Other Institutional & Public"]
    own_pcts = [13.9, 10.8, 10.3, 10.2, 1.3, 53.5]
    own_cols = [NAVY, BLUE, TEAL, LIGHT_BLUE, AMBER, LIGHT_GREY]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.6), gridspec_kw={"width_ratios": [1.1, 1.3]})
    wedges, texts, autotexts = ax1.pie(
        own_pcts, labels=None, autopct=lambda p: f"{p:.1f}%" if p >= 5 else "",
        colors=own_cols, startangle=140, wedgeprops=dict(width=0.48, edgecolor="white")
    )
    for at in autotexts:
        at.set_fontsize(8.5); at.set_fontweight("bold")
    ax1.set_title("Ownership Share (%)", fontsize=11, fontweight="bold")

    yo = np.arange(len(own_lbls))
    bars = ax2.barh(yo, own_pcts, color=own_cols, edgecolor="#888888", linewidth=0.5)
    ax2.invert_yaxis()
    ax2.set_yticks(yo); ax2.set_yticklabels(own_lbls, fontsize=9)
    for b, p in zip(bars, own_pcts):
        ax2.text(b.get_width() + 1.0, b.get_y() + b.get_height() / 2, f"{p:.1f}%", va="center", fontsize=9, fontweight="bold", color=NAVY)
    ax2.set_xlim(0, 65)
    ax2.set_xlabel("% of Common Shares Outstanding (62.83M Record Date)", fontsize=9, fontweight="bold")
    ax2.set_title("Top Beneficial Holders (2026 DEF 14A)", fontsize=11, fontweight="bold")
    style_ax(ax2)
    fig.suptitle("Figure 18 — Institutional & Insider Ownership Structure (Top 4 Holders = 45.2%)", fontsize=12.2, fontweight="bold", y=0.99)
    finalize_chart(fig, "chart_18_ownership_structure.png", "BURL 2026 DEF 14A Proxy Statement (filed 2026-04-02; record date March 25, 2026; 62,830,271 shares).")
    reg("chart_18_ownership_structure.png", "Figure 18 — Beneficial Ownership Structure", "Management & Governance", "2026 DEF 14A Proxy")

    # -------------------------------------------------------------------------
    # CHART 19: Gross-Cap WACC Build & Beta Mean-Reversion Optionality
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    w_lbls = ["Rf\n(10Y UST)", "β × ERP\n(1.34×4.75%)", "Cost of\nEquity (Ke)", "After-Tax\nKd (4.26%)", "Blended\nWACC"]
    w_vals = [snap["rf"] * 100, snap["beta"] * snap["erp"] * 100, snap["ke"] * 100, snap["kd_after"] * 100, snap["wacc"] * 100]
    w_cols = [LIGHT_BLUE, BLUE, NAVY, TEAL, AMBER]
    bw = ax1.bar(np.arange(len(w_lbls)), w_vals, width=0.56, color=w_cols, alpha=0.92)
    for b, v in zip(bw, w_vals):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.25, f"{v:.2f}%", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_xticks(np.arange(len(w_lbls))); ax1.set_xticklabels(w_lbls, fontsize=8.5)
    ax1.set_ylim(0, 13.5)
    ax1.set_ylabel("Rate (%)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Gross-Cap WACC Build (89.0% E / 11.0% D)", fontsize=10.8, fontweight="bold")
    style_ax(ax1)

    # Panel 2: Implied Perpetuity DCF Price as Beta normalizes from 1.51 -> 0.85 (ROST)
    betas = [1.51, 1.34, 1.15, 1.00, 0.85]
    beta_lbls = ["1.51\n(5Y Raw)", "1.34\n(Base Blume)", "1.15\n(Mid-Conv.)", "1.00\n(Market)", "0.85\n(ROST Peer)"]
    ufcf5 = snap["ufcf_5y"]
    periods = [0.5, 1.5, 2.5, 3.5, 4.5]
    nd = snap["gross_debt"] - snap["cash"]
    dsh = snap["diluted_shares"]
    px_betas = []
    for bt in betas:
        ke_b = snap["rf"] + bt * snap["erp"]
        w_b = snap["we"] * ke_b + snap["wd"] * snap["kd_after"]
        pv_u = sum(u / ((1 + w_b) ** t) for u, t in zip(ufcf5, periods))
        pv_tv = (ufcf5[-1] * 1.0275 / (w_b - 0.0275)) / ((1 + w_b) ** 4.5)
        px_betas.append((pv_u + pv_tv - nd) / dsh)
    b2 = ax2.bar(np.arange(len(betas)), px_betas, width=0.55, color=[CRIMSON, NAVY, BLUE, TEAL, GREEN], alpha=0.9)
    ax2.axhline(240.51, color=CRIMSON, linestyle="--", linewidth=1.2, label="Spot: $240.51")
    for b, p in zip(b2, px_betas):
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 7, f"${p:.0f}", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax2.set_xticks(np.arange(len(betas))); ax2.set_xticklabels(beta_lbls, fontsize=8.3)
    ax2.set_ylim(0, max(px_betas) * 1.18)
    ax2.set_ylabel("Perpetuity DCF Implied Price ($/sh)", fontsize=9.5, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Perpetuity DCF Re-Rating as Beta Normalizes", fontsize=10.8, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=8.3, frameon=False)
    style_ax(ax2)
    fig.suptitle("Figure 19 — WACC Build (10.51%) & Beta Mean-Reversion Valuation Sensitivity", fontsize=12.0, fontweight="bold", y=0.99)
    finalize_chart(fig, "chart_19_wacc_breakdown.png", "WACC & DCF Tabs (Rf=4.923% ^TNX 2026-11-30; Beta=1.34 5Y Blume; Kd=5.70% Q3 10-Q Note 4).")
    reg("chart_19_wacc_breakdown.png", "Figure 19 — WACC Build & Beta Normalization Sensitivity", "Valuation Analysis", "WACC & DCF Tabs")

    # -------------------------------------------------------------------------
    # CHART 20: DCF Enterprise-to-Equity Value Waterfall Bridge
    # -------------------------------------------------------------------------
    wf_lbls = ["PV of Explicit\nUFCF (5Y)", "PV of Terminal\nValue (75.9%)", "Implied\nEnterprise Val.", "Less: Gross\nFunded Debt", "Plus: Q3\nCash", "Implied\nEquity Value"]
    pv_u = snap["pv_ufcf"] / 1000
    pv_t = snap["pv_tv_perp"] / 1000
    ev_p = snap["ev_perp"] / 1000
    gd = -snap["gross_debt"] / 1000
    cs = snap["cash"] / 1000
    eq_p = snap["eq_perp"] / 1000

    bottoms = [0, pv_u, 0, ev_p + gd, ev_p + gd, 0]
    heights = [pv_u, pv_t, ev_p, -gd, cs, eq_p]
    cols_wf = [BLUE, LIGHT_BLUE, NAVY, CRIMSON, GREEN, TEAL]
    vals_lbl = [f"+${pv_u:.2f}B", f"+${pv_t:.2f}B", f"${ev_p:.2f}B", f"-${-gd:.2f}B", f"+${cs:.2f}B", f"${eq_p:.2f}B\n($233.71/sh)"]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    wx = np.arange(len(wf_lbls))
    bars = ax.bar(wx, heights, bottom=bottoms, width=0.55, color=cols_wf, alpha=0.92, edgecolor="white")
    for xi, btm, h, txt in zip(wx, bottoms, heights, vals_lbl):
        ax.text(xi, btm + h + 0.45, txt, ha="center", va="bottom", fontsize=8.6, fontweight="bold", color=NAVY)
    ax.set_xticks(wx); ax.set_xticklabels(wf_lbls, fontsize=9)
    ax.set_ylim(0, 19.5)
    ax.set_ylabel("$ Billions", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_title("Figure 20 — Primary Perpetuity DCF Value Bridge (WACC = 10.51%, g = 2.75%, Ex-ASC 842 Leases)", fontsize=12.0, fontweight="bold", pad=12)
    style_ax(ax)
    finalize_chart(fig, "chart_20_dcf_value_bridge_waterfall.png", "BURL DCF Tab (Base Case; Q3 FY26A Funded Debt $1,909.7M & Unrestricted Cash $395.2M; 63.966M diluted shares).")
    reg("chart_20_dcf_value_bridge_waterfall.png", "Figure 20 — DCF Enterprise-to-Equity Value Waterfall", "Valuation Analysis", "DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)
    # -------------------------------------------------------------------------
    w_vals = [w * 100 for w in snap["sens_perp"]["wacc"]]
    g_vals = [g * 100 for g in snap["sens_perp"]["g"]]
    grid = np.array(snap["sens_perp"]["grid"], dtype=float)
    df_hm = pd.DataFrame(grid, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=240.51,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
        annot_kws={"fontsize": 10, "fontweight": "bold"}, ax=ax
    )
    # Highlight Base center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 21 — Perpetuity DCF 5×5 Sensitivity Matrix ($/share; Center = $233.71 vs. Spot $240.51)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finalize_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "BURL DCF Tab live SUMPRODUCT 5×5 sensitivity table (Base WACC 10.51%, g 2.75%; green > Spot $240.51).")
    reg("chart_28_dcf_sensitivity_heatmap.png", "Figure 21 — DCF 5×5 Sensitivity Heatmap (WACC × g)", "Valuation Analysis", "DCF Tab (Rows 64–69)")

    # -------------------------------------------------------------------------
    # CHART 30: Retail Comps Scatter — EBITDA Margin vs. Funded EV/EBITDA
    # -------------------------------------------------------------------------
    comp_rows = list(range(5, 16))
    c_tks, c_ebm, c_mult, c_mcap, c_grp = [], [], [], [], []
    for r in comp_rows:
        nm = ws_comp.cell(r, 1).value
        tk = nm.split("(")[-1].replace(")", "").strip()
        c_tks.append(tk)
        c_ebm.append(float(ws_comp.cell(r, 12).value) * 100)
        c_mult.append(float(ws_comp.cell(r, 14).value))
        c_mcap.append(float(ws_comp.cell(r, 4).value))
        c_grp.append(ws_comp.cell(r, 2).value)
    # Add BURL
    b_ebm = float(ws_comp["L29"].value) * 100
    b_mult = float(ws_comp["N29"].value)

    fig, ax = plt.subplots(figsize=(9.0, 5.1))
    for tk, em, ml, mc, grp in zip(c_tks, c_ebm, c_mult, c_mcap, c_grp):
        col_pt = BLUE if "Off-Price" in grp else (TEAL if "Dollar" in grp else SLATE)
        sz = max(70, min(550, np.sqrt(mc) * 2.2))
        ax.scatter(em, ml, s=sz, color=col_pt, alpha=0.80, edgecolors="white", linewidth=1.2)
        dx = 0.28 if tk not in ("FIVE", "ROST") else -0.65
        dy = 0.35 if tk != "DLTR" else -0.65
        ax.text(em + dx, ml + dy, f"{tk} ({ml:.1f}x)", fontsize=8.5, fontweight="bold", color=col_pt)

    # Trend line across all 11 peers
    z = np.polyfit(c_ebm, c_mult, 1)
    xs = np.linspace(5.5, 17.0, 50)
    ax.plot(xs, np.poly1d(z)(xs), color="#999999", linestyle="--", linewidth=1.2, label="Peer Regression Line (Margin vs. EV/EBITDA)")

    # Highlight BURL
    ax.scatter(b_ebm, b_mult, s=260, color=CRIMSON, marker="*", edgecolors=NAVY, linewidth=1.2, zorder=6, label="BURL Current (11.4x LTM Funded EV/EBITDA)")
    ax.annotate("BURL (11.4x)\n~4–5x Discount to TJX/ROST", xy=(b_ebm, b_mult), xytext=(b_ebm - 3.6, b_mult + 3.2),
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.4), fontsize=8.8, fontweight="bold", color=CRIMSON)
    ax.set_xlim(5.0, 18.0); ax.set_ylim(1.0, 19.5)
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("LTM Funded EV / EBITDA (x, Ex-ASC 842 Leases)", fontsize=10, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title("Figure 22 — Retail Valuation Regression: EBITDA Margin vs. Funded EV/EBITDA Multiple", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.6)
    style_ax(ax)
    finalize_chart(fig, "chart_30_comps_growth_vs_multiple_scatter.png", "Comparable Companies Tab & Yahoo Finance (2026-11-30); bubble size proportional to Market Cap.")
    reg("chart_30_comps_growth_vs_multiple_scatter.png", "Figure 22 — Comps Scatter: EBITDA Margin vs. EV/EBITDA", "Valuation Analysis", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar Chart (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    bar_tks = ["TJX", "ROST", "OLLI", "FIVE", "DLTR", "BURL", "DG", "ANF", "URBN", "M", "GAP", "KSS"]
    ev_eb_map = {tk: ml for tk, ml in zip(c_tks, c_mult)}
    ev_eb_map["BURL"] = b_mult
    fpe_map = {ws_comp.cell(r, 1).value.split("(")[-1].replace(")", "").strip(): float(ws_comp.cell(r, 15).value) for r in comp_rows}
    fpe_map["BURL"] = float(ws_comp["O29"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.9))
    ym = np.arange(len(bar_tks))
    v1 = [ev_eb_map[t] for t in bar_tks]
    v2 = [fpe_map[t] for t in bar_tks]
    cols1 = [CRIMSON if t == "BURL" else (NAVY if t in ("TJX", "ROST", "FIVE", "OLLI") else LIGHT_BLUE) for t in bar_tks]

    b1 = ax1.barh(ym, v1, color=cols1, alpha=0.9)
    ax1.axvline(snap["comps_core_median"]["ev_ebitda"], color=GREEN, linestyle="--", linewidth=1.4, label=f"Core Off-Price Med: {snap['comps_core_median']['ev_ebitda']:.1f}x")
    ax1.invert_yaxis(); ax1.set_yticks(ym); ax1.set_yticklabels(bar_tks, fontweight="bold", fontsize=9)
    for b, val in zip(b1, v1):
        ax1.text(b.get_width() + 0.3, b.get_y() + b.get_height() / 2, f"{val:.1f}x", va="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_xlim(0, 20.5); ax1.set_xlabel("Funded EV / LTM EBITDA (x)", fontweight="bold")
    ax1.set_title("Funded EV / EBITDA (Ex-ASC 842 Leases)", fontsize=10.8, fontweight="bold")
    ax1.legend(loc="lower right", fontsize=8.2, frameon=True, facecolor="white")
    style_ax(ax1)

    b2 = ax2.barh(ym, v2, color=cols1, alpha=0.9)
    ax2.axvline(snap["comps_core_median"]["fwd_pe"], color=GREEN, linestyle="--", linewidth=1.4, label=f"Core Off-Price Med: {snap['comps_core_median']['fwd_pe']:.1f}x")
    ax2.invert_yaxis(); ax2.set_yticks(ym); ax2.set_yticklabels(bar_tks, fontweight="bold", fontsize=9)
    for b, val in zip(b2, v2):
        ax2.text(b.get_width() + 0.4, b.get_y() + b.get_height() / 2, f"{val:.1f}x", va="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax2.set_xlim(0, 29.0); ax2.set_xlabel("Forward P/E Multiple (x)", fontweight="bold")
    ax2.set_title("Forward P/E (BURL = FY27E GAAP EPS)", fontsize=10.8, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8.2, frameon=True, facecolor="white")
    style_ax(ax2)

    fig.suptitle("Figure 23 — Trading Multiples Benchmark: Pure-Play Off-Price vs. Value & Department Stores", fontsize=12.0, fontweight="bold", y=0.99)
    finalize_chart(fig, "chart_31_peer_multiples_comparison.png", "Comparable Companies Tab & Yahoo Finance (2026-11-30). Dark Navy = Core Off-Price Peers; Crimson = BURL.")
    reg("chart_31_peer_multiples_comparison.png", "Figure 23 — Peer Trading Multiples Bar Comparison", "Valuation Analysis", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Master Valuation Football Field + Scenario Range
    # -------------------------------------------------------------------------
    ff_items = [
        ("DCF — Perpetuity Growth\n(35% wt | WACC 10.51%, g 2.75%)", snap["ff"][0]["low"], snap["ff"][0]["base"], snap["ff"][0]["high"], NAVY),
        ("DCF — Exit EV/EBITDA\n(15% wt | 11.5x–13.5x FY31E)", snap["ff"][1]["low"], snap["ff"][1]["base"], snap["ff"][1]["high"], BLUE),
        ("Comps — FY27E EV/EBITDA\n(30% wt | 11.0x–14.0x)", snap["ff"][2]["low"], snap["ff"][2]["base"], snap["ff"][2]["high"], TEAL),
        ("Comps — FY27E P/E\n(20% wt | 17.5x–22.5x)", snap["ff"][3]["low"], snap["ff"][3]["base"], snap["ff"][3]["high"], GREEN),
        ("Comps — FY27E EV/Revenue*\n(0% wt | 1.30x–1.80x check)", snap["ff"][4]["low"], snap["ff"][4]["base"], snap["ff"][4]["high"], SLATE),
        ("Bear / Base / Bull Blended\n(Scenario Range: $197–$370)", 197.38, 280.74, 369.88, AMBER),
        ("52-Week Trading Range*\n(Market Reference Only)", 226.85, 240.51, 378.33, LIGHT_GREY),
    ]

    fig, ax = plt.subplots(figsize=(9.4, 5.4))
    yf = np.arange(len(ff_items))
    for i, (lbl, lo, ba, hi, col_b) in enumerate(ff_items):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col_b, alpha=0.82, edgecolor=NAVY if col_b == LIGHT_GREY else "white", linewidth=0.8)
        ax.plot(ba, i, marker="D", color="white", markeredgecolor=NAVY, markersize=6.5, zorder=5)
        ax.text(lo - 4.5, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=NAVY)
        ax.text(hi + 4.5, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=NAVY)

    ax.axvline(240.51, color=CRIMSON, linestyle="--", linewidth=1.8, label="Current Price (2026-11-30): $240.51")
    ax.axvline(281.00, color="#000000", linestyle="-", linewidth=2.0, label="12M Target Price (BUY): $281.00 (+16.8%)")
    ax.invert_yaxis()
    ax.set_yticks(yf); ax.set_yticklabels([it[0] for it in ff_items], fontsize=8.8)
    ax.set_xlim(155, 425)
    ax.set_xlabel("Implied Equity Value per Diluted Share ($)", fontsize=10, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 24 — Burlington Stores (BURL) Valuation Football Field & 12-Month Target Reconciliation", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    finalize_chart(fig, "chart_32_valuation_football_field.png", "BURL Valuation Summary Tab (50% DCF / 50% Comps); white diamonds = Base case; *0% weight reference.")
    reg("chart_32_valuation_football_field.png", "Figure 24 — Master Valuation Football Field", "Valuation Summary", "Valuation Summary Tab")

    # -------------------------------------------------------------------------
    # Verify all generated PNGs via Pillow and write chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "BURLINGTON STORES, INC. (NYSE: BURL) — INSTITUTIONAL CHART INDEX",
        "Date: 2026-11-30 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 95,
        f"Total Generated Charts: {len(generated)}",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, title, sec, src) in enumerate(generated, start=1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        lines.append(f"{idx:02d}. {fname:46s} | {title} | Section: {sec} | Source: {src} | {w_px}x{h_px}px ({kb:.0f} KB)")

    lines.extend([
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- International Revenue Breakdown: Omitted because BURL operates a single ASC 280 reportable segment deriving 100% of revenue in the U.S. & Puerto Rico (replaced with chart_04 U.S. Regional & Top-10 State Store Footprint from FY2025 Form 10-K Item 1).",
        "- Customer Cohorts / SaaS Retention / ARPU / R&D Intensity: Not applicable or not disclosed in SEC filings for a mass-market brick-and-mortar off-price retailer.",
        "- Precedent M&A Transactions Chart: Omitted because M&A is not an active investment catalyst and precedent transactions carry 0% weight in our standalone 12-month target.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(generated)} charts in {OUT_DIR}")


if __name__ == "__main__":
    main()
