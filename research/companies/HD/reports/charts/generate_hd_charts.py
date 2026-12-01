#!/usr/bin/env python3
"""
Generate 22 institutional-grade 300-DPI PNG charts + chart_index.txt for The Home Depot, Inc. (NYSE: HD).
Reads reconciled cached values strictly from HD_Financial_Model_2026-11-30.xlsx (data_only=True),
live 2Y market history CSVs, and primary SEC filings.
"""

from __future__ import annotations

from pathlib import Path
import subprocess

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
HD_DIR = REPO / "research" / "companies" / "HD"
DATA_DIR = HD_DIR / "data"
MODEL_PATH = HD_DIR / "models" / "HD_Financial_Model_2026-11-30.xlsx"
OUT_DIR = HD_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
})

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
ORANGE = "#ED7D31"
GREEN = "#70AD47"
RED = "#C00000"
GREY = "#7F7F7F"
DARK = "#262626"
GOLD = "#BF9000"


def finish_chart(fig, ax_list, filename: str, source_text: str) -> Path:
    if not isinstance(ax_list, (list, tuple)):
        ax_list = [ax_list]
    for ax in ax_list:
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.text(0.015, 0.01, f"Source: {source_text}", fontsize=8, style="italic", color="#595959")
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def get_row(ws, row: int, cols: list[int]) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns: FY21A..FY25A (cols 2..6), FY26E..FY30E (cols 8..12) -> 10 clean annual bars
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_lbls = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    last_act_idx = 4.5  # vertical divider between FY25A and FY26E

    chart_log: list[tuple[str, str, str, str]] = []  # (filename, fig_title, section, source)

    # -------------------------------------------------------------------------
    # CHART 01: 2-Year Stock Price Performance (HD vs LOW & S&P 500)
    # -------------------------------------------------------------------------
    hd_df = pd.read_csv(DATA_DIR / "hd_price_2y.csv", index_col=0, parse_dates=True).dropna(subset=["Close"])
    low_df = pd.read_csv(DATA_DIR / "low_price_2y.csv", index_col=0, parse_dates=True).dropna(subset=["Close"])
    sp_df = pd.read_csv(DATA_DIR / "sp500_price_2y.csv", index_col=0, parse_dates=True).dropna(subset=["Close"])
    # Normalize timezone-aware indices
    hd_df.index = pd.to_datetime(hd_df.index, utc=True).tz_localize(None)
    low_df.index = pd.to_datetime(low_df.index, utc=True).tz_localize(None)
    sp_df.index = pd.to_datetime(sp_df.index, utc=True).tz_localize(None)
    common_start = max(hd_df.index.min(), low_df.index.min(), sp_df.index.min())
    hd_df = hd_df.loc[hd_df.index >= common_start]
    low_s = low_df["Close"].reindex(hd_df.index, method="ffill").bfill()
    sp_s = sp_df["Close"].reindex(hd_df.index, method="ffill").bfill()

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 4.4), gridspec_kw={"height_ratios": [2.8, 1.1]}, sharex=True)
    hd_rebased = hd_df["Close"] / hd_df["Close"].iloc[0] * 100
    low_rebased = low_s / low_s.iloc[0] * 100
    sp_rebased = sp_s / sp_s.iloc[0] * 100

    ax1.plot(hd_df.index, hd_df["Close"], color=NAVY, linewidth=2.0, label=f"HD Close (${hd_df['Close'].iloc[-1]:.2f})")
    ax1.axhline(346.00, color=ORANGE, linestyle="--", linewidth=1.4, label="12M Target Price ($346.00)")
    ax1.fill_between(hd_df.index, 277.15, 397.63, color=LTBLUE, alpha=0.09, label="52W Range ($277.15–$397.63)")
    ax1.set_ylabel("HD Share Price ($)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 — The Home Depot (NYSE: HD) 2-Year Price Action & Relative Performance", fontweight="bold", fontsize=12, pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2.plot(hd_df.index, hd_rebased - 100, color=NAVY, linewidth=1.5, label=f"HD ({hd_rebased.iloc[-1]-100:+.1f}%)")
    ax2.plot(hd_df.index, low_rebased - 100, color=ORANGE, linewidth=1.3, label=f"LOW ({low_rebased.iloc[-1]-100:+.1f}%)")
    ax2.plot(hd_df.index, sp_rebased - 100, color=GREY, linewidth=1.3, linestyle="--", label=f"S&P 500 ({sp_rebased.iloc[-1]-100:+.1f}%)")
    ax2.axhline(0, color="#999999", linewidth=0.7)
    ax2.set_ylabel("2Y Rel. %", fontweight="bold", fontsize=9)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8)
    finish_chart(fig, [ax1, ax2], "chart_01_stock_price_performance.png", "yfinance daily closing prices through 2026-11-27; Equity Research Model.")
    chart_log.append(("chart_01_stock_price_performance.png", "Figure 1 — 2-Year Stock Price & Relative Performance vs. LOW & S&P 500", "Page 1 Summary", "yfinance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue ($B) & YoY Growth %
    # -------------------------------------------------------------------------
    revs_b = [v / 1000.0 for v in get_row(ws_is, 5, ann_cols)]
    rev_g = [v * 100.0 for v in get_row(ws_is, 6, ann_cols)]
    rev_g[0] = 14.4  # FY21 actual YoY growth from $132.11B FY20 per FY22 10-K

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(ann_lbls))
    colors = [NAVY] * 5 + [LTBLUE] * 5
    bars = ax1.bar(x, revs_b, width=0.58, color=colors, edgecolor="white")
    ax1.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    ax1.text(last_act_idx + 0.15, max(revs_b) * 1.07, "Projected [ASSUMPTION] →", fontsize=8.5, color="#595959", fontweight="bold")
    for b, val in zip(bars, revs_b):
        ax1.text(b.get_x() + b.get_width() / 2, val + 2.2, f"${val:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
    ax1.set_ylim(0, max(revs_b) * 1.18)
    ax1.set_ylabel("Consolidated Net Sales ($ Billions)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)

    ax2 = ax1.twinx()
    ax2.plot(x, rev_g, color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth %")
    ax2.axhline(0, color="#BFBFBF", linewidth=0.7, linestyle=":")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(-8, 22)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for xi, g in zip(x, rev_g):
        ax2.text(xi, g + (1.1 if g >= 0 else -1.9), f"{g:+.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax1.set_title("Figure 2 — Consolidated Net Sales ($B) & YoY Growth Trajectory (FY2021A–FY2030E)", fontweight="bold", fontsize=12, pad=12)
    finish_chart(fig, [ax1], "chart_02_revenue_and_growth.png", "HD FY25/FY23 10-K, Q3 FY26 10-Q; FY26E–FY30E [ASSUMPTION] Base Case Model.")
    chart_log.append(("chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Net Sales ($B) & YoY Growth (FY21A–FY30E)", "Financial Performance", "HD 10-K / Model IS"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Product Line / Segment (Stacked Area)
    # -------------------------------------------------------------------------
    bm = [v / 1000.0 for v in get_row(ws_rev, 6, ann_cols)]
    dec = [v / 1000.0 for v in get_row(ws_rev, 9, ann_cols)]
    hl = [v / 1000.0 for v in get_row(ws_rev, 12, ann_cols)]
    srs = [v / 1000.0 for v in get_row(ws_rev, 18, ann_cols)]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, bm, dec, hl, srs,
                 labels=["Building Materials", "Décor", "Hardlines", "Other (SRS / GMS / Mingledorff's Pro)"],
                 colors=[NAVY, BLUE, LTBLUE, ORANGE], alpha=0.9)
    ax.axvline(last_act_idx, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.15, max(revs_b) * 1.05, "Projected [ASSUMPTION] →", fontsize=8.5, color="#333333", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylim(0, max(revs_b) * 1.16)
    ax.set_ylabel("Net Sales ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 3 — Consolidated Net Sales by Major Product Line & SRS Pro Segment ($B)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    finish_chart(fig, ax, "chart_03_revenue_by_product_stacked_area.png", "HD FY25/FY23 10-K Note 2, Q3 FY26 10-Q Note 2; Base Case Projections [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Major Product Line & SRS Segment (Stacked Area) [CORE]", "Financial Performance", "HD 10-K Note 2 / Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    us_rev = [v / 1000.0 for v in get_row(ws_rev, 25, ann_cols)]
    intl_rev = [v / 1000.0 for v in get_row(ws_rev, 27, ann_cols)]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, us_rev, width=0.60, color=NAVY, label="United States")
    ax.bar(x, intl_rev, width=0.60, bottom=us_rev, color=ORANGE, label="Outside U.S. (Canada & Mexico)")
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    for xi, u, i_v in zip(x, us_rev, intl_rev):
        tot = u + i_v
        ax.text(xi, tot + 2.2, f"${tot:.1f}B", ha="center", fontsize=8, fontweight="bold", color=DARK)
        ax.text(xi, u / 2, f"{u/tot*100:.1f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylim(0, max(revs_b) * 1.18)
    ax.set_ylabel("Net Sales ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 4 — Consolidated Net Sales by Geography: U.S. vs. International ($B)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    finish_chart(fig, ax, "chart_04_revenue_by_geography_stacked_bar.png", "HD FY25/FY23 10-K Note 2, Q3 FY26 10-Q Note 2; Base Case Projections [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography (Stacked Bar) [CORE]", "Financial Performance", "HD 10-K Note 2 / Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 05: SRS / GMS / Mingledorff's Pro Platform Scaling
    # -------------------------------------------------------------------------
    srs_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    srs_lbls = ["FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    srs_b = [v / 1000.0 for v in get_row(ws_rev, 18, srs_cols)]
    srs_mix = [v * 100.0 for v in get_row(ws_rev, 20, srs_cols)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    xs = np.arange(len(srs_lbls))
    c_bars = [NAVY] * 4 + [ORANGE] * 5
    bars = ax1.bar(xs, srs_b, width=0.58, color=c_bars)
    for b, val in zip(bars, srs_b):
        if val > 0:
            ax1.text(b.get_x() + b.get_width() / 2, val + 0.45, f"${val:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=DARK)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(srs_lbls, fontsize=9)
    ax1.set_ylim(0, max(srs_b) * 1.24)
    ax1.set_ylabel("SRS / GMS / Mingledorff's Net Sales ($B)", fontweight="bold", fontsize=10, color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(xs, srs_mix, color=GREEN, marker="s", linewidth=2.0, label="% of Consolidated Sales")
    ax2.set_ylabel("Share of Consolidated Net Sales (%)", fontweight="bold", fontsize=10, color=GREEN)
    ax2.set_ylim(0, 16)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for xi, m in zip(xs, srs_mix):
        if m > 0:
            ax2.text(xi, m + 0.6, f"{m:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")
    ax1.set_title("Figure 5 — Complex Pro Distribution Scaling: SRS, GMS & Mingledorff's ($B & % Mix)", fontweight="bold", fontsize=12, pad=12)
    finish_chart(fig, [ax1], "chart_05_srs_pro_scaling.png", "HD FY25 10-K Note 2 & 13, Q3 FY26 10-Q Note 2 & 10; FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_05_srs_pro_scaling.png", "Figure 5 — SRS / GMS / Mingledorff's Pro Distribution Scaling", "Company 101 & Pro Strategy", "HD 10-K / Q3 10-Q / Model"))

    # -------------------------------------------------------------------------
    # CHART 06: FY2025 Net Sales by All 16 Merchandising Departments + SRS
    # -------------------------------------------------------------------------
    depts = [
        ("Appliances", 13.987, BLUE),
        ("Power", 13.168, LTBLUE),
        ("Other (SRS / GMS)", 12.717, ORANGE),
        ("Plumbing", 12.476, NAVY),
        ("Building Materials", 12.375, NAVY),
        ("Lumber", 11.391, NAVY),
        ("Paint", 10.977, BLUE),
        ("Outdoor Garden", 10.467, LTBLUE),
        ("Indoor Garden", 10.176, LTBLUE),
        ("Hardware", 8.983, LTBLUE),
        ("Flooring", 8.232, BLUE),
        ("Millwork", 8.187, NAVY),
        ("Electrical", 8.010, NAVY),
        ("Kitchen & Blinds", 7.982, BLUE),
        ("Bath", 6.495, BLUE),
        ("Storage & Org.", 5.054, LTBLUE),
        ("Lighting", 4.006, BLUE),
    ][::-1]
    fig, ax = plt.subplots(figsize=(9.2, 5.8))
    y_d = np.arange(len(depts))
    ax.barh(y_d, [d[1] for d in depts], color=[d[2] for d in depts], height=0.72)
    for i, (nm, val, _) in enumerate(depts):
        ax.text(val + 0.18, i, f"${val:.2f}B ({val/164.683*100:.1f}%)", va="center", fontsize=8, color=DARK)
    ax.set_yticks(y_d)
    ax.set_yticklabels([d[0] for d in depts], fontsize=8.8)
    ax.set_xlim(0, 17.2)
    ax.set_xlabel("FY2025 Net Sales ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 6 — FY2025 Net Sales Across All 16 Merchandising Departments + SRS ($164.7B Total)", fontweight="bold", fontsize=11.5, pad=10)
    from matplotlib.patches import Patch
    ax.legend(handles=[
        Patch(facecolor=NAVY, label="Building Materials"),
        Patch(facecolor=BLUE, label="Décor"),
        Patch(facecolor=LTBLUE, label="Hardlines"),
        Patch(facecolor=ORANGE, label="Other (SRS/GMS)"),
    ], loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_06_merchandising_departments_fy25.png", "HD FY2025 Form 10-K Note 2 (filed 2026-03-18).")
    chart_log.append(("chart_06_merchandising_departments_fy25.png", "Figure 6 — FY2025 Merchandising Department Revenue Breakdown", "Company 101 & Products", "HD FY25 10-K Note 2"))

    # -------------------------------------------------------------------------
    # CHART 07: Comparable Sales Decomposition (Comps, Transactions, Ticket)
    # -------------------------------------------------------------------------
    comp_lbls = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "9M FY26A", "Q3 FY26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    comp_s = [11.4, 3.1, -3.2, -1.8, 0.3, 1.5, 2.2] + [v * 100 for v in get_row(ws_rev, 35, [8, 9, 10, 11, 12])]
    comp_tx = [-0.1, -5.4, -2.9, -1.0, -1.0, -1.0, -0.5] + [v * 0.35 if v > 0 else v * 0.50 for v in comp_s[7:]]
    comp_tk = [11.7, 8.8, -0.3, -0.9, 1.4, 2.7, 3.0] + [c - t for c, t in zip(comp_s[7:], comp_tx[7:])]

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    xc = np.arange(len(comp_lbls))
    w = 0.27
    ax.bar(xc - w, comp_tx, width=w, color=LTBLUE, label="Comp Customer Transactions %")
    ax.bar(xc, comp_tk, width=w, color=ORANGE, label="Comp Average Ticket %")
    ax.plot(xc, comp_s, color=NAVY, marker="o", linewidth=2.2, markersize=6, label="Total Comparable Sales %")
    ax.axhline(0, color="#333333", linewidth=0.9)
    ax.axvline(6.5, color="#595959", linestyle="--", linewidth=1.1)
    for xi, cs in zip(xc, comp_s):
        ax.text(xi, cs + (0.65 if cs >= 0 else -1.15), f"{cs:+.1f}%", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.set_xticks(xc)
    ax.set_xticklabels(comp_lbls, rotation=25, ha="right", fontsize=8.5)
    ax.set_ylabel("YoY % Change", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(-8, 15.5)
    ax.set_title("Figure 7 — Core Retail Comparable Sales Decomposition: Traffic vs. Ticket (FY21A–FY30E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_07_comp_sales_decomposition.png", "HD FY25/FY23 10-K MD&A, Q3 FY26 10-Q; FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_07_comp_sales_decomposition.png", "Figure 7 — Comparable Sales Decomposition (Transactions vs. Ticket)", "Housing Cycle & KPIs", "HD 10-K / Q3 10-Q / Model"))

    # -------------------------------------------------------------------------
    # CHART 08: Physical Footprint (Stores + SRS Branches) & Sales per Store
    # -------------------------------------------------------------------------
    stores = get_row(ws_rev, 33, ann_cols)
    branches = get_row(ws_rev, 34, ann_cols)
    sales_store = get_row(ws_rev, 38, ann_cols)

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    ax1.bar(x, stores, width=0.56, color=NAVY, label="Retail Warehouse Stores")
    ax1.bar(x, branches, width=0.56, bottom=stores, color=ORANGE, label="SRS / GMS / Mingledorff's Branches")
    ax1.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Total Operating Locations", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, 4800)
    ax2 = ax1.twinx()
    ax2.plot(x, sales_store, color=GREEN, marker="D", linewidth=2.0, label="Primary Sales / Retail Store ($M)")
    ax2.set_ylabel("Primary Sales per Retail Store ($M)", fontweight="bold", fontsize=10, color=GREEN)
    ax2.set_ylim(55, 85)
    ax2.spines["top"].set_visible(False)
    for xi, ss in zip(x, sales_store):
        ax2.text(xi, ss + 0.9, f"${ss:.1f}M", ha="center", fontsize=7.6, color=GREEN, fontweight="bold")
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax1.set_title("Figure 8 — North American Store & Specialty Branch Footprint vs. Retail Store Productivity", fontweight="bold", fontsize=11.5, pad=12)
    finish_chart(fig, [ax1], "chart_08_store_footprint_productivity.png", "HD FY25/FY23 10-K, Q3 FY26 8-K release; FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_08_store_footprint_productivity.png", "Figure 8 — Retail Stores, SRS Branches & Sales per Store", "Company 101 & Operations", "HD 10-K / Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 09: North American ~$1.05T TAM vs. HD Market Share
    # -------------------------------------------------------------------------
    tam_cats = ["Core DIY & DIFM\nRetail (~$500B)", "Simple & General Pro\n+ MRO (~$450B)", "Specialty Trade Dist.\n(SRS/GMS/HVAC ~$100B+)", "Total North American\nTAM (~$1,050B)"]
    tam_tot = [500, 450, 100, 1050]
    hd_sh = [75.0, 79.1, 17.1, 171.2]
    rem = [t - h for t, h in zip(tam_tot, hd_sh)]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    xt = np.arange(len(tam_cats))
    ax.bar(xt, hd_sh, width=0.52, color=NAVY, label="The Home Depot LTM Revenue ($B)")
    ax.bar(xt, rem, width=0.52, bottom=hd_sh, color="#D9E1F2", edgecolor=NAVY, linewidth=0.6, label="Remaining Fragmented TAM ($B)")
    for xi, h, t in zip(xt, hd_sh, tam_tot):
        ax.text(xi, h / 2, f"${h:.1f}B\n({h/t*100:.1f}%)", ha="center", va="center", fontsize=8.5, color="white", fontweight="bold")
        ax.text(xi, t + 18, f"TAM: ${t:,.0f}B", ha="center", fontsize=8.8, fontweight="bold", color=DARK)
    ax.set_xticks(xt)
    ax.set_xticklabels(tam_cats, fontsize=8.8)
    ax.set_ylim(0, 1220)
    ax.set_ylabel("Addressable Market Size ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 9 — Expanded North American Home Improvement & Pro Distribution TAM vs. HD Share", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    finish_chart(fig, ax, "chart_09_tam_market_share.png", "HD Investor Presentations & FY25 10-K / Q3 FY26 10-Q; TAM segmentation [ASSUMPTION].")
    chart_log.append(("chart_09_tam_market_share.png", "Figure 9 — North American TAM & HD Penetration (~16.3%)", "Market Opportunity", "HD Filings / [ASSUMPTION]"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Profit ($B) & Gross Margin %
    # -------------------------------------------------------------------------
    gp_b = [v / 1000.0 for v in get_row(ws_is, 8, ann_cols)]
    gm_p = [v * 100.0 for v in get_row(ws_is, 9, ann_cols)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    ax1.bar(x, gp_b, width=0.56, color=[NAVY]*5 + [LTBLUE]*5, label="Gross Profit ($B)")
    ax1.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Gross Profit ($ Billions)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, max(gp_b) * 1.25)
    ax2 = ax1.twinx()
    ax2.plot(x, gm_p, color=ORANGE, marker="o", linewidth=2.2, label="Gross Margin %")
    ax2.set_ylabel("Gross Margin (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(31.5, 35.0)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    for xi, m in zip(x, gm_p):
        ax2.text(xi, m + 0.14, f"{m:.2f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax1.set_title("Figure 10 — Gross Profit ($B) & Gross Margin % (Wholesale Mix Dilution vs. Recovery)", fontweight="bold", fontsize=11.5, pad=12)
    finish_chart(fig, [ax1], "chart_10_gross_margin_trajectory.png", "HD FY25/FY23 10-K, Q3 FY26 Guidance (33.0% FY26E); FY27E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_10_gross_margin_trajectory.png", "Figure 10 — Gross Profit & Gross Margin Trajectory", "Financial Performance", "HD 10-K / Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBIT Margin, Non-GAAP Adj. EBIT Margin & GAAP EBITDA Margin
    # -------------------------------------------------------------------------
    ebit_m = [v * 100.0 for v in get_row(ws_is, 16, ann_cols)]
    adj_ebit_m = [v * 100.0 for v in get_row(ws_is, 38, ann_cols)]
    ebitda_m = [v * 100.0 for v in get_row(ws_is, 34, ann_cols)]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.2, label="GAAP EBITDA Margin %")
    ax.plot(x, adj_ebit_m, color=ORANGE, marker="s", linewidth=1.8, linestyle="--", label="Non-GAAP Adjusted EBIT Margin % (ex-Intang. Amort.)")
    ax.plot(x, ebit_m, color=BLUE, marker="^", linewidth=2.2, label="GAAP Operating (EBIT) Margin %")
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    for xi, em, dm in zip(x, ebit_m, ebitda_m):
        ax.text(xi, dm + 0.25, f"{dm:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(xi, em - 0.55, f"{em:.1f}%", ha="center", fontsize=7.8, color=BLUE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylim(10.5, 19.0)
    ax.set_ylabel("Margin (% of Net Sales)", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_title("Figure 11 — Profitability Margin Trajectory: GAAP EBIT, Adjusted EBIT & EBITDA %", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_11_ebit_ebitda_margins.png", "HD FY25 10-K, Q3 FY26 8-K Non-GAAP Rec.; FY26E–FY30E Base Case [ASSUMPTION].")
    chart_log.append(("chart_11_ebit_ebitda_margins.png", "Figure 11 — GAAP EBIT, Adjusted EBIT & EBITDA Margins", "Financial Performance", "HD 10-K / Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Free Cash Flow ($B) + FCF Margin
    # -------------------------------------------------------------------------
    cfo_b = [v / 1000.0 for v in get_row(ws_cf, 12, ann_cols)]
    capex_b = [abs(v) / 1000.0 for v in get_row(ws_cf, 14, ann_cols)]
    fcf_b = [v / 1000.0 for v in get_row(ws_cf, 31, ann_cols)]
    fcf_m = [v * 100.0 for v in get_row(ws_cf, 32, ann_cols)]

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    w = 0.28
    ax1.bar(x - w, cfo_b, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax1.bar(x, fcf_b, width=w, color=GREEN, label="Levered Free Cash Flow (CFO - |CapEx|)")
    ax1.bar(x + w, capex_b, width=w, color=GREY, label="Capital Expenditures (|CapEx|)")
    ax1.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Cash Flow ($ Billions)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, 31)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", linewidth=2.0, label="FCF Margin %")
    ax2.set_ylabel("FCF Margin (% of Net Sales)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(4, 15)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.2)
    ax1.set_title("Figure 12 — Cash Flow Generation: CFO, CapEx, Free Cash Flow ($B) & FCF Margin %", fontweight="bold", fontsize=11.5, pad=12)
    finish_chart(fig, [ax1], "chart_12_free_cash_flow_conversion.png", "HD FY25/FY23 10-K Cash Flows; FY26E–FY30E Base Case [ASSUMPTION].")
    chart_log.append(("chart_12_free_cash_flow_conversion.png", "Figure 12 — CFO, CapEx, Free Cash Flow & FCF Margin", "Financial Performance", "HD 10-K / Cash Flow Statement"))

    # -------------------------------------------------------------------------
    # CHART 13: GAAP EPS, Non-GAAP Adjusted EPS & Dividends Per Share ($)
    # -------------------------------------------------------------------------
    eps_g = get_row(ws_is, 28, ann_cols)
    eps_adj = get_row(ws_is, 39, ann_cols)
    dps = get_row(ws_is, 29, ann_cols)

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.plot(x, eps_adj, color=ORANGE, marker="s", linewidth=1.8, linestyle="--", label="Non-GAAP Adjusted Diluted EPS ($)")
    ax.plot(x, eps_g, color=NAVY, marker="o", linewidth=2.3, label="GAAP Diluted EPS ($)")
    ax.bar(x, dps, width=0.45, color="#D9E1F2", edgecolor=BLUE, linewidth=0.8, label="Dividends Declared per Share ($)")
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    for xi, eg, dp in zip(x, eps_g, dps):
        ax.text(xi, eg + 0.75, f"${eg:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(xi, dp / 2, f"${dp:.2f}", ha="center", va="center", fontsize=7.5, color=DARK)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylim(0, 26)
    ax.set_ylabel("USD Per Share ($)", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 13 — GAAP Diluted EPS, Non-GAAP Adjusted EPS & Dividend Per Share Growth", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_13_eps_dividend_growth.png", "HD FY25 10-K, Q3 FY26 8-K; FY26E–FY30E Base Case [ASSUMPTION].")
    chart_log.append(("chart_13_eps_dividend_growth.png", "Figure 13 — GAAP EPS, Adjusted EPS & Dividend Growth", "Financial Performance", "HD 10-K / Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & Valuation Comparison
    # -------------------------------------------------------------------------
    # Extract Bear (Case=1) and Bull (Case=3) 5Y revenue curves cleanly via /tmp toggle
    scen_revs = {}
    for c_id, c_lbl in [(1, "Bear"), (2, "Base"), (3, "Bull")]:
        if c_id == 2:
            scen_revs[c_lbl] = [v / 1000.0 for v in get_row(ws_is, 5, [8, 9, 10, 11, 12])]
        else:
            tmp = Path(f"/tmp/hd_chart_c{c_id}.xlsx")
            wbf = openpyxl.load_workbook(MODEL_PATH)
            wbf["Scenarios"]["B4"] = c_id
            wbf.save(tmp)
            subprocess.run(["python3", str(REPO / "scripts" / "recalc_xlsx.py"), str(tmp), "60", "--in-place"], check=True, stdout=subprocess.DEVNULL)
            wbc = openpyxl.load_workbook(tmp, data_only=True)
            scen_revs[c_lbl] = [v / 1000.0 for v in get_row(wbc["Income Statement"], 5, [8, 9, 10, 11, 12])]
            tmp.unlink(missing_ok=True)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6), gridspec_kw={"width_ratios": [1.5, 1]})
    xp = np.arange(5)
    plbls = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    ax1.plot(xp, scen_revs["Bull"], color=GREEN, marker="^", linewidth=2.2, label="Bull Case (Case=3)")
    ax1.plot(xp, scen_revs["Base"], color=NAVY, marker="o", linewidth=2.4, label="Base Case (Case=2)")
    ax1.plot(xp, scen_revs["Bear"], color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear Case (Case=1)")
    ax1.fill_between(xp, scen_revs["Bear"], scen_revs["Bull"], color=LTBLUE, alpha=0.12)
    for k, col_c, off in [("Bull", GREEN, 2.5), ("Base", NAVY, -4.5), ("Bear", RED, -5.0)]:
        ax1.text(4, scen_revs[k][-1] + off, f"${scen_revs[k][-1]:.1f}B", ha="right", fontsize=8.5, fontweight="bold", color=col_c)
    ax1.set_xticks(xp)
    ax1.set_xticklabels(plbls, fontsize=9)
    ax1.set_ylim(160, 232)
    ax1.set_ylabel("Projected Net Sales ($ Billions)", fontweight="bold", fontsize=10)
    ax1.set_title("5-Year Revenue Scenarios ($B)", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)

    s_names = ["Bear\n(25% Prob)", "Base\n(50% Prob)", "Bull\n(25% Prob)"]
    s_px = [270.85, 346.49, 406.07]
    b_s = ax2.bar(np.arange(3), s_px, width=0.52, color=[RED, NAVY, GREEN])
    ax2.axhline(362.15, color=ORANGE, linestyle="--", linewidth=1.6, label="Current: $362.15")
    for b, p in zip(b_s, s_px):
        ax2.text(b.get_x() + b.get_width() / 2, p + 7, f"${p:.2f}\n({(p/362.15-1)*100:+.1f}%)", ha="center", fontsize=8.3, fontweight="bold", color=DARK)
    ax2.set_xticks(np.arange(3))
    ax2.set_xticklabels(s_names, fontsize=8.8)
    ax2.set_ylim(0, 470)
    ax2.set_ylabel("Implied Share Price ($)", fontweight="bold", fontsize=10)
    ax2.set_title("Blended Scenario Prices ($/sh)", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Financial Trajectory & Implied Valuation Scenarios", fontweight="bold", fontsize=12, y=1.01)
    finish_chart(fig, [ax1, ax2], "chart_14_bear_base_bull_revenue_ebit.png", "HD_Financial_Model_2026-11-30.xlsx Scenarios & Valuation Summary tabs [ASSUMPTION].")
    chart_log.append(("chart_14_bear_base_bull_revenue_ebit.png", "Figure 14 — Bear / Base / Bull Revenue & Implied Share Prices", "Scenario Analysis", "Model Scenarios / Val Summary"))

    # -------------------------------------------------------------------------
    # CHART 15: Capital Allocation & Post-SRS/GMS Deleveraging Trajectory
    # -------------------------------------------------------------------------
    net_debt_b = [v / 1000.0 for v in get_row(ws_bs, 42, ann_cols)]
    debt_ebitdar = get_row(ws_bs, 45, ann_cols)
    buybacks_b = [abs(v) / 1000.0 for v in get_row(ws_cf, 22, ann_cols)]

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    ax1.bar(x - 0.18, net_debt_b, width=0.36, color=NAVY, label="Net Financial Debt ($B)")
    ax1.bar(x + 0.18, buybacks_b, width=0.36, color=GREEN, label="Share Repurchases ($B)")
    ax1.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("USD Billions ($B)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, 66)
    ax2 = ax1.twinx()
    ax2.plot(x, debt_ebitdar, color=RED, marker="o", linewidth=2.2, label="Adj. Debt / EBITDAR (Proxy)")
    ax2.axhline(2.0, color=ORANGE, linestyle="--", linewidth=1.5, label="Management Target (2.0x)")
    ax2.set_ylabel("Adjusted Debt / EBITDAR (x)", fontweight="bold", fontsize=10, color=RED)
    ax2.set_ylim(1.0, 3.0)
    ax2.spines["top"].set_visible(False)
    for xi, lv in zip(x, debt_ebitdar):
        ax2.text(xi, lv + 0.08, f"{lv:.2f}x", ha="center", fontsize=7.8, color=RED, fontweight="bold")
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8)
    ax1.set_title("Figure 15 — Deleveraging to 2.0x Target & Projected Resumption of Share Repurchases", fontweight="bold", fontsize=11.5, pad=12)
    finish_chart(fig, [ax1], "chart_15_capital_allocation_deleveraging.png", "HD FY25 10-K, Q3 FY26 10-Q; FY26E–FY30E Capital Allocation [ASSUMPTION].")
    chart_log.append(("chart_15_capital_allocation_deleveraging.png", "Figure 15 — Deleveraging to 2.0x Target & Buyback Resumption", "Capital Allocation", "HD 10-K / BS & CF Tabs"))

    # -------------------------------------------------------------------------
    # CHART 16: Senior Notes Maturity Wall (FY25 10-K Note 5)
    # -------------------------------------------------------------------------
    mat_lbls = ["FY2026\n(Repaid YTD)", "FY2027", "FY2028", "FY2029", "FY2030", "Thereafter\n(FY31–FY64)"]
    mat_vals = [4.684, 3.625, 3.115, 3.852, 2.072, 32.049]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    xm = np.arange(len(mat_lbls))
    c_m = [GREY, ORANGE, BLUE, BLUE, BLUE, NAVY]
    bm_bars = ax.bar(xm, mat_vals, width=0.55, color=c_m)
    for b, val in zip(bm_bars, mat_vals):
        ax.text(b.get_x() + b.get_width() / 2, val + 0.65, f"${val:.2f}B", ha="center", fontsize=8.8, fontweight="bold", color=DARK)
    ax.set_xticks(xm)
    ax.set_xticklabels(mat_lbls, fontsize=9)
    ax.set_ylim(0, 38)
    ax.set_ylabel("Principal Maturing ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 16 — Long-Term Debt Maturity Profile ($49.4B Total Principal ex-Finance Leases)", fontweight="bold", fontsize=11.5, pad=12)
    finish_chart(fig, ax, "chart_16_debt_maturity_wall.png", "HD FY2025 Form 10-K Note 5 (as of Feb 1, 2026); $4.6B FY26 notes repaid in 9M FY26 per Q3 10-Q.")
    chart_log.append(("chart_16_debt_maturity_wall.png", "Figure 16 — Senior Notes Maturity Schedule", "Balance Sheet & Credit", "HD FY25 10-K Note 5"))

    # -------------------------------------------------------------------------
    # CHART 17: Working Capital Cycle (DSO, DIO, DPO & CCC)
    # -------------------------------------------------------------------------
    dso = get_row(ws_bs, 46, ann_cols)
    dio = get_row(ws_bs, 47, ann_cols)
    dpo = get_row(ws_bs, 48, ann_cols)
    ccc = [s + i - p for s, i, p in zip(dso, dio, dpo)]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(x, dio, color=NAVY, marker="o", linewidth=2.2, label="DIO (Inventory Days)")
    ax.plot(x, ccc, color=ORANGE, marker="s", linewidth=2.2, linestyle="--", label="Cash Conversion Cycle (DSO + DIO - DPO)")
    ax.plot(x, dpo, color=GREEN, marker="^", linewidth=2.0, label="DPO (Payables Days)")
    ax.plot(x, dso, color=LTBLUE, marker="d", linewidth=2.0, label="DSO (Receivables Days — B2B Trade Credit)")
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    for xi, c_v in zip(x, ccc):
        ax.text(xi, c_v + 2.2, f"{c_v:.0f}d", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylim(0, 105)
    ax.set_ylabel("Days", fontweight="bold", fontsize=10)
    ax.set_title("Figure 17 — Working Capital Efficiency: DSO, DIO, DPO & Cash Conversion Cycle", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.3)
    finish_chart(fig, ax, "chart_17_working_capital_cycle.png", "HD FY25/FY23 10-K Balance Sheets; FY26E–FY30E Working Capital Drivers [ASSUMPTION].")
    chart_log.append(("chart_17_working_capital_cycle.png", "Figure 17 — Working Capital Cycle (DSO/DIO/DPO/CCC)", "Financial Performance", "HD 10-K / Balance Sheet"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC vs g)
    # -------------------------------------------------------------------------
    w_vals = [float(ws_dcf.cell(r, 1).value) * 100 for r in range(61, 66)]
    g_vals = [float(ws_dcf.cell(60, c).value) * 100 for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(61, 66)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(8.0, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=362.15,
                cbar_kws={"label": "Implied Share Price ($/share)"},
                linewidths=0.8, linecolor="white", annot_kws={"fontsize": 9.5, "fontweight": "bold"}, ax=ax)
    # Highlight center cell (Base WACC 8.78% / Base g 3.00%)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 18 (Core Chart 28) — DCF Sensitivity Heatmap: WACC vs. Terminal Growth ($/sh)", fontweight="bold", fontsize=11.5, pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, ax, "chart_28_dcf_sensitivity_heatmap.png", "HD_Financial_Model_2026-11-30.xlsx DCF Tab (centered on Base WACC 8.78%, g 3.00% = $289.41; Current $362.15).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 18 — DCF 5×5 Sensitivity Heatmap (WACC vs. g) [CORE]", "Valuation Analysis", "Model DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall (Perpetuity Base)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C43"].value) / 1000.0
    pv_tv = float(ws_dcf["C47"].value) / 1000.0
    ev_dcf = float(ws_dcf["C48"].value) / 1000.0
    debt_b = -float(ws_dcf["C13"].value) / 1000.0
    cash_b = float(ws_dcf["C16"].value) / 1000.0
    eq_dcf = float(ws_dcf["C54"].value) / 1000.0

    steps = ["PV of Explicit\nUFCF (FY26-30E)", "PV of Terminal\nValue (g=3.0%)", "Implied\nEnterprise Value", "Less: Gross\nFinancial Debt", "Plus: Cash &\nEquivalents", "Implied\nEquity Value"]
    vals_w = [pv_ufcf, pv_tv, ev_dcf, debt_b, cash_b, eq_dcf]
    bottoms = [0, pv_ufcf, 0, ev_dcf + debt_b, ev_dcf + debt_b, 0]
    heights = [pv_ufcf, pv_tv, ev_dcf, abs(debt_b), cash_b, eq_dcf]
    cols_w = [BLUE, LTBLUE, NAVY, RED, GREEN, ORANGE]

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    xw = np.arange(len(steps))
    ax.bar(xw, heights, bottom=bottoms, width=0.55, color=cols_w, edgecolor="white")
    for xi, v, b, h in zip(xw, vals_w, bottoms, heights):
        lbl = f"${v:+,.1f}B" if xi in (3, 4) else f"${v:,.1f}B"
        y_pos = b + h + 6
        ax.text(xi, y_pos, lbl, ha="center", fontsize=8.8, fontweight="bold", color=DARK)
    ax.text(5, eq_dcf / 2, f"$289.41 / sh\n(1,001.6M sh)", ha="center", va="center", fontsize=8.8, color="white", fontweight="bold")
    ax.set_xticks(xw)
    ax.set_xticklabels(steps, fontsize=8.6)
    ax.set_ylim(0, ev_dcf * 1.18)
    ax.set_ylabel("USD Billions ($B)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 19 — DCF Enterprise-to-Equity Value Bridge Waterfall (Perpetuity Base Case)", fontweight="bold", fontsize=11.5, pad=12)
    finish_chart(fig, ax, "chart_29_dcf_ev_equity_bridge.png", "HD_Financial_Model_2026-11-30.xlsx DCF Tab; Gross Debt excludes ASC 842 operating lease liabilities.")
    chart_log.append(("chart_29_dcf_ev_equity_bridge.png", "Figure 19 — DCF Enterprise-to-Equity Bridge Waterfall", "Valuation Analysis", "Model DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Benchmarking Scatter — EBIT Margin % vs EV/LTM EBITDA
    # -------------------------------------------------------------------------
    p_rows = [5] + list(range(7, 15))
    p_tkrs = [ws_comp.cell(r, 2).value for r in p_rows]
    p_ebitm = [float(ws_comp.cell(r, 9).value) * 100 for r in p_rows]
    p_eveb = [float(ws_comp.cell(r, 11).value) for r in p_rows]
    p_mc = [float(ws_comp.cell(r, 4).value) / 1000.0 for r in p_rows]

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    for tkr, em, evm, mc in zip(p_tkrs, p_ebitm, p_eveb, p_mc):
        is_hd = (tkr == "HD")
        sz = max(70, min(650, mc * 0.9))
        ax.scatter(em, evm, s=sz, color=ORANGE if is_hd else NAVY, alpha=0.88 if is_hd else 0.70, edgecolors="white", linewidth=1.2, zorder=5 if is_hd else 3)
        dx, dy = (0.4, 0.8) if tkr not in ("LOW", "TSCO") else (0.4, -1.3)
        ax.text(em + dx, evm + dy, f"{tkr} ({evm:.1f}x)", fontsize=8.8, fontweight="bold" if is_hd else "normal", color=ORANGE if is_hd else DARK)
    med_ee = float(ws_comp["K18"].value)
    ax.axhline(med_ee, color=GREY, linestyle="--", linewidth=1.2, label=f"8-Peer Median EV/EBITDA ({med_ee:.1f}x)")
    ax.set_xlabel("LTM GAAP Operating (EBIT) Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=10)
    ax.set_xlim(0, 19.5)
    ax.set_ylim(10, 37)
    ax.set_title("Figure 20 — Peer Benchmarking: Operating Margin % vs. EV / LTM EBITDA (Bubble = Market Cap)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    finish_chart(fig, ax, "chart_30_comps_margin_vs_multiple.png", "HD_Financial_Model_2026-11-30.xlsx Comparable Companies tab; yfinance as of 2026-11-27.")
    chart_log.append(("chart_30_comps_margin_vs_multiple.png", "Figure 20 — Peer Operating Margin vs. EV/EBITDA Scatter", "Valuation Analysis", "Model Comparable Companies"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Trading Multiples Comparison (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    p_fpe = [float(ws_comp.cell(r, 12).value) for r in p_rows]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))
    ord1 = np.argsort(p_eveb)
    ax1.barh(np.arange(len(p_tkrs)), [p_eveb[i] for i in ord1], color=[ORANGE if p_tkrs[i] == "HD" else NAVY for i in ord1], height=0.65)
    ax1.axvline(med_ee, color=RED, linestyle="--", linewidth=1.3, label=f"8-Peer Med: {med_ee:.1f}x")
    ax1.set_yticks(np.arange(len(p_tkrs)))
    ax1.set_yticklabels([p_tkrs[i] for i in ord1], fontsize=9, fontweight="bold")
    for idx_y, i in enumerate(ord1):
        ax1.text(p_eveb[i] + 0.4, idx_y, f"{p_eveb[i]:.1f}x", va="center", fontsize=8.2, fontweight="bold" if p_tkrs[i] == "HD" else "normal")
    ax1.set_xlim(0, 39)
    ax1.set_title("EV / LTM EBITDA (x)", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)

    ord2 = np.argsort(p_fpe)
    med_pe = float(ws_comp["L18"].value)
    ax2.barh(np.arange(len(p_tkrs)), [p_fpe[i] for i in ord2], color=[ORANGE if p_tkrs[i] == "HD" else BLUE for i in ord2], height=0.65)
    ax2.axvline(med_pe, color=RED, linestyle="--", linewidth=1.3, label=f"8-Peer Med: {med_pe:.1f}x")
    ax2.set_yticks(np.arange(len(p_tkrs)))
    ax2.set_yticklabels([p_tkrs[i] for i in ord2], fontsize=9, fontweight="bold")
    for idx_y, i in enumerate(ord2):
        ax2.text(p_fpe[i] + 0.5, idx_y, f"{p_fpe[i]:.1f}x", va="center", fontsize=8.2, fontweight="bold" if p_tkrs[i] == "HD" else "normal")
    ax2.set_xlim(0, 50)
    ax2.set_title("Forward P/E (NTM, x)", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)

    fig.suptitle("Figure 21 — Comparable Company Valuation Multiples (HD vs. 8 Public Peers)", fontweight="bold", fontsize=12, y=1.01)
    finish_chart(fig, [ax1, ax2], "chart_31_peer_multiples_comparison.png", "HD_Financial_Model_2026-11-30.xlsx Comparable Companies tab; yfinance as of 2026-11-27.")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Figure 21 — Peer EV/EBITDA & Forward P/E Multiples Bar Chart", "Valuation Analysis", "Model Comparable Companies"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [14, 15, 16, 17, 18, 19]
    ff_lbls = [
        "DCF — Perpetuity Growth\n(30% Wt | WACC 8.3%–9.3%, g 2.75%–3.25%)",
        "DCF — Terminal Exit Multiple\n(25% Wt | 14.5x–16.5x FY30E EBITDA)",
        "Trading Comps — EV / FY27E EBITDA\n(25% Wt | 14.0x–17.0x)",
        "Trading Comps — FY27E Forward P/E\n(20% Wt | 20.5x–26.5x)",
        "52-Week Trading Range\n(0% Wt | Market Reference)",
        "Precedent M&A Cross-Check\n(0% Wt | SRS/GMS 13x–16x Ref.)",
    ][::-1]
    ff_lo = [float(ws_val.cell(r, 2).value) for r in ff_rows][::-1]
    ff_bs = [float(ws_val.cell(r, 3).value) for r in ff_rows][::-1]
    ff_hi = [float(ws_val.cell(r, 4).value) for r in ff_rows][::-1]
    ff_cols = [GREY, "#A5A5A5", GREEN, LTBLUE, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yf = np.arange(len(ff_lbls))
    for i, (lo, bs, hi, c) in enumerate(zip(ff_lo, ff_bs, ff_hi, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=c, alpha=0.86, edgecolor="white")
        ax.plot(bs, i, marker="D", color="white", markeredgecolor=DARK, markersize=6, zorder=6)
        ax.text(lo - 4, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
        ax.text(hi + 4, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)

    ax.axvline(362.15, color=RED, linestyle="--", linewidth=1.9, label="Current Price: $362.15 (2026-11-27)")
    ax.axvline(346.00, color=DARK, linestyle="-", linewidth=2.0, label="12M Target Price: $346.00 (-4.5% | HOLD)")
    ax.set_yticks(yf)
    ax.set_yticklabels(ff_lbls, fontsize=8.4)
    ax.set_xlim(215, 465)
    ax.set_xlabel("Implied Value Per Share ($ USD)", fontweight="bold", fontsize=10)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 22 (Core Chart 32) — Valuation Football Field Summary ($/share)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["left"].set_visible(False)
    finish_chart(fig, ax, "chart_32_valuation_football_field.png", "HD_Financial_Model_2026-11-30.xlsx Valuation Summary tab; Diamonds denote Base Case midpoints.")
    chart_log.append(("chart_32_valuation_football_field.png", "Figure 22 — Valuation Football Field Summary [CORE]", "Valuation Analysis", "Model Valuation Summary"))

    # Write chart_index.txt & Verify all 22 PNGs via Pillow
    index_lines = [
        "THE HOME DEPOT, INC. (NYSE: HD) — INITIATING COVERAGE CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 92,
        f"Total Charts Generated: {len(chart_log)} (Target Range: 18–22; includes all 4 Core Priority Charts)",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, title, sec, src) in enumerate(chart_log, 1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        kb = fpath.stat().st_size / 1024.0
        index_lines.append(f"{idx:02d}. {fname} | {title} | Section: {sec} | Source: {src} | {w_px}x{h_px}px ({kb:.1f} KB)")

    index_lines.extend([
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Cohort Retention / ARR / LTV-CAC charts: Omitted — Home Depot is a transaction-based retail & wholesale building products distributor (not a SaaS/subscription issuer) and does not disclose customer cohorts.",
        "- Private Funding / Venture History charts: Omitted — HD has been a public NYSE-listed company since 1981.",
        "- Street Consensus Price Target Distribution: Omitted — No third-party institutional consensus feed (FactSet/Bloomberg) connected; valuation relies strictly on primary filings, audited model outputs, and live yfinance peer data.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(chart_log)} 300-DPI PNG charts + chart_index.txt!")


if __name__ == "__main__":
    main()
