#!/usr/bin/env python3
"""
Task 4 Chart Generator for McDonald's Corporation (NYSE: MCD)
Generates 20 institutional-quality 300 DPI PNG charts directly from the
LibreOffice-recalculated MCD_Financial_Model_2026-11-30.xlsx and verified market CSVs,
plus chart_index.txt documenting all charts and disclosure-driven omissions.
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
MCD_DIR = REPO_ROOT / "research" / "companies" / "MCD"
MODEL_PATH = MCD_DIR / "models" / "MCD_Financial_Model_2026-11-30.xlsx"
DATA_DIR = MCD_DIR / "data"
OUT_DIR = MCD_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Blue/Grey/Accent Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
GOLD = "#D99B26"     # Subtle McDonald's Golden Arches accent used sparingly!
GREEN = "#4E8A57"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
LIGHT_GREY = "#D9D9D9"

DPI = 300
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "text.parse_math": False,
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def finalize_chart(fig, filename: str, source_text: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify image opens cleanly
    with Image.open(out_path) as im:
        assert im.size[0] > 800 and im.size[1] > 400, f"Chart too small: {filename}"
    return out_path


def style_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Helper to extract FY22A..FY25A + FY26E..FY30E (skipping LTM Col 6 for clean annual series!)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_labels = [ws_is.cell(4, c).value for c in ann_cols]  # FY2022A..FY2025A, FY2026E..FY2030E

    def get_row(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    # Load headline valuation metrics directly from Excel
    curr_px = float(ws_dcf["C7"].value)       # 282.62
    target_px = float(ws_val["C17"].value)    # 313.00
    perp_px = float(ws_dcf["C51"].value)      # 294.11
    exit_px = float(ws_dcf["C60"].value)      # 333.63

    generated: list[tuple[str, str, str, str]] = []  # (filename, fig_num, title, source)

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Indexed Stock Price Performance vs S&P 500 & XLY
    # -------------------------------------------------------------------------
    mcd_df = pd.read_csv(DATA_DIR / "mcd_history_5y.csv", parse_dates=["Date"]).set_index("Date")
    sp_df = pd.read_csv(DATA_DIR / "sp500_5y.csv", parse_dates=["Date"]).set_index("Date")
    xly_df = pd.read_csv(DATA_DIR / "xly_5y.csv", parse_dates=["Date"]).set_index("Date")
    start_dt = "2024-11-27"
    mcd_2y = mcd_df.loc[start_dt:, "Close"].dropna()
    sp_2y = sp_df.loc[start_dt:, "Close"].dropna()
    xly_2y = xly_df.loc[start_dt:, "Close"].dropna()
    common_idx = mcd_2y.index.intersection(sp_2y.index).intersection(xly_2y.index)
    mcd_i = mcd_2y.loc[common_idx] / mcd_2y.loc[common_idx].iloc[0] * 100
    sp_i = sp_2y.loc[common_idx] / sp_2y.loc[common_idx].iloc[0] * 100
    xly_i = xly_2y.loc[common_idx] / xly_2y.loc[common_idx].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
    ax1.plot(common_idx, mcd_2y.loc[common_idx], color=NAVY, linewidth=2.0, label=f"MCD Close (${curr_px:.2f})")
    ax1.axhline(target_px, color=GREEN, linestyle="--", linewidth=1.3, label=f"12M Price Target (${target_px:.2f})")
    ax1.axhline(341.75, color=GREY, linestyle=":", linewidth=1.0, label="52W High ($341.75)")
    ax1.axhline(229.20, color=RED, linestyle=":", linewidth=1.0, label="52W Low ($229.20)")
    ax1.set_ylabel("Share Price ($)", fontweight="bold")
    ax1.set_title("Figure 1 — McDonald's (MCD) 24-Month Share Price & Relative Performance vs. S&P 500 / XLY", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5, ncol=2)
    style_axes(ax1)

    ax2.plot(common_idx, mcd_i, color=NAVY, linewidth=1.8, label=f"MCD ({mcd_i.iloc[-1]-100:+.1f}%)")
    ax2.plot(common_idx, sp_i, color=LIGHT_BLUE, linewidth=1.5, linestyle="--", label=f"S&P 500 ({sp_i.iloc[-1]-100:+.1f}%)")
    ax2.plot(common_idx, xly_i, color=GOLD, linewidth=1.5, linestyle="-.", label=f"XLY Cons. Disc. ({xly_i.iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#888888", linewidth=0.7)
    ax2.set_ylabel("Indexed (100)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5, ncol=3)
    style_axes(ax2)
    finalize_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through 2026-11-27; Target Price per Equity Research Model.")
    generated.append(("chart_01_stock_price_performance.png", "Figure 1", "24-Month Share Price & Relative Performance", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue ($M) & YoY Growth (%)
    # -------------------------------------------------------------------------
    rev = get_row(ws_is, 9)
    rev_g = [v * 100 for v in get_row(ws_is, 10)]
    x = np.arange(len(ann_labels))
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    colors = [NAVY if i < 4 else BLUE for i in range(len(ann_labels))]
    bars = ax1.bar(x, rev, width=0.58, color=colors, alpha=0.9, label="Total Revenue ($M)")
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax1.text(3.62, max(rev) * 1.04, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY, style="italic")
    for b, v in zip(bars, rev):
        ax1.text(b.get_x() + b.get_width()/2, v + 450, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, max(rev) * 1.18)
    ax1.set_ylabel("Total Revenue ($M)", fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, rev_g, color=GOLD, marker="o", linewidth=2.2, label="YoY Growth (%)")
    for xi, gv in zip(x, rev_g):
        ax2.text(xi, gv + 0.6, f"{gv:+.1f}%", ha="center", va="bottom", fontsize=8, color="#9C6B00", fontweight="bold")
    ax2.set_ylim(-4, 14)
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color="#9C6B00")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 — Consolidated Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finalize_chart(fig, "chart_02_revenue_and_growth.png", "FY2023–FY2025 Form 10-Ks; FY2026E–FY2030E Base Case Model [ASSUMPTION].")
    generated.append(("chart_02_revenue_and_growth.png", "Figure 2", "Consolidated Revenue & YoY Growth (FY2022A–FY2030E)", "FY23-25 10-Ks & Financial Model"))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Stream — Stacked Area (Franchised vs Company-Op vs Other)
    # -------------------------------------------------------------------------
    fr_rev = get_row(ws_rev, 9)
    co_rev = get_row(ws_rev, 17)
    ot_rev = get_row(ws_rev, 18)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(
        x, fr_rev, co_rev, ot_rev,
        labels=["Franchised Revenues (~84% Margin)", "Company-Owned Sales (~15% Margin)", "Other Revenues (Tech/Digital & CPG)"],
        colors=[NAVY, LIGHT_BLUE, GOLD], alpha=0.88
    )
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.text(3.62, max(rev) * 0.96, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY, style="italic")
    # Annotate franchised mix %
    ax.annotate(f"Franchised Mix:\n{fr_rev[0]/rev[0]*100:.1f}% (FY22A)", xy=(0, fr_rev[0]*0.55), xytext=(0.2, 8000),
                color="white", fontweight="bold", fontsize=8.5)
    ax.annotate(f"Franchised Mix:\n{fr_rev[-1]/rev[-1]*100:.1f}% (FY30E)", xy=(8, fr_rev[-1]*0.55), xytext=(6.2, 11500),
                color="white", fontweight="bold", fontsize=8.5)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.set_ylabel("Consolidated Revenue ($M)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 — Consolidated Revenue Mix by Stream: Structural Shift to High-Margin Franchised Revenues", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    style_axes(ax)
    finalize_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2023–FY2025 Form 10-Ks; FY2026E–FY2030E Revenue Model [ASSUMPTION].")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3 ⭐", "Revenue by Stream (Stacked Area)", "Revenue Model & 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography / Segment — Stacked Bar
    # -------------------------------------------------------------------------
    us_rev = get_row(ws_rev, 25)
    iom_rev = get_row(ws_rev, 26)
    idl_rev = get_row(ws_rev, 27)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.60
    ax.bar(x, us_rev, w, label="United States (U.S.)", color=NAVY)
    ax.bar(x, iom_rev, w, bottom=us_rev, label="International Operated Markets (IOM)", color=BLUE)
    bot2 = [a + b for a, b in zip(us_rev, iom_rev)]
    ax.bar(x, idl_rev, w, bottom=bot2, label="Int'l Dev. Licensed & Corporate (IDL)", color=GOLD)
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for i, tot in enumerate(rev):
        ax.text(i, tot + 450, f"${tot/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_ylim(0, max(rev) * 1.15)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.set_ylabel("Consolidated Revenue ($M)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 — Consolidated Revenue by Operating Segment / Geography (ASC 280, FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    style_axes(ax)
    finalize_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2023–FY2025 Form 10-Ks (Segment Footnote); FY2026E–FY2030E Base Case [ASSUMPTION].")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 ⭐", "Revenue by Geography / Segment (Stacked Bar)", "Revenue Model & 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 05: Franchised (~84%) vs Company-Owned (~15%) Restaurant Gross Margins
    # -------------------------------------------------------------------------
    fr_mgn = [v * 100 for v in get_row(ws_is, 18)]
    co_mgn = [v * 100 for v in get_row(ws_is, 19)]
    fr_mgn_dlr = [a - b for a, b in zip(get_row(ws_is, 6), get_row(ws_is, 12))]
    co_mgn_dlr = [a - b for a, b in zip(get_row(ws_is, 7), get_row(ws_is, 13))]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    ax1.plot(x, fr_mgn, color=NAVY, marker="o", linewidth=2.2, label="Franchised Margin (%)")
    ax1.plot(x, co_mgn, color=GOLD, marker="s", linewidth=2.2, label="Company-Owned Margin (%)")
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=0.9)
    for i in [0, 3, 8]:
        ax1.text(i, fr_mgn[i] + 2.5, f"{fr_mgn[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax1.text(i, co_mgn[i] + 2.5, f"{co_mgn[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#9C6B00")
    ax1.set_ylim(0, 100)
    ax1.set_xticks(x)
    ax1.set_xticklabels([l.replace("FY20", "'") for l in ann_labels], fontsize=8.5)
    ax1.set_ylabel("Restaurant Margin (%)", fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Restaurant Margin %: 70pp Structural Spread", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="center right", frameon=False, fontsize=8.5)
    style_axes(ax1)

    ax2.bar(x, fr_mgn_dlr, width=0.58, color=NAVY, label="Franchised Margin ($M)")
    ax2.bar(x, co_mgn_dlr, width=0.58, bottom=fr_mgn_dlr, color=GOLD, label="Company-Owned Margin ($M)")
    ax2.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=0.9)
    ax2.set_xticks(x)
    ax2.set_xticklabels([l.replace("FY20", "'") for l in ann_labels], fontsize=8.5)
    ax2.set_ylabel("Restaurant Margin Dollars ($M)", fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Total Restaurant Margin Dollars (~91% Franchised)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    style_axes(ax2)
    fig.suptitle("Figure 5 — The Franchised Economic Moat: Margin Percentage & Dollar Contribution", fontsize=12, fontweight="bold", y=1.01)
    finalize_chart(fig, "chart_05_franchised_vs_coop_margins.png", "FY2023–FY2025 Form 10-Ks; FY2026E–FY2030E Income Statement Model [ASSUMPTION].")
    generated.append(("chart_05_franchised_vs_coop_margins.png", "Figure 5", "Franchised vs. Company-Owned Restaurant Margins", "Income Statement & 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 06: Franchised Revenue Disaggregation & Regional Effective Take-Rates
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.5))
    # Left: FY2025 Franchised Revenue Disaggregation (10-K p. 53)
    comps = ["Conventional Rents\n($10,442M)", "Royalties\n($6,018M)", "Initial Fees\n($88M)"]
    vals = [10442, 6018, 88]
    wedges, texts, autotexts = ax1.pie(
        vals, labels=comps, autopct="%1.1f%%", startangle=140,
        colors=[NAVY, BLUE, GOLD], pctdistance=0.65,
        textprops={"fontsize": 8.8}
    )
    for at in autotexts:
        at.set_color("white")
        at.set_fontweight("bold")
    ax1.set_title("FY2025 Franchised Revenue Split ($16,548M)", fontsize=10.5, fontweight="bold")

    # Right: Regional Effective Franchised Take-Rates (FY2025 Actuals)
    regs = ["IOM\n(Conventional\nReal Estate)", "U.S.\n(4%->5% Royalty\n+ Rent)", "Global\nBlended", "IDL\n(Royalty-Only\nAsset-Light)"]
    trates = [7279/42440*100, 7371/51946*100, 16548/129675*100, 1898/35289*100]
    bars = ax2.bar(regs, trates, color=[NAVY, BLUE, LIGHT_BLUE, GOLD], width=0.55)
    for b, v in zip(bars, trates):
        ax2.text(b.get_x() + b.get_width()/2, v + 0.4, f"{v:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 21)
    ax2.set_ylabel("Franchised Rev / Franchised Sales (%)", fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("FY2025 Effective Franchised Take-Rate by Segment", fontsize=10.5, fontweight="bold")
    style_axes(ax2)
    fig.suptitle("Figure 6 — Real Estate Rent Dominance & Regional Franchised Take-Rate Architecture", fontsize=12, fontweight="bold", y=1.01)
    finalize_chart(fig, "chart_06_franchised_revenue_mix_and_take_rate.png", "FY2025 Form 10-K (Franchise Arrangements Note p. 53 & MD&A p. 14).")
    generated.append(("chart_06_franchised_revenue_mix_and_take_rate.png", "Figure 6", "Franchised Revenue Mix & Regional Take-Rates", "FY2025 Form 10-K"))

    # -------------------------------------------------------------------------
    # CHART 07: Global Restaurant Count Expansion & 50,000-Unit Milestone
    # -------------------------------------------------------------------------
    us_st = get_row(ws_rev, 35)
    iom_st = get_row(ws_rev, 36)
    idl_st = get_row(ws_rev, 37)
    tot_st = get_row(ws_rev, 38)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, us_st, width=0.58, label="U.S. (96% Franchised)", color=NAVY)
    ax.bar(x, iom_st, width=0.58, bottom=us_st, label="IOM (90% Franchised)", color=BLUE)
    bot_st = [a + b for a, b in zip(us_st, iom_st)]
    ax.bar(x, idl_st, width=0.58, bottom=bot_st, label="IDL (99% Franchised — China & Growth Markets)", color=GOLD)
    ax.axhline(50000, color=RED, linestyle="--", linewidth=1.6, label="Management Target: 50,000 Units by End-2028")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    for i, t in enumerate(tot_st):
        ax.text(i, t + 700, f"{t:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_ylim(0, 62000)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.set_ylabel("Global Systemwide Restaurants", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
    ax.set_title("Figure 7 — Global Restaurant Footprint Expansion: Path Past 50,000 Units by End-2028", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5, ncol=2)
    style_axes(ax)
    finalize_chart(fig, "chart_07_global_restaurant_count_50k.png", "FY2023–FY2025 Form 10-Ks, Q3 2026 Ex. 99.2 Outlook; FY26E–FY30E Model [ASSUMPTION].")
    generated.append(("chart_07_global_restaurant_count_50k.png", "Figure 7", "Global Restaurant Expansion & 50,000-Unit Target", "Revenue Model & Q3 2026 Ex. 99.2"))

    # -------------------------------------------------------------------------
    # CHART 08: Global Systemwide Sales ($B) & Historical Comparable Store Sales
    # -------------------------------------------------------------------------
    sys_sales = [v / 1000.0 for v in get_row(ws_rev, 46)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    ax1.bar(x, sys_sales, width=0.58, color=[NAVY if i < 4 else BLUE for i in range(len(ann_labels))])
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=0.9)
    for i in [0, 3, 4, 8]:
        ax1.text(i, sys_sales[i] + 3, f"${sys_sales[i]:.0f}B", ha="center", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, max(sys_sales) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels([l.replace("FY20", "'") for l in ann_labels], fontsize=8.5)
    ax1.set_ylabel("Systemwide Sales ($B)", fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_title("Global Systemwide Sales ($B, FY22A–FY30E)", fontsize=10.5, fontweight="bold")
    style_axes(ax1)

    # Historical Comps: FY22, FY23, FY24, FY25, Q3 2026 (exact from 10-Ks & Q3 26 Ex. 99.1)
    cp_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A"]
    xc = np.arange(len(cp_lbls))
    bw = 0.25
    us_c = [5.9, 8.7, 0.2, 2.1, -0.2]
    iom_c = [13.3, 9.2, -0.2, 3.2, 1.4]
    idl_c = [16.0, 9.4, -0.3, 4.6, 4.2]
    ax2.bar(xc - bw, us_c, bw, label="U.S.", color=NAVY)
    ax2.bar(xc, iom_c, bw, label="IOM", color=BLUE)
    ax2.bar(xc + bw, idl_c, bw, label="IDL", color=GOLD)
    ax2.axhline(0, color=DARK_GREY, linewidth=0.8)
    ax2.set_xticks(xc)
    ax2.set_xticklabels(cp_lbls, fontsize=8.8)
    ax2.set_ylabel("Comparable Sales YoY (%)", fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Historical Comparable Store Sales by Segment", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8.5)
    style_axes(ax2)
    fig.suptitle("Figure 8 — Global Systemwide Sales Trajectory & Segment Comparable Sales Cycles", fontsize=12, fontweight="bold", y=1.01)
    finalize_chart(fig, "chart_08_systemwide_sales_and_comps.png", "FY2023–FY2025 Form 10-Ks, Q3 2026 Ex. 99.1; FY26E–FY30E Base Case [ASSUMPTION].")
    generated.append(("chart_08_systemwide_sales_and_comps.png", "Figure 8", "Systemwide Sales & Historical Comparable Sales", "10-Ks, Q3 26 Ex. 99.1 & Model"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Margin & GAAP Operating (EBIT) Margin Trajectory
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in get_row(ws_is, 17)]
    om = [v * 100 for v in get_row(ws_is, 25)]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", linewidth=2.3, label="Gross Margin (Restaurant Margin + Other %)")
    ax.plot(x, om, color=BLUE, marker="s", linewidth=2.3, label="GAAP Operating Margin (EBIT %, SBC Expensed)")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.text(3.62, 62.5, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY, style="italic")
    for i, (g_v, o_v) in enumerate(zip(gm, om)):
        ax.text(i, g_v + 0.9, f"{g_v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, o_v - 2.3, f"{o_v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=BLUE)
    ax.set_ylim(35, 66)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Total Revenue)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 10 — Profitability Profile: Gross Margin & GAAP Operating Margin Expansion (FY22A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    style_axes(ax)
    finalize_chart(fig, "chart_10_gross_and_ebit_margins.png", "FY2023–FY2025 Form 10-Ks; FY2026E–FY2030E Income Statement Model [ASSUMPTION].")
    generated.append(("chart_10_gross_and_ebit_margins.png", "Figure 10", "Gross Margin & GAAP Operating Margin Expansion", "Income Statement & 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBITDA ($M, SBC Expensed) & EBITDA Margin (%)
    # -------------------------------------------------------------------------
    ebitda = get_row(ws_is, 42)
    ebitda_m = [v * 100 for v in get_row(ws_is, 43)]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    bars = ax1.bar(x, ebitda, width=0.58, color=[NAVY if i < 4 else BLUE for i in range(len(ann_labels))], alpha=0.9, label="GAAP EBITDA ($M; SBC Expensed)")
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    for b, v in zip(bars, ebitda):
        ax1.text(b.get_x() + b.get_width()/2, v + 300, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, max(ebitda) * 1.22)
    ax1.set_ylabel("GAAP EBITDA ($M)", fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right")
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=GOLD, marker="D", linewidth=2.2, label="EBITDA Margin (%)")
    for i, m in enumerate(ebitda_m):
        ax2.text(i, m + 0.7, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#9C6B00")
    ax2.set_ylim(42, 66)
    ax2.set_ylabel("EBITDA Margin (%)", fontweight="bold", color="#9C6B00")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 11 — GAAP EBITDA ($M, SBC Strictly Expensed) & Margin Progression (FY22A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finalize_chart(fig, "chart_11_ebitda_and_margin.png", "FY2023–FY2025 Form 10-Ks; FY2026E–FY2030E Base Case Model [ASSUMPTION].")
    generated.append(("chart_11_ebitda_and_margin.png", "Figure 11", "GAAP EBITDA & EBITDA Margin", "Income Statement & 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx, Levered FCF & FCF Conversion
    # -------------------------------------------------------------------------
    cfo = get_row(ws_cf, 12)
    capex = [-v for v in get_row(ws_cf, 16)]
    fcf = get_row(ws_cf, 30)
    fcf_conv = [v * 100 for v in get_row(ws_cf, 32)]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    bw = 0.26
    ax1.bar(x - bw, cfo, bw, label="Operating Cash Flow (CFO)", color=NAVY)
    ax1.bar(x, fcf, bw, label="Levered Free Cash Flow (FCF)", color=BLUE)
    ax1.bar(x + bw, capex, bw, label="Capital Expenditures (CapEx)", color=GOLD)
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax1.set_ylim(0, max(cfo) * 1.22)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax1.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_conv, color=GREEN, marker="o", linewidth=2.0, linestyle="--", label="FCF / Net Income Conversion (%)")
    for i in [0, 3, 4, 8]:
        ax2.text(i, fcf_conv[i] + 2.2, f"{fcf_conv[i]:.0f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.set_ylim(55, 118)
    ax2.set_ylabel("FCF Conversion (% of NI)", fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 12 — Cash Flow Engine: CFO, Peak Unit-Growth CapEx ($3.7B), FCF & Conversion", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.3, ncol=2)
    finalize_chart(fig, "chart_12_fcf_capex_conversion.png", "FY2023–FY2025 Form 10-Ks; FY2026E–FY2030E Cash Flow Statement Model [ASSUMPTION].")
    generated.append(("chart_12_fcf_capex_conversion.png", "Figure 12", "CFO, CapEx, FCF & Conversion %", "Cash Flow Statement & 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 13: GAAP Diluted EPS & 50-Year Dividend King DPS Progression
    # -------------------------------------------------------------------------
    eps = get_row(ws_is, 37)
    dps = get_row(ws_is, 38)
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    bw = 0.36
    b1 = ax.bar(x - bw/2, eps, bw, label="GAAP Diluted EPS ($)", color=NAVY)
    b2 = ax.bar(x + bw/2, dps, bw, label="Annual Dividend per Share ($ — 50-Yr Dividend King)", color=GOLD)
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    for b, v in zip(b1, eps):
        ax.text(b.get_x() + b.get_width()/2, v + 0.3, f"${v:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    for b, v in zip(b2, dps):
        ax.text(b.get_x() + b.get_width()/2, v + 0.3, f"${v:.2f}", ha="center", va="bottom", fontsize=7.5, color="#8A5E00")
    ax.set_ylim(0, max(eps) * 1.18)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right")
    ax.set_ylabel("Per Share ($)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_title("Figure 13 — Earnings Compounding (7.9% EPS CAGR) & 50-Year Dividend King Payout Trajectory", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    style_axes(ax)
    finalize_chart(fig, "chart_13_eps_and_dividend_king.png", "FY2023–FY2025 Form 10-Ks, Q3 2026 Ex. 99.1; FY26E–FY30E Base Case [ASSUMPTION].")
    generated.append(("chart_13_eps_and_dividend_king.png", "Figure 13", "Diluted EPS & Dividend King Progression", "Income Statement & 10-Ks"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Financial Trajectory Comparison
    # -------------------------------------------------------------------------
    # Verified directly from our 3-case Excel recalculation runs
    sc_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs = np.arange(len(sc_yrs))
    rev_bear = [26885, 27541, 27839, 28207, 28657, 29122]
    rev_base = [26885, 28037, 29233, 30529, 31841, 33161]
    rev_bull = [26885, 28335, 30159, 32073, 33989, 35910]
    eb_bear = [14592, 14929, 15222, 15627, 16103, 16620]
    eb_base = [14592, 15525, 16564, 17698, 18828, 19957]
    eb_bull = [14592, 15858, 17366, 18955, 20523, 22066]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    ax1.plot(xs, rev_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull Case ($35.9B FY30E)")
    ax1.plot(xs, rev_base, color=NAVY, marker="o", linewidth=2.4, label="Base Case ($33.2B FY30E)")
    ax1.plot(xs, rev_bear, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear Case ($29.1B FY30E)")
    ax1.fill_between(xs, rev_bear, rev_bull, color=PALE_BLUE, alpha=0.22)
    ax1.set_xticks(xs); ax1.set_xticklabels(sc_yrs)
    ax1.set_ylabel("Consolidated Revenue ($M)", fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Revenue Scenarios (FY25A–FY30E)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.3)
    style_axes(ax1)

    ax2.plot(xs, eb_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull Case ($22.1B FY30E)")
    ax2.plot(xs, eb_base, color=NAVY, marker="o", linewidth=2.4, label="Base Case ($20.0B FY30E)")
    ax2.plot(xs, eb_bear, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear Case ($16.6B FY30E)")
    ax2.fill_between(xs, eb_bear, eb_bull, color=PALE_BLUE, alpha=0.22)
    ax2.set_xticks(xs); ax2.set_xticklabels(sc_yrs)
    ax2.set_ylabel("GAAP EBITDA ($M)", fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("GAAP EBITDA Scenarios (FY25A–FY30E)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.3)
    style_axes(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating Fan (Case 1 / 2 / 3)", fontsize=12, fontweight="bold", y=1.01)
    finalize_chart(fig, "chart_14_scenario_comparison_rev_ebit.png", "MCD_Financial_Model_2026-11-30.xlsx (Scenarios tab toggled across Cases 1, 2, and 3) [ASSUMPTION].")
    generated.append(("chart_14_scenario_comparison_rev_ebit.png", "Figure 14", "Bear / Base / Bull Revenue & EBITDA Fan", "Scenarios Tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Capital Allocation & Leverage Profile
    # -------------------------------------------------------------------------
    divs = [-v for v in get_row(ws_cf, 22)]
    buyb = [-v for v in get_row(ws_cf, 21)]
    nd_eb = get_row(ws_bs, 46)
    tot_lev = get_row(ws_bs, 47)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    ax1.bar(x, capex, width=0.58, label="CapEx", color=GOLD)
    ax1.bar(x, divs, width=0.58, bottom=capex, label="Dividends Paid", color=NAVY)
    bot_c = [a + b for a, b in zip(capex, divs)]
    ax1.bar(x, buyb, width=0.58, bottom=bot_c, label="Share Repurchases", color=LIGHT_BLUE)
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=0.9)
    ax1.set_xticks(x); ax1.set_xticklabels([l.replace("FY20", "'") for l in ann_labels], fontsize=8.5)
    ax1.set_ylabel("Capital Deployed ($M)", fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Annual Capital Deployment ($M)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.3)
    style_axes(ax1)

    ax2.plot(x, nd_eb, color=NAVY, marker="o", linewidth=2.2, label="Net Financial Debt / EBITDA (x)")
    ax2.plot(x, tot_lev, color=GREY, marker="s", linewidth=1.8, linestyle="--", label="Net Debt + ASC 842 Leases / EBITDA (x)")
    ax2.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=0.9)
    for i in [0, 3, 8]:
        ax2.text(i, nd_eb[i] - 0.25, f"{nd_eb[i]:.2f}x", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax2.text(i, tot_lev[i] + 0.12, f"{tot_lev[i]:.2f}x", ha="center", fontsize=8, color=DARK_GREY)
    ax2.set_ylim(1.5, 4.8)
    ax2.set_xticks(x); ax2.set_xticklabels([l.replace("FY20", "'") for l in ann_labels], fontsize=8.5)
    ax2.set_ylabel("Leverage Ratio (x EBITDA)", fontweight="bold")
    ax2.set_title("De-Leveraging Trajectory (Financial Debt vs. Leases)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8.0)
    style_axes(ax2)
    fig.suptitle("Figure 15 — Capital Allocation Discipline & Balance Sheet Leverage Profile", fontsize=12, fontweight="bold", y=1.01)
    finalize_chart(fig, "chart_15_capital_allocation_and_leverage.png", "FY2023–FY2025 Form 10-Ks; FY2026E–FY2030E CF & Balance Sheet Model [ASSUMPTION].")
    generated.append(("chart_15_capital_allocation_and_leverage.png", "Figure 15", "Capital Allocation & Leverage Profile", "CF & Balance Sheet Tabs"))

    # -------------------------------------------------------------------------
    # CHART 16: Long-Term Debt Maturity Schedule (FY2025 10-K + Nov 17 2026 MTNs)
    # -------------------------------------------------------------------------
    mat_yrs = ["2026*", "2027", "2028", "2029", "2030", "2031+\n(Incl. Nov '26\n$1.2B MTNs)"]
    mat_vals = [0, 3201, 5166, 3637, 3011, 25130 + 1200]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    bars = ax.bar(mat_yrs, mat_vals, width=0.55, color=[LIGHT_GREY, BLUE, BLUE, BLUE, BLUE, NAVY])
    for b, v in zip(bars, mat_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 500, f"${v:,.0f}M" if v > 0 else "$0M*", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 31000)
    ax.set_ylabel("Principal Maturities ($M)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 16 — Long-Term Financial Debt Maturity Ladder (Excl. $14.7B ASC 842 Leases)", fontsize=11.5, fontweight="bold", pad=12)
    ax.text(0.02, 0.85, "*2026 short-term maturities ($1.5B) reclassified to 2028 via $4.0B credit line.\nNov 17, 2026 issuance: $600M 5.20% 2031s + $600M 5.60% 2036s.",
            transform=ax.transAxes, fontsize=8.5, bbox=dict(boxstyle="round,pad=0.4", facecolor="#F2F2F2", edgecolor="#BFBFBF"))
    style_axes(ax)
    finalize_chart(fig, "chart_16_debt_maturity_schedule.png", "FY2025 Form 10-K Debt Financing Footnote (p. 61) & Form 8-K filed 2026-11-17.")
    generated.append(("chart_16_debt_maturity_schedule.png", "Figure 16", "Long-Term Debt Maturity Ladder", "FY2025 10-K & Nov 2026 8-K"))

    # -------------------------------------------------------------------------
    # CHART 18: Competitive Benchmarking Scatter — EBITDA Margin vs NTM Rev Growth
    # -------------------------------------------------------------------------
    p_rows = list(range(6, 14)) + [21]
    tks = [ws_comp.cell(r, 2).value for r in p_rows]
    emgns = [float(ws_comp.cell(r, 8).value) * 100 for r in p_rows]
    ngrw = [float(ws_comp.cell(r, 9).value) * 100 for r in p_rows]
    ev_eb = [float(ws_comp.cell(r, 11).value) for r in p_rows]

    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    for tk, g_v, m_v, mult in zip(tks, ngrw, emgns, ev_eb):
        is_mcd = (tk == "MCD")
        ax.scatter(g_v, m_v, s=360 if is_mcd else 160, color=RED if is_mcd else NAVY, alpha=0.9 if is_mcd else 0.78, edgecolors="white", linewidth=1.2, zorder=5 if is_mcd else 3)
        dx, dy = (0.35, -2.5) if tk in ("SBUX", "DRI") else (0.35, 1.0)
        if tk == "MCD":
            dx, dy = 0.45, -1.0
        ax.annotate(f"{tk} ({mult:.1f}x)", (g_v, m_v), xytext=(g_v + dx, m_v + dy),
                    fontsize=9 if is_mcd else 8.5, fontweight="bold" if is_mcd else "normal", color=RED if is_mcd else DARK_GREY)
    ax.axvline(np.median(ngrw[:-1]), color=GREY, linestyle=":", linewidth=1.0, label=f"Peer Median NTM Growth ({np.median(ngrw[:-1]):.1f}%)")
    ax.axhline(np.median(emgns[:-1]), color=BLUE, linestyle=":", linewidth=1.0, label=f"Peer Median EBITDA Margin ({np.median(emgns[:-1]):.1f}%)")
    ax.set_xlim(0, 20.5)
    ax.set_ylim(10, 62)
    ax.set_xlabel("NTM Consensus / Model Revenue Growth (%)", fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 18 — Global QSR Competitive Positioning: EBITDA Margin vs. Revenue Growth (Label: EV/EBITDA)", fontsize=11, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    finalize_chart(fig, "chart_18_competitive_margin_vs_growth.png", "Comparable Companies tab; Yahoo Finance market data as of 2026-11-27; MCD per Model.")
    generated.append(("chart_18_competitive_margin_vs_growth.png", "Figure 18", "Peer Positioning: EBITDA Margin vs. Revenue Growth", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)
    # -------------------------------------------------------------------------
    g_vals = [float(ws_dcf.cell(64, c).value) * 100 for c in range(3, 8)]
    w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(65, 70)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(65, 70)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied Share Price ($/share)"},
        linewidths=0.8, linecolor="white", annot_kws={"size": 10, "weight": "bold"}, ax=ax
    )
    # Highlight Base center cell (row 2, col 2) with thick navy border
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title(f"Figure 28 — Perpetuity DCF Sensitivity Matrix ($/sh) | Center Base: ${perp_px:.2f} vs. Current ${curr_px:.2f}", fontsize=11, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finalize_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "MCD_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid C65:G69; EOY t=5.0).")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 ⭐", "DCF 5×5 Sensitivity Heatmap (WACC × g)", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall ($B)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C39"].value) / 1000.0
    pv_tv = float(ws_dcf["C41"].value) / 1000.0
    ev_dcf = float(ws_dcf["C42"].value) / 1000.0
    debt_b = -float(ws_dcf["C13"].value) / 1000.0
    cash_b = float(ws_dcf["C16"].value) / 1000.0
    eq_b = float(ws_dcf["C49"].value) / 1000.0

    steps = ["PV of 5Y\nUFCFs", "PV of Terminal\nValue (t=5.0)", "Implied\nEnterprise Value", "Less: Gross\nFin. Debt", "Plus: Cash &\nEquivalents", "Implied\nEquity Value"]
    vals_wf = [pv_ufcf, pv_tv, ev_dcf, debt_b, cash_b, eq_b]
    bottoms = [0, pv_ufcf, 0, ev_dcf + debt_b, ev_dcf + debt_b, 0]
    heights = [pv_ufcf, pv_tv, ev_dcf, abs(debt_b), cash_b, eq_b]
    c_wf = [BLUE, LIGHT_BLUE, NAVY, RED, GREEN, GOLD]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    bars = ax.bar(steps, heights, bottom=bottoms, width=0.55, color=c_wf, alpha=0.92, edgecolor="white")
    for idx_b, (b, v, bot, h) in enumerate(zip(bars, vals_wf, bottoms, heights)):
        y_pos = bot + h + 4.5
        lbl = f"${v:,.1f}B" if v >= 0 else f"-${abs(v):,.1f}B"
        if idx_b == 5:
            lbl += f"\n(${perp_px:.2f}/sh)"
        ax.text(b.get_x() + b.get_width()/2, y_pos, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, ev_dcf * 1.22)
    ax.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 29 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($B & $/share)", fontsize=11.5, fontweight="bold", pad=12)
    style_axes(ax)
    finalize_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", "MCD_Financial_Model_2026-11-30.xlsx (DCF tab; 708.7M TSM diluted shares; excl. ASC 842 leases).")
    generated.append(("chart_29_dcf_value_bridge_waterfall.png", "Figure 29", "DCF Enterprise-to-Equity Value Bridge", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Bar Chart (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    fpe = [float(ws_comp.cell(r, 12).value) for r in p_rows]
    med_eb = float(ws_comp["K17"].value)
    med_pe = float(ws_comp["L17"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
    ord1 = np.argsort(ev_eb)
    tks1 = [tks[i] for i in ord1]
    v1 = [ev_eb[i] for i in ord1]
    c1 = [RED if t == "MCD" else NAVY for t in tks1]
    ax1.barh(tks1, v1, color=c1, alpha=0.88)
    ax1.axvline(med_eb, color=GOLD, linestyle="--", linewidth=1.6, label=f"Peer Median ({med_eb:.1f}x)")
    for i, val in enumerate(v1):
        ax1.text(val + 0.4, i, f"{val:.1f}x", va="center", fontsize=8.5, fontweight="bold" if tks1[i]=="MCD" else "normal")
    ax1.set_xlim(0, max(v1) * 1.18)
    ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / LTM EBITDA vs. Peer Median", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax1)

    ord2 = np.argsort(fpe)
    tks2 = [tks[i] for i in ord2]
    v2 = [fpe[i] for i in ord2]
    c2 = [RED if t == "MCD" else BLUE for t in tks2]
    ax2.barh(tks2, v2, color=c2, alpha=0.88)
    ax2.axvline(med_pe, color=GOLD, linestyle="--", linewidth=1.6, label=f"Peer Median ({med_pe:.1f}x)")
    for i, val in enumerate(v2):
        ax2.text(val + 0.5, i, f"{val:.1f}x", va="center", fontsize=8.5, fontweight="bold" if tks2[i]=="MCD" else "normal")
    ax2.set_xlim(0, max(v2) * 1.18)
    ax2.set_xlabel("Forward P/E (NTM, x)", fontweight="bold")
    ax2.set_title("Forward P/E vs. Peer Median", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax2)
    fig.suptitle("Figure 31 — Trading Multiples Comparison: MCD Discounts Peer Medians Despite 55.1% EBITDA Margin", fontsize=11.5, fontweight="bold", y=1.01)
    finalize_chart(fig, "chart_31_peer_multiples_bar.png", "Comparable Companies tab; Yahoo Finance (2026-11-27); MCD on financial-debt EV & FY27E EPS.")
    generated.append(("chart_31_peer_multiples_bar.png", "Figure 31", "Peer EV/EBITDA & Forward P/E Comparison", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Institutional Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [6, 7, 8, 9, 10]
    ff_methods = [
        "DCF — Perpetuity Growth\n(50% Wt | 7.27% WACC, 2.75% g)",
        "DCF — Exit EV/EBITDA\n(20% Wt | 15.5x–17.5x FY30E)",
        "Trading Comps — EV/EBITDA\n(15% Wt | FY27E EBITDA)",
        "Trading Comps — Forward P/E\n(15% Wt | FY27E EPS)",
        "52-Week Trading Range\n(0% Wt | Market Reference)",
        "Bear / Base / Bull Scenarios\n(Prob-Weighted: $310.86)",
    ]
    ff_lows = [float(ws_val.cell(r, 2).value) for r in ff_rows] + [236.05]
    ff_bases = [float(ws_val.cell(r, 3).value) for r in ff_rows] + [312.70]
    ff_highs = [float(ws_val.cell(r, 4).value) for r in ff_rows] + [380.14]

    # Reverse order so Perpetuity DCF is at top
    ff_methods = ff_methods[::-1]
    ff_lows = ff_lows[::-1]
    ff_bases = ff_bases[::-1]
    ff_highs = ff_highs[::-1]

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    yp = np.arange(len(ff_methods))
    ff_colors = [GOLD, GREY, LIGHT_BLUE, LIGHT_BLUE, BLUE, NAVY]
    for i, (m, lo, ba, hi) in enumerate(zip(ff_methods, ff_lows, ff_bases, ff_highs)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=ff_colors[i], alpha=0.84)
        ax.scatter(ba, i, color="white", edgecolor="black", s=55, zorder=5)
        ax.text(lo - 4, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 4, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK_GREY)

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f}")
    ax.axvline(target_px, color="black", linestyle="-", linewidth=2.0, label=f"12M Price Target: ${target_px:.2f} (+10.7% | HOLD)")
    ax.set_xlim(185, 455)
    ax.set_yticks(yp)
    ax.set_yticklabels(ff_methods, fontsize=9)
    ax.set_xlabel("Implied Equity Value Per Share ($)", fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_title("Figure 32 — McDonald's (MCD) Valuation Football Field & 12-Month Price Target Summary", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=9)
    style_axes(ax)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35)
    ax.grid(axis="y", visible=False)
    finalize_chart(fig, "chart_32_valuation_football_field.png", "MCD_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Market Price as of 2026-11-27.")
    generated.append(("chart_32_valuation_football_field.png", "Figure 32 ⭐", "Valuation Football Field", "Valuation Summary Tab"))

    # Write chart_index.txt
    idx_lines = [
        "McDONALD'S CORPORATION (NYSE: MCD) — CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($282.62) | Target: $313.00 (HOLD)",
        f"Total Charts Generated: {len(generated)} (including all 4 Core Priority Charts)",
        "=" * 92,
        "",
        "GENERATED CHARTS:",
    ]
    for fn, fig_n, title, src in generated:
        sz_kb = (OUT_DIR / fn).stat().st_size / 1024
        idx_lines.append(f"  - {fn:<48s} | {fig_n:<12s} | {title} ({sz_kb:.0f} KB) [Source: {src}]")

    idx_lines += [
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (NO FABRICATION):",
        "  - Customer Cohort / Retention Charts (chart_09, chart_19, chart_20): Omitted — McDonald's does not",
        "    disclose individual loyalty cohort retention curves or LTV/CAC metrics in SEC Form 10-K/10-Q filings.",
        "  - Precedent M&A Transaction Multiples: Omitted — At $239B EV, strategic M&A is non-applicable (0% weight).",
        "  - Historical Multiples Time Series (chart_34): Omitted — Full 5Y historical forward consensus P/E series",
        "    unavailable via public free feeds without institutional MCP.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(generated)} charts at 300 DPI in {OUT_DIR}")


if __name__ == "__main__":
    main()
