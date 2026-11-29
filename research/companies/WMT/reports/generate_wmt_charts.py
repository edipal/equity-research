#!/usr/bin/env python3
"""
Task 4: Generate 19 publication-grade 300 DPI PNG charts for Walmart Inc. (NASDAQ: WMT)
reading live recalculated values directly from WMT_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified primary SEC/market data.
"""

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

MODEL_PATH = Path("research/companies/WMT/models/WMT_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("research/companies/WMT/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
GREEN = "#4E8F3D"
AMBER = "#D97706"
CRIMSON = "#C00000"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def style_ax(ax, title, ylabel="", xlabel=""):
    ax.set_title(title, fontsize=12.5, fontweight="bold", color="#111111", pad=12, loc="left")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=10, fontweight="bold", color="#222222")
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=10, fontweight="bold", color="#222222")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(colors="#333333", labelsize=9)


def save_fig(fig, fname: str, source: str):
    fig.text(0.015, 0.01, f"Source: {source}", fontsize=8, style="italic", color=SLATE)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    out = OUT_DIR / fname
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual cols: FY24A (3), FY25A (4), FY26A (5), FY27E (7), FY28E (8), FY29E (9), FY30E (10), FY31E (11)
    ann_cols = [3, 4, 5, 7, 8, 9, 10, 11]
    ann_labels = [ws_is.cell(5, c).value for c in ann_cols]

    def get_row(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value) for c in cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M Monthly, Dec 2024 - Nov 2026)
    # -------------------------------------------------------------------------
    months = [
        "Dec-24", "Jan-25", "Feb-25", "Mar-25", "Apr-25", "May-25",
        "Jun-25", "Jul-25", "Aug-25", "Sep-25", "Oct-25", "Nov-25",
        "Dec-25", "Jan-26", "Feb-26", "Mar-26", "Apr-26", "May-26",
        "Jun-26", "Jul-26", "Aug-26", "Sep-26", "Oct-26", "Nov-26"
    ]
    # Exact verified monthly real closing prices from Digrin / Walmart IR (Nov 27, 2026 = $133.13)
    wmt_px = [
        90.35, 98.16, 98.61, 87.79, 97.25, 98.72,
        97.78, 97.98, 96.98, 103.06, 101.18, 110.51,
        111.41, 119.14, 127.95, 124.28, 131.93, 115.75,
        113.26, 111.20, 104.87, 103.92, 123.51, 133.13
    ]
    current_px = float(ws_dcf["C8"].value)
    target_px = float(ws_val["C15"].value)

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(months))
    ax.plot(x, wmt_px, color=NAVY, linewidth=2.4, marker="o", markersize=4, label="WMT Monthly Close ($)")
    ax.fill_between(x, wmt_px, min(wmt_px) - 8, color=SKY, alpha=0.14)
    ax.axhline(target_px, color=CRIMSON, linestyle="--", linewidth=1.6, label=f"12M Price Target: ${target_px:.2f} (SELL)")
    ax.axhline(135.16, color=SLATE, linestyle=":", linewidth=1.0, label="52W High: USD 135.16 | 52W Low: USD 98.88")
    ax.annotate(f"Current: ${current_px:.2f}\n(Nov 27, 2026)", xy=(23, current_px), xytext=(17.5, 137.0),
                fontsize=8.8, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.2))
    ax.annotate("Nasdaq Transfer\n(Dec 2025)", xy=(12, 111.41), xytext=(9.2, 124.5),
                fontsize=8, color=STEEL, arrowprops=dict(arrowstyle="->", color=STEEL, lw=1.0))
    ax.annotate("CEO Transition\n(Feb 2026)", xy=(14, 127.95), xytext=(12.2, 138.0),
                fontsize=8, color=GREEN, arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.0))
    ax.set_xticks(x[::2])
    ax.set_xticklabels(months[::2], rotation=35, ha="right")
    ax.set_ylim(82, 145)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_ax(ax, "Figure 1 — Walmart Inc. (NASDAQ: WMT) 24-Month Stock Price Performance", "Share Price (USD)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    save_fig(fig, "chart_01_stock_price_performance.png", "Walmart Investor Relations, Digrin Historical Data (as of Nov 27, 2026), Draft Model.")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Walmart IR / Digrin monthly closes (Dec 2024–Nov 27, 2026)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Total Revenue & YoY Growth (FY24A-FY31E)
    # -------------------------------------------------------------------------
    rev_b = [v / 1000.0 for v in get_row(ws_is, 8)]
    rev_g = [None] + [float(ws_is.cell(9, c).value) * 100 for c in ann_cols[1:]]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(ann_labels))
    bar_colors = [NAVY if i < 3 else STEEL for i in range(len(ann_labels))]
    bars = ax1.bar(x, rev_b, width=0.58, color=bar_colors, alpha=0.9, label="Total Revenues ($B)")
    for b, val in zip(bars, rev_b):
        ax1.text(b.get_x() + b.get_width() / 2, val + 12, f"${val:.0f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.text(2.6, 955, "Projected [ASSUMPTION] →", fontsize=8.5, color=SLATE, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    ax1.set_ylim(0, 1030)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Figure 2 — Consolidated Total Revenues & YoY Growth (FY2024A–FY2031E)", "Total Revenues ($ Billions)")

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=AMBER, linewidth=2.3, marker="s", markersize=5.5, label="YoY Growth (%)")
    for xi, g in zip(x[1:], rev_g[1:]):
        ax2.text(xi, g + 0.35, f"{g:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 10)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Walmart FY2026 Form 10-K (filed Mar 13, 2026), Q3 FY2027 Form 8-K, Draft Financial Model [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Operating Segment (Stacked Area)
    # -------------------------------------------------------------------------
    us_ns = [v / 1000.0 for v in get_row(ws_rev, 6)]
    intl_ns = [v / 1000.0 for v in get_row(ws_rev, 8)]
    sams_ns = [v / 1000.0 for v in get_row(ws_rev, 10)]

    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    x = np.arange(len(ann_labels))
    ax.stackplot(x, us_ns, intl_ns, sams_ns,
                 labels=["Walmart U.S. Net Sales", "Walmart International Net Sales", "Sam's Club U.S. Net Sales"],
                 colors=[NAVY, STEEL, GREEN], alpha=0.88)
    ax.axvline(2.0, color="#222222", linestyle="--", linewidth=1.2)
    ax.text(2.12, 875, "FY27E–FY31E Projected [ASSUMPTION] →", fontsize=8.5, fontweight="bold", color="#222222")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 960)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 3 — Consolidated Net Sales by Operating Segment (FY2024A–FY2031E)", "Net Sales ($ Billions)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Walmart FY2026 Form 10-K Note 11, Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core)", "Revenue Model tab — Segment Net Sales (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    geo_us = [v / 1000.0 for v in get_row(ws_rev, 25)]
    geo_intl = [v / 1000.0 for v in get_row(ws_rev, 26)]

    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    x = np.arange(len(ann_labels))
    ax.bar(x, geo_us, width=0.58, color=NAVY, label="United States (Walmart U.S. + Sam's Club)")
    ax.bar(x, geo_intl, width=0.58, bottom=geo_us, color=SKY, label="International (18 Countries)")
    for i in range(len(ann_labels)):
        tot = geo_us[i] + geo_intl[i]
        intl_pct = geo_intl[i] / tot * 100
        ax.text(i, tot + 12, f"${tot:.0f}B\n({intl_pct:.1f}% Intl)", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#222222")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 1020)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 4 — Consolidated Net Sales by Geography (FY2024A–FY2031E)", "Net Sales ($ Billions)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Walmart FY2026 Form 10-K Note 11, Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core)", "Revenue Model tab — U.S. vs. International (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 05: Walmart U.S. Audited Merchandise Category Mix (FY24A-FY26A)
    # -------------------------------------------------------------------------
    cats = ["Grocery", "General Merchandise", "Health & Wellness", "Other"]
    c24 = [264.2, 114.0, 54.9, 8.7]
    c25 = [276.0, 113.9, 62.1, 10.4]
    c26 = [285.5, 115.1, 69.5, 12.9]

    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    x = np.arange(len(cats))
    w = 0.25
    b1 = ax.bar(x - w, c24, w, label="FY2024A", color=SKY)
    b2 = ax.bar(x, c25, w, label="FY2025A", color=STEEL)
    b3 = ax.bar(x + w, c26, w, label="FY2026A", color=NAVY)
    for b, v in zip(b3, c26):
        ax.text(b.get_x() + b.get_width() / 2, v + 4, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(cats)
    ax.set_ylim(0, 325)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 5 — Walmart U.S. Net Sales by Merchandise Category (FY2024A–FY2026A)", "Net Sales ($ Billions)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    save_fig(fig, "chart_05_wmt_us_merchandise_mix.png", "Walmart FY2026 Form 10-K Note 11 (Disaggregated Revenues), filed Mar 13, 2026.")
    chart_log.append(("chart_05_wmt_us_merchandise_mix.png", "Company 101 — Products", "FY2026 Form 10-K Note 11"))

    # -------------------------------------------------------------------------
    # CHART 06: Walmart International Net Sales by Market (FY24A-FY26A)
    # -------------------------------------------------------------------------
    mkts = ["Mexico & Central\nAmerica (Walmex)", "China\n(incl. Sam's Club)", "Canada", "Other (Flipkart,\nChile, Africa)"]
    m24 = [49.7, 17.0, 22.6, 25.3]
    m25 = [52.0, 20.0, 23.0, 26.9]
    m26 = [52.5, 24.6, 23.7, 29.6]

    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    x = np.arange(len(mkts))
    w = 0.25
    ax.bar(x - w, m24, w, label="FY2024A", color=SKY)
    ax.bar(x, m25, w, label="FY2025A", color=STEEL)
    b3 = ax.bar(x + w, m26, w, label="FY2026A", color=NAVY)
    cagrs = ["+2.7% CAGR", "+20.3% CAGR", "+2.4% CAGR", "+8.2% CAGR"]
    for b, v, cg in zip(b3, m26, cagrs):
        ax.text(b.get_x() + b.get_width() / 2, v + 1.2, f"${v:.1f}B\n({cg})", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(mkts)
    ax.set_ylim(0, 64)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 6 — Walmart International Net Sales by Market (FY2024A–FY2026A)", "Net Sales ($ Billions)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    save_fig(fig, "chart_06_international_markets_mix.png", "Walmart FY2026 Form 10-K Note 11 (Disaggregated Revenues), filed Mar 13, 2026.")
    chart_log.append(("chart_06_international_markets_mix.png", "Company 101 — International", "FY2026 Form 10-K Note 11"))

    # -------------------------------------------------------------------------
    # CHART 07: Omnichannel & High-Margin Ecosystem Flywheel (eComm & Ads/Membership)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    yrs3 = ["FY2024A", "FY2025A", "FY2026A"]
    x3 = np.arange(3)
    ec_us = [65.4, 79.3, 99.6]
    ec_intl = [24.8, 29.5, 35.8]
    ec_sams = [9.9, 12.1, 15.0]
    ax1.bar(x3, ec_us, width=0.52, color=NAVY, label="Walmart U.S.")
    ax1.bar(x3, ec_intl, width=0.52, bottom=ec_us, color=STEEL, label="International")
    ax1.bar(x3, ec_sams, width=0.52, bottom=np.array(ec_us) + np.array(ec_intl), color=GREEN, label="Sam's Club")
    for i, tot in enumerate([100.1, 120.9, 150.4]):
        ax1.text(i, tot + 3, f"${tot:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
    ax1.set_xticks(x3)
    ax1.set_xticklabels(yrs3)
    ax1.set_ylim(0, 175)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Global eCommerce Net Sales ($B)", "eCommerce Sales ($B)")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)

    # Right panel: Membership & Other Income trajectory (FY24A-FY31E) + Global Ads callout
    mem_b = [v / 1000.0 for v in get_row(ws_rev, 14)]
    xm = np.arange(len(ann_labels))
    bars2 = ax2.bar(xm, mem_b, width=0.58, color=[GREEN if i < 3 else "#70AD47" for i in range(len(ann_labels))])
    for b, v in zip(bars2, mem_b):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.25, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax2.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax2.set_xticks(xm)
    ax2.set_xticklabels([l.replace("FY20", "'") for l in ann_labels])
    ax2.set_ylim(0, 14.2)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax2, "Membership & Other Income ($B)", "USD Billions")
    ax2.text(0.05, 11.8, "Global Ads: $6.4B FY26 (+46%)\nQ3 FY27 U.S. Ads: +37% YoY", fontsize=8.2,
             bbox=dict(boxstyle="round,pad=0.35", facecolor="#EDF2F8", edgecolor=STEEL))
    fig.suptitle("Figure 7 — Walmart High-Margin Digital & Membership Flywheel", fontsize=12.5, fontweight="bold", x=0.02, ha="left", y=0.99)
    save_fig(fig, "chart_07_ecommerce_and_advertising_flywheel.png", "Walmart FY2026 Form 10-K Note 11, Q4 FY26 & Q3 FY27 Releases, Draft Model [ASSUMPTION].")
    chart_log.append(("chart_07_ecommerce_and_advertising_flywheel.png", "Company 101 — Ecosystem", "FY26 10-K Note 11 & Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 08: Gross Margin (% Net Sales) vs OSG&A (% Total Rev)
    # -------------------------------------------------------------------------
    gm_pct = [v * 100 for v in get_row(ws_is, 12)]
    sga_pct = [v * 100 for v in get_row(ws_is, 14)]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(ann_labels))
    ax.plot(x, gm_pct, color=NAVY, linewidth=2.5, marker="o", markersize=6, label="Gross Profit Rate (% of Net Sales)")
    ax.plot(x, sga_pct, color=AMBER, linewidth=2.5, marker="s", markersize=6, label="OSG&A Rate (% of Total Revenues)")
    for i in range(len(ann_labels)):
        ax.text(i, gm_pct[i] + 0.18, f"{gm_pct[i]:.2f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, sga_pct[i] - 0.35, f"{sga_pct[i]:.2f}%", ha="center", va="top", fontsize=8, fontweight="bold", color=AMBER)
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.text(2.6, 25.6, "Projected [ASSUMPTION] →", fontsize=8.5, color=SLATE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels)
    ax.set_ylim(19.5, 26.2)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    style_ax(ax, "Figure 8 — Gross Margin Expansion & OSG&A Operating Leverage (FY2024A–FY2031E)", "Margin / Expense Ratio (%)")
    ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.8)
    save_fig(fig, "chart_08_gross_margin_and_osga_trajectory.png", "Walmart FY2026 Form 10-K, Draft Financial Model (Income Statement tab) [ASSUMPTION].")
    chart_log.append(("chart_08_gross_margin_and_osga_trajectory.png", "Financial Analysis", "Income Statement tab (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 09: GAAP EBIT & EBITDA ($B) and Margin Expansion
    # -------------------------------------------------------------------------
    ebit_b = [v / 1000.0 for v in get_row(ws_is, 15)]
    ebitda_b = [v / 1000.0 for v in get_row(ws_is, 39)]
    ebit_m = [v * 100 for v in get_row(ws_is, 16)]
    ebitda_m = [v * 100 for v in get_row(ws_is, 40)]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.7))
    x = np.arange(len(ann_labels))
    w = 0.36
    ax1.bar(x - w / 2, ebitda_b, w, color=STEEL, alpha=0.88, label="GAAP EBITDA ($B)")
    ax1.bar(x + w / 2, ebit_b, w, color=NAVY, alpha=0.92, label="GAAP EBIT ($B)")
    for i in range(len(ann_labels)):
        ax1.text(i - w / 2, ebitda_b[i] + 1.0, f"${ebitda_b[i]:.1f}B", ha="center", va="bottom", fontsize=7.5, color=STEEL, fontweight="bold")
        ax1.text(i + w / 2, ebit_b[i] + 1.0, f"${ebit_b[i]:.1f}B", ha="center", va="bottom", fontsize=7.5, color=NAVY, fontweight="bold")
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    ax1.set_ylim(0, 82)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Figure 9 — GAAP EBIT, GAAP EBITDA & Operating Margin Trajectory (FY2024A–FY2031E)", "USD Billions")

    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=GREEN, linewidth=2.2, marker="o", markersize=5, label="EBITDA Margin (%)")
    ax2.plot(x, ebit_m, color=AMBER, linewidth=2.2, marker="s", markersize=5, label="EBIT Margin (%)")
    ax2.set_ylabel("Margin (% of Total Revenues)", fontsize=10, fontweight="bold", color="#222222")
    ax2.set_ylim(2.5, 9.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    save_fig(fig, "chart_09_ebit_and_ebitda_margins.png", "Walmart FY2026 Form 10-K, Draft Financial Model (Income Statement tab) [ASSUMPTION].")
    chart_log.append(("chart_09_ebit_and_ebitda_margins.png", "Financial Analysis", "Income Statement tab (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Diluted EPS, Non-GAAP Adjusted EPS & Dividend/Share
    # -------------------------------------------------------------------------
    gaap_eps = get_row(ws_is, 33)
    adj_eps = get_row(ws_is, 43)
    dps = get_row(ws_is, 34)

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(ann_labels))
    w = 0.34
    b1 = ax.bar(x - w / 2, gaap_eps, w, color=NAVY, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x + w / 2, adj_eps, w, color=SKY, label="Non-GAAP Adjusted EPS ($)")
    ax.plot(x, dps, color=GREEN, linewidth=2.3, marker="D", markersize=5.5, label="Annual Dividend / Share ($)")
    for i in range(len(ann_labels)):
        ax.text(i + w / 2, adj_eps[i] + 0.08, f"${adj_eps[i]:.2f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, dps[i] + 0.10, f"${dps[i]:.2f}", ha="center", va="bottom", fontsize=7.6, color=GREEN, fontweight="bold")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 5.4)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    style_ax(ax, "Figure 10 — Diluted EPS (GAAP & Adjusted) and Annual Dividend Growth (FY2024A–FY2031E)", "USD per Share")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_10_eps_and_dividend_growth.png", "Walmart FY2026 Form 10-K, Q3 FY27 Form 8-K, Draft Financial Model [ASSUMPTION].")
    chart_log.append(("chart_10_eps_and_dividend_growth.png", "Financial Analysis", "Income Statement tab (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 11: Operating Cash Flow, CapEx Intensity & Free Cash Flow Inflection
    # -------------------------------------------------------------------------
    cfo_b = [v / 1000.0 for v in get_row(ws_cf, 13)]
    capex_b = [-v / 1000.0 for v in get_row(ws_cf, 16)]
    fcf_b = [v / 1000.0 for v in get_row(ws_cf, 33)]
    capex_pct = [v * 100 for v in get_row(ws_cf, 36)]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.7))
    x = np.arange(len(ann_labels))
    w = 0.26
    ax1.bar(x - w, cfo_b, w, color=NAVY, label="Operating Cash Flow ($B)")
    ax1.bar(x, capex_b, w, color=CRIMSON, alpha=0.80, label="Capital Expenditures ($B)")
    b3 = ax1.bar(x + w, fcf_b, w, color=GREEN, label="Levered Free Cash Flow ($B)")
    for b, v in zip(b3, fcf_b):
        ax1.text(b.get_x() + b.get_width() / 2, v + 1.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=GREEN)
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    ax1.set_ylim(0, 76)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Figure 11 — Cash Flow Generation, Automation CapEx & FCF Inflection (FY2024A–FY2031E)", "USD Billions")

    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=AMBER, linewidth=2.2, marker="^", markersize=6, linestyle="--", label="CapEx % of Net Sales")
    ax2.set_ylabel("CapEx % of Net Sales", fontsize=10, fontweight="bold", color=AMBER)
    ax2.set_ylim(1.5, 5.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    save_fig(fig, "chart_11_cfo_capex_fcf_bridge.png", "Walmart FY2026 Form 10-K, Q3 FY27 Form 8-K, Cash Flow Statement tab [ASSUMPTION].")
    chart_log.append(("chart_11_cfo_capex_fcf_bridge.png", "Financial Analysis", "Cash Flow Statement tab (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 12: Working Capital Cycle (DSO/DIO/DPO) & Debt vs Cash
    # -------------------------------------------------------------------------
    dso = get_row(ws_bs, 49)
    dio = get_row(ws_bs, 50)
    dpo = get_row(ws_bs, 51)
    gross_debt_b = [v / 1000.0 for v in get_row(ws_bs, 45)]
    cash_b = [v / 1000.0 for v in get_row(ws_bs, 6)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    x = np.arange(len(ann_labels))
    short_lbls = [l.replace("FY20", "'") for l in ann_labels]
    ax1.plot(x, dpo, color=GREEN, lw=2.2, marker="o", label="DPO (Payable Days)")
    ax1.plot(x, dio, color=NAVY, lw=2.2, marker="s", label="DIO (Inventory Days)")
    ax1.plot(x, dso, color=AMBER, lw=2.2, marker="^", label="DSO (Receivable Days)")
    ax1.axvline(2.5, color=SLATE, linestyle="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(short_lbls)
    ax1.set_ylim(0, 52)
    style_ax(ax1, "Working Capital Cycle (Days)", "Days")
    ax1.legend(loc="center right", frameon=True, facecolor="white", fontsize=7.8)

    ax2.bar(x - 0.18, gross_debt_b, 0.36, color=NAVY, label="Gross Debt (ex-Op Leases)")
    ax2.bar(x + 0.18, cash_b, 0.36, color=GREEN, label="Cash & Equivalents")
    ax2.axvline(2.5, color=SLATE, linestyle="--", lw=1.0)
    ax2.set_xticks(x)
    ax2.set_xticklabels(short_lbls)
    ax2.set_ylim(0, 75)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax2, "Gross Debt vs. Cash Balance ($B)", "USD Billions")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=7.8)
    fig.suptitle("Figure 12 — Working Capital Efficiency & Balance Sheet Liquidity (FY2024A–FY2031E)", fontsize=12.5, fontweight="bold", x=0.02, ha="left", y=0.99)
    save_fig(fig, "chart_12_working_capital_and_balance_sheet.png", "Walmart FY2026 Form 10-K, Q3 FY27 Form 8-K, Balance Sheet tab [ASSUMPTION].")
    chart_log.append(("chart_12_working_capital_and_balance_sheet.png", "Financial Analysis", "Balance Sheet tab (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 13: Segment Operating Income & Margins (FY24A, FY25A, FY26A, 9M FY27)
    # -------------------------------------------------------------------------
    segs = ["Walmart U.S.", "Walmart International", "Sam's Club U.S."]
    oi_24 = [22.15, 4.91, 2.19]
    oi_25 = [23.88, 5.50, 2.40]
    oi_26 = [25.16, 5.10, 2.44]
    m_26 = [5.21, 3.91, 2.63]
    m_9m27 = [5.54, 4.40, 2.53]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    xs = np.arange(3)
    w = 0.25
    ax1.bar(xs - w, oi_24, w, color=SKY, label="FY2024A")
    ax1.bar(xs, oi_25, w, color=STEEL, label="FY2025A")
    b3 = ax1.bar(xs + w, oi_26, w, color=NAVY, label="FY2026A")
    for b, v in zip(b3, oi_26):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(segs, fontsize=8.8)
    ax1.set_ylim(0, 30)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Segment Operating Income ($B)", "GAAP Operating Income ($B)")
    ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8)

    w2 = 0.32
    b_a = ax2.bar(xs - w2 / 2, m_26, w2, color=STEEL, label="FY2026A OI Margin")
    b_b = ax2.bar(xs + w2 / 2, m_9m27, w2, color=GREEN, label="9M FY2027A OI Margin")
    for b, v in zip(b_b, m_9m27):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.12, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=GREEN)
    ax2.set_xticks(xs)
    ax2.set_xticklabels(segs, fontsize=8.8)
    ax2.set_ylim(0, 6.8)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    style_ax(ax2, "Segment Operating Margin (% Net Sales)", "Operating Margin (%)")
    ax2.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8)
    fig.suptitle("Figure 13 — Segment Profitability & Margin Momentum (FY2024A–9M FY2027A)", fontsize=12.5, fontweight="bold", x=0.02, ha="left", y=0.99)
    save_fig(fig, "chart_13_segment_operating_income_mix.png", "Walmart FY2026 Form 10-K Note 11 & Q3 FY2027 Form 8-K Supplemental Segment Information.")
    chart_log.append(("chart_13_segment_operating_income_mix.png", "Financial Analysis", "FY26 10-K Note 11 & Q3 FY27 8-K"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison
    # -------------------------------------------------------------------------
    scens = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(20% Prob.)"]
    scen_px = [float(ws_val["F23"].value), float(ws_val["F24"].value), float(ws_val["F25"].value)]
    scen_ebit_m = [float(ws_val["E23"].value) * 100, float(ws_val["E24"].value) * 100, float(ws_val["E25"].value) * 100]
    scen_cagr = [float(ws_val["D23"].value) * 100, float(ws_val["D24"].value) * 100, float(ws_val["D25"].value) * 100]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    xs = np.arange(3)
    sc_cols = [CRIMSON, NAVY, GREEN]
    bars = ax1.bar(xs, scen_px, width=0.52, color=sc_cols, alpha=0.88)
    ax1.axhline(current_px, color="#111111", linestyle="--", lw=1.6, label=f"Current: ${current_px:.2f}")
    ax1.axhline(float(ws_val["G26"].value), color=AMBER, linestyle=":", lw=1.8, label=f"Prob-Wtd: ${float(ws_val['G26'].value):.2f}")
    for b, v in zip(bars, scen_px):
        ax1.text(b.get_x() + b.get_width() / 2, v + 2.5, f"${v:.2f}\n({(v/current_px-1)*100:+.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(xs)
    ax1.set_xticklabels(scens)
    ax1.set_ylim(0, 165)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_ax(ax1, "Implied Share Price by Scenario ($)", "USD / Share")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)

    w2 = 0.34
    b_c = ax2.bar(xs - w2 / 2, scen_cagr, w2, color=STEEL, label="FY26–31E Rev CAGR (%)")
    b_e = ax2.bar(xs + w2 / 2, scen_ebit_m, w2, color=NAVY, label="FY31E EBIT Margin (%)")
    for b, v in zip(b_c, scen_cagr):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.15, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=STEEL)
    for b, v in zip(b_e, scen_ebit_m):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.15, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_xticks(xs)
    ax2.set_xticklabels(scens)
    ax2.set_ylim(0, 8.2)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    style_ax(ax2, "Key Scenario Operating Drivers (%)", "Percent (%)")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Analysis & Probability-Weighted Value", fontsize=12.5, fontweight="bold", x=0.02, ha="left", y=0.99)
    save_fig(fig, "chart_14_scenario_comparison_rev_ebit_eps.png", "Draft Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    chart_log.append(("chart_14_scenario_comparison_rev_ebit_eps.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

    # -------------------------------------------------------------------------
    # CHART 15: Peer Comparable Multiples Bar (NTM EV/EBITDA & NTM P/E)
    # -------------------------------------------------------------------------
    comp_rows = [19, 6, 7, 8, 9, 10, 11]  # WMT + 6 peers
    p_names = [ws_comps.cell(r, 2).value.split("(")[-1].replace(")", "").replace(" — Subject Company", "") for r in comp_rows]
    # Clean ticker names
    p_tickers = ["WMT", "AMZN", "COST", "TGT", "KR", "BJ", "DG"]
    ntm_evebitda = [float(ws_comps.cell(r, 15).value) for r in comp_rows]
    ntm_pe = [float(ws_comps.cell(r, 16).value) for r in comp_rows]
    med_ev = float(ws_comps["O15"].value)
    med_pe = float(ws_comps["P15"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    xp = np.arange(len(p_tickers))
    cols1 = [CRIMSON if t == "WMT" else STEEL for t in p_tickers]
    bars1 = ax1.bar(xp, ntm_evebitda, width=0.58, color=cols1, alpha=0.9)
    ax1.axhline(med_ev, color="#111111", linestyle="--", lw=1.4, label=f"Peer Median: {med_ev:.1f}x")
    for b, v in zip(bars1, ntm_evebitda):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.6, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax1.set_xticks(xp)
    ax1.set_xticklabels(p_tickers, fontweight="bold")
    ax1.set_ylim(0, 36)
    style_ax(ax1, "NTM EV / EBITDA (x)", "Multiple (x)")
    ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)

    bars2 = ax2.bar(xp, ntm_pe, width=0.58, color=cols1, alpha=0.9)
    ax2.axhline(med_pe, color="#111111", linestyle="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for b, v in zip(bars2, ntm_pe):
        ax2.text(b.get_x() + b.get_width() / 2, v + 1.0, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax2.set_xticks(xp)
    ax2.set_xticklabels(p_tickers, fontweight="bold")
    ax2.set_ylim(0, 56)
    style_ax(ax2, "NTM Price / Earnings (x)", "Multiple (x)")
    ax2.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    fig.suptitle("Figure 15 — Retail Peer Valuation Multiples: WMT Trades at Sharp Premium to Peer Medians", fontsize=12.2, fontweight="bold", x=0.02, ha="left", y=0.99)
    save_fig(fig, "chart_15_peer_ntm_multiples_bar.png", "SEC Filings, StockAnalysis / S&P Global Market Intelligence (Nov 25–27, 2026), Comparable Companies tab.")
    chart_log.append(("chart_15_peer_ntm_multiples_bar.png", "Valuation — Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 16: Peer Operating Margin vs. NTM EV/EBITDA Scatter
    # -------------------------------------------------------------------------
    ebitda_margins = [float(ws_comps.cell(r, 11).value) * 100 for r in comp_rows]
    mcap_b = [float(ws_comps.cell(r, 5).value) / 1000.0 for r in comp_rows]

    fig, ax = plt.subplots(figsize=(8.6, 4.7))
    for i, t in enumerate(p_tickers):
        sz = max(110, min(650, np.sqrt(mcap_b[i]) * 18))
        col = CRIMSON if t == "WMT" else (GREEN if t == "COST" else STEEL)
        ax.scatter(ebitda_margins[i], ntm_evebitda[i], s=sz, color=col, alpha=0.82, edgecolors="#222222", linewidth=1.1, zorder=4)
        dx = 0.6 if t != "AMZN" else -1.8
        dy = 0.8 if t not in ("DG", "BJ") else -1.6
        ax.annotate(f"{t}\n({ntm_evebitda[i]:.1f}x)", (ebitda_margins[i], ntm_evebitda[i]),
                    xytext=(ebitda_margins[i] + dx, ntm_evebitda[i] + dy), fontsize=8.8, fontweight="bold", color=col)
    ax.axhline(med_ev, color=SLATE, linestyle="--", lw=1.1, label=f"Peer Median NTM EV/EBITDA ({med_ev:.1f}x)")
    ax.set_xlim(2, 26)
    ax.set_ylim(4, 35)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_ax(ax, "Figure 16 — Peer Benchmarking: LTM EBITDA Margin vs. NTM EV/EBITDA (Bubble = Market Cap)",
             "NTM EV / EBITDA (x)", "LTM EBITDA Margin (%)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_16_peer_margin_vs_multiple_scatter.png", "SEC Filings, S&P Global Market Intelligence (Nov 25–27, 2026), Comparable Companies tab.")
    chart_log.append(("chart_16_peer_margin_vs_multiple_scatter.png", "Valuation — Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): Dual 5x5 DCF Sensitivity Heatmaps (Float-Safe!)
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(64, 69)]
    g_vals = [float(ws_dcf.cell(63, c).value) * 100 for c in range(3, 8)]
    mat_perp = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(64, 69)], dtype=float)

    m_vals = [float(ws_dcf.cell(72, c).value) for c in range(3, 8)]
    mat_exit = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(73, 78)], dtype=float)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    df1 = pd.DataFrame(mat_perp, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    sns.heatmap(df1, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.6, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, ax=ax1, annot_kws={"size": 8.5, "weight": "bold"})
    ax1.set_title("Perpetuity Growth DCF (WACC × g)", fontsize=11, fontweight="bold", pad=10)
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax1.tick_params(axis="y", rotation=0)

    df2 = pd.DataFrame(mat_exit, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{m:.1f}x" for m in m_vals])
    sns.heatmap(df2, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.6, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, ax=ax2, annot_kws={"size": 8.5, "weight": "bold"})
    ax2.set_title("Exit Multiple DCF (WACC × FY31E EV/EBITDA)", fontsize=11, fontweight="bold", pad=10)
    ax2.set_xlabel("Terminal FY31E EV / EBITDA Multiple", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax2.tick_params(axis="y", rotation=0)

    fig.suptitle("Figure 28 — DCF Two-Way Sensitivity Heatmaps (USD/Share vs. Current USD 133.13)", fontsize=12.5, fontweight="bold", x=0.02, ha="left", y=0.99)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Draft Financial Model (DCF tab live SUMPRODUCT sensitivity grids, WACC 7.39%, Base g 3.00%, Exit 18.5x) [ASSUMPTION].")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF (Core)", "DCF tab live 5x5 SUMPRODUCT sensitivity grids"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge (Perpetuity vs Exit Mult)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C42"].value) / 1000.0
    pv_tv_p = float(ws_dcf["C45"].value) / 1000.0
    ev_p = float(ws_dcf["C46"].value) / 1000.0
    debt_b = -float(ws_dcf["C13"].value) / 1000.0
    nci_b = -float(ws_dcf["C15"].value) / 1000.0
    cash_inv_b = (float(ws_dcf["C16"].value) + float(ws_dcf["C17"].value)) / 1000.0
    eq_p = float(ws_dcf["C53"].value) / 1000.0

    labels_w = ["PV Explicit\nUFCFs", "PV Terminal\nValue", "Implied\nEV", "Less:\nGross Debt", "Less:\nNCI", "Plus: Cash\n& Eq. Inv.", "Implied\nEquity Val"]
    vals_w = [pv_ufcf, pv_tv_p, ev_p, debt_b, nci_b, cash_inv_b, eq_p]
    bottoms = [0, pv_ufcf, 0, ev_p + debt_b, ev_p + debt_b + nci_b, ev_p + debt_b + nci_b, 0]
    heights = [pv_ufcf, pv_tv_p, ev_p, abs(debt_b), abs(nci_b), cash_inv_b, eq_p]
    cols_w = [STEEL, SKY, NAVY, CRIMSON, CRIMSON, GREEN, "#0F3D5E"]

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    xw = np.arange(len(labels_w))
    bars = ax.bar(xw, heights, bottom=bottoms, width=0.56, color=cols_w, alpha=0.9)
    for i, (b, v, h, bt) in enumerate(zip(bars, vals_w, heights, bottoms)):
        y_txt = bt + h + 14 if v >= 0 else bt - 10
        va = "bottom" if v >= 0 else "top"
        ax.text(i, y_txt, f"${v:+,.1f}B" if i in (3, 4, 5) else f"${v:,.1f}B", ha="center", va=va, fontsize=8.5, fontweight="bold", color="#222222")
    ax.set_xticks(xw)
    ax.set_xticklabels(labels_w, fontsize=8.8)
    ax.set_ylim(0, 780)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 29 — Perpetuity Growth DCF Enterprise-to-Equity Value Bridge (USD 79.14/Share)", "USD Billions")
    save_fig(fig, "chart_29_dcf_ev_to_equity_bridge.png", "Draft Financial Model (DCF tab, Q3 FY27 Balance Sheet bridge, 7,973.2M diluted shares) [ASSUMPTION].")
    chart_log.append(("chart_29_dcf_ev_to_equity_bridge.png", "Valuation — DCF", "DCF tab Equity Bridge"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [6, 7, 8, 9, 10]
    ff_methods = [
        "DCF — Perpetuity Growth\n(7.39% WACC, 3.00% g)",
        "DCF — Exit EV/EBITDA\n(18.5x FY31E EBITDA)",
        "Trading Comps — NTM\nEV/EBITDA (14.0x–21.5x)",
        "Trading Comps — NTM\nP/E (19.2x–40.0x FY28E)",
        "52-Week Trading Range\n(Market Reference Only)",
    ]
    ff_lows = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_bases = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    ff_highs = [float(ws_val.cell(r, 5).value) for r in ff_rows]

    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    y = np.arange(len(ff_methods))[::-1]
    ff_cols = [NAVY, STEEL, GREEN, AMBER, "#A5A5A5"]
    for idx, (yi, lo, ba, hi, col) in enumerate(zip(y, ff_lows, ff_bases, ff_highs, ff_cols)):
        ax.barh(yi, hi - lo, left=lo, height=0.50, color=col, alpha=0.84, edgecolor="#333333", linewidth=0.7)
        ax.plot(ba, yi, marker="D", color="white", markeredgecolor="#111111", markersize=7, zorder=5)
        ax.text(lo - 1.5, yi, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#222222")
        ax.text(hi + 1.5, yi, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#222222")
    ax.axvline(current_px, color=CRIMSON, linestyle="--", linewidth=2.0, label=f"Current Price: ${current_px:.2f} (Nov 27, 2026)")
    ax.axvline(target_px, color="#111111", linestyle="-", linewidth=2.0, label=f"12M Blended Target: ${target_px:.2f} (SELL, -18.9%)")
    ax.set_xlim(45, 162)
    ax.set_ylim(-0.6, 4.9)
    ax.set_yticks(y)
    ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_ax(ax, "Figure 32 — Walmart Inc. (NASDAQ: WMT) Valuation Football Field (USD/Share)", "", "Implied Share Price (USD)")
    ax.spines["left"].set_visible(False)
    ax.legend(loc="upper center", bbox_to_anchor=(0.50, 1.01), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=8.6)
    save_fig(fig, "chart_32_valuation_football_field.png", "Draft Financial Model (Valuation Summary tab), Walmart IR (Nov 27, 2026) [ASSUMPTION].")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Summary (Core)", "Valuation Summary tab"))

    # Write chart_index.txt & verify all PNGs with PIL
    lines = [
        "WALMART INC. (NASDAQ: WMT) — CHART INDEX (300 DPI PNG)",
        "Generated: 2026-11-28 | Source Model: WMT_Financial_Model_2026-11-28.xlsx",
        "=" * 78,
        "",
        f"GENERATED CHARTS ({len(chart_log)} total):",
    ]
    for idx, (fname, sec, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:2d}. {fname} | {sec} | {w_px}x{h_px} px ({kb:.0f} KB) | Source: {src}")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (Disclosed Non-Fabrication Rationale):",
        "- Customer cohort retention / LTV-CAC charts (chart_19/20): Walmart does not disclose Walmart+ subscriber churn or cohort LTV/CAC in SEC filings.",
        "- Precedent M&A transactions chart: Excluded because Walmart's $1.06T scale and 44.1% Walton family voting control make takeover valuation inapplicable.",
        "- Historical 5Y forward P/E consensus time series (chart_34): Omitted to avoid estimating historical Street consensus series without a paid Bloomberg/FactSet feed.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Generated and verified {len(chart_log)} charts in {OUT_DIR}:")
    for row in lines[5:5 + len(chart_log)]:
        print(" ", row)


if __name__ == "__main__":
    main()
