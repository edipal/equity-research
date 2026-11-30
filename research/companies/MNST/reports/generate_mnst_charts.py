#!/usr/bin/env python3
"""
Monster Beverage Corporation (NASDAQ: MNST) — Task 4 Chart Generation
Generates 20 institutional-grade 300 DPI PNG charts directly from the audited
9-tab Excel model (data_only=True) and primary SEC / verified market data.
"""

from __future__ import annotations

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

MODEL_PATH = Path("research/companies/MNST/models/MNST_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("research/companies/MNST/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"
GOLD = "#BF9000"


def finalize_chart(fig, ax, out_name: str, source: str):
    if ax is not None:
        if not isinstance(ax, (list, tuple, np.ndarray)):
            ax_list = [ax]
        else:
            ax_list = list(ax)
        for a in ax_list:
            a.spines["top"].set_visible(False)
            if len(ax_list) == 1:
                a.spines["right"].set_visible(False)
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    plt.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (skip LTM col G = 7 for clean annual time series FY21A..FY25A, FY26E..FY31E)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    yr_labels = [ws_is.cell(5, c).value for c in ann_cols]  # 11 annual periods
    last_act_idx = 4  # FY2025A is index 4

    def get_series(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    generated = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M Split-Adjusted Monthly + Nov 27 Close)
    # -------------------------------------------------------------------------
    months = [
        "Dec'24", "Jan'25", "Feb'25", "Mar'25", "Apr'25", "May'25", "Jun'25",
        "Jul'25", "Aug'25", "Sep'25", "Oct'25", "Nov'25", "Dec'25", "Jan'26",
        "Feb'26", "Mar'26", "Apr'26", "May'26", "Jun'26", "Jul'26", "Aug'26",
        "Sep'26", "Oct'26", "Nov'26*"
    ]
    # Split-adjusted monthly closes verified from Digrin + Nov 27, 2026 close $42.59
    prices = [
        26.28, 24.36, 27.32, 29.26, 30.06, 31.98, 31.32,
        29.38, 31.20, 33.66, 33.42, 37.50, 38.34, 40.38,
        42.65, 36.23, 38.54, 44.04, 48.06, 48.19, 45.92,
        41.62, 47.34, 42.59
    ]
    curr_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["B16"].value)

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    x = np.arange(len(months))
    ax.plot(x, prices, color=NAVY, linewidth=2.4, marker="o", markersize=4, label="MNST Split-Adjusted Price ($)")
    ax.fill_between(x, prices, min(prices) * 0.92, color=LTBLUE, alpha=0.14)
    ax.axhline(tgt_px, color=RED, linestyle="--", linewidth=1.6, label=f"12M Target Price: ${tgt_px:.2f} (-12.0%)")
    ax.axhline(50.17, color=GREEN, linestyle=":", linewidth=1.2, label="52W High: $50.17")
    ax.axvline(20, color=GOLD, linestyle="-.", linewidth=1.2, label="Aug 11, 2026 2-for-1 Split")
    ax.annotate(f"Current: ${curr_px:.2f}\n(Nov 27, 2026)", xy=(23, curr_px), xytext=(18.5, 33.0),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.2), fontsize=9, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, alpha=0.9))
    ax.set_xticks(x[::2])
    ax.set_xticklabels(months[::2], rotation=35, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(22, 54)
    ax.set_ylabel("Split-Adjusted Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 - Monster Beverage (MNST) 24-Month Split-Adjusted Stock Price Performance", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    p = finalize_chart(fig, ax, "chart_01_stock_price_performance.png",
                       "Digrin split-adjusted monthly closes, Barchart/Investing.com (*Nov 27, 2026 close $42.59), internal draft target.")
    generated.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "24M Split-Adjusted Stock Price vs. 12M Target"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Net Sales & YoY Growth % (FY2021A - FY2031E)
    # -------------------------------------------------------------------------
    rev_tot = get_series(ws_is, 6)
    rev_g = [None] + [(rev_tot[i] / rev_tot[i - 1] - 1) * 100 for i in range(1, len(rev_tot))]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(yr_labels))
    bar_colors = [NAVY if i <= last_act_idx else BLUE for i in range(len(yr_labels))]
    bars = ax1.bar(x, rev_tot, width=0.58, color=bar_colors, alpha=0.9, label="Net Sales ($M)")
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax1.text(last_act_idx + 0.65, max(rev_tot) * 0.96, "Projected (E) ->", fontsize=9, color=GREY, fontweight="bold")
    for b in bars:
        h = b.get_height()
        ax1.text(b.get_x() + b.get_width() / 2, h + 220, f"${h/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylabel("Net Sales ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, max(rev_tot) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=9)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.2, label="YoY Growth (%)")
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv + 0.9, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 26)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)

    ax1.set_title("Figure 2 - Consolidated Net Sales ($M) & YoY Growth Trajectory (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, [ax1, ax2], "chart_02_revenue_and_growth.png",
                   "MNST FY2023 & FY2025 10-K, Q3 2026 10-Q, internal Base Case estimates [ASSUMPTION].")
    generated.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Consolidated Revenue & YoY Growth"))

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Product/Segment Stacked Area
    # -------------------------------------------------------------------------
    seg_med = get_series(ws_rev, 6)
    seg_sb  = get_series(ws_rev, 7)
    seg_alc = get_series(ws_rev, 8)
    seg_oth = get_series(ws_rev, 9)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x, seg_med, seg_sb, seg_alc, seg_oth,
        labels=["Monster Energy® Drinks", "Strategic Brands (TCCC + Predator/Fury)", "Alcohol Brands", "Other (AFF 3P)"],
        colors=[NAVY, GREEN, ORANGE, LTGREY], alpha=0.88
    )
    ax.axvline(last_act_idx, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.15, max(rev_tot) * 0.94, "Projected (E) ->", fontsize=9, fontweight="bold", color="#333333")
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=9)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Net Sales ($M)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 - Revenue by Reportable Segment (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, ax, "chart_03_revenue_by_product_stacked_area.png",
                   "MNST FY2023 & FY2025 10-K Note 17, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Revenue Model", "Revenue by Reportable Segment (Stacked Area)"))

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography Stacked Bar + Int'l %
    # -------------------------------------------------------------------------
    g_usca  = get_series(ws_rev, 24)
    g_emea  = get_series(ws_rev, 25)
    g_apac  = get_series(ws_rev, 26)
    g_latam = get_series(ws_rev, 27)
    intl_pct = [v * 100 for v in get_series(ws_rev, 31)]

    fig, ax1 = plt.subplots(figsize=(9.2, 5.2))
    w = 0.60
    b1 = np.array(g_usca)
    b2 = b1 + np.array(g_emea)
    b3 = b2 + np.array(g_apac)
    ax1.bar(x, g_usca, w, label="U.S. & Canada", color=NAVY)
    ax1.bar(x, g_emea, w, bottom=b1, label="EMEA", color=BLUE)
    ax1.bar(x, g_apac, w, bottom=b2, label="Asia Pacific & Oceania", color=GREEN)
    ax1.bar(x, g_latam, w, bottom=b3, label="Latin America & Caribbean", color=ORANGE)
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=9)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("Net Sales ($M)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(rev_tot) * 1.18)

    ax2 = ax1.twinx()
    ax2.plot(x, intl_pct, color=RED, marker="s", linewidth=2.0, label="Int'l (ex-U.S./CA) % of Total")
    for xi, pv in zip(x, intl_pct):
        if xi in (0, 4, 5, 7, 10):
            ax2.text(xi, pv + 1.5, f"{pv:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax2.set_ylabel("International Share (%)", fontsize=10.5, fontweight="bold", color=RED)
    ax2.set_ylim(20, 65)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)

    ax1.set_title("Figure 4 - Revenue by Geographic Region & International Mix Shift (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    finalize_chart(fig, [ax1, ax2], "chart_04_revenue_by_geography_stacked_bar.png",
                   "MNST FY2023 & FY2025 10-K Note 17, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Revenue Model", "Revenue by Geography (Stacked Bar)"))

    # -------------------------------------------------------------------------
    # CHART 05: Regional Share Composition (%) Evolution
    # -------------------------------------------------------------------------
    tot_arr = np.array(rev_tot)
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, np.array(g_usca)/tot_arr*100, marker="o", lw=2.2, color=NAVY, label="U.S. & Canada %")
    ax.plot(x, np.array(g_emea)/tot_arr*100, marker="s", lw=2.2, color=BLUE, label="EMEA %")
    ax.plot(x, np.array(g_latam)/tot_arr*100, marker="^", lw=2.0, color=ORANGE, label="LatAm & Caribbean %")
    ax.plot(x, np.array(g_apac)/tot_arr*100, marker="d", lw=2.0, color=GREEN, label="Asia Pacific %")
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=9)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Share of Consolidated Net Sales (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 5 - Geographic Mix Shift: International Crossing 50% of Revenue by FY2029E", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, ax, "chart_05_international_mix_evolution.png",
                   "MNST SEC filings (FY21A–FY25A), internal Base Case projections [ASSUMPTION].")
    generated.append(("chart_05_international_mix_evolution.png", "Company Overview", "Geographic Mix Shift Evolution"))

    # -------------------------------------------------------------------------
    # CHART 06: FY2025A ASU 2023-07 Segment Economics (Gross Margin & Segment Margin)
    # -------------------------------------------------------------------------
    segs = ["Monster Energy®\nDrinks ($7,666M)", "Strategic Brands\n($469M)", "Alcohol Brands\n($135M)", "Other / AFF 3P\n($25M)"]
    seg_gm = [4271.3/7665.9*100, 321.8/468.7*100, 32.4/134.7*100, 6.7/25.0*100]
    seg_om = [2976.5/7665.9*100, 240.8/468.7*100, -127.0/134.7*100, 3.4/25.0*100]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    xs = np.arange(len(segs))
    bw = 0.34
    r1 = ax.bar(xs - bw/2, seg_gm, bw, label="Segment Gross Margin %", color=NAVY)
    r2 = ax.bar(xs + bw/2, seg_om, bw, label="Segment Operating Margin % (pre-Corp.)", color=GREEN)
    ax.axhline(0, color="#333333", linewidth=0.9)
    for bar in list(r1) + list(r2):
        h = bar.get_height()
        va = "bottom" if h >= 0 else "top"
        off = 2.0 if h >= 0 else -2.5
        ax.text(bar.get_x() + bar.get_width()/2, h + off, f"{h:.1f}%", ha="center", va=va, fontsize=8.5, fontweight="bold")
    ax.set_xticks(xs)
    ax.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
    ax.set_ylim(-115, 85)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Segment Net Sales)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 6 - FY2025A Segment Profitability Profile (ASU 2023-07 Disaggregation)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, ax, "chart_06_segment_profitability_margins.png",
                   "MNST FY2025 Form 10-K Note 17 (Alcohol Brands includes $38.4M intangibles impairment).")
    generated.append(("chart_06_segment_profitability_margins.png", "Products & Segments", "FY2025A Segment Gross & Operating Margins"))

    # -------------------------------------------------------------------------
    # CHART 07: Quarterly Momentum Q1 2025 - Q3 2026 (SEC XBRL Actuals)
    # -------------------------------------------------------------------------
    q_lbls = ["Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
    q_rev  = [1854.6, 2111.6, 2197.1, 2131.1, 2353.3, 2537.5, 2563.1]
    q_gm   = [1048.0/1854.6*100, 1176.4/2111.6*100, 1224.5/2197.1*100, 1183.3/2131.1*100,
              1293.4/2353.3*100, 1419.6/2537.5*100, 1400.7/2563.1*100]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    xq = np.arange(len(q_lbls))
    bars = ax1.bar(xq, q_rev, width=0.55, color=[LTBLUE]*4 + [NAVY]*3, label="Quarterly Net Sales ($M)")
    for b in bars:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 45, f"${b.get_height():,.0f}", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, 3000)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("Quarterly Net Sales ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(xq)
    ax1.set_xticklabels(q_lbls, fontsize=9.5, fontweight="bold")

    ax2 = ax1.twinx()
    ax2.plot(xq, q_gm, color=RED, marker="o", linewidth=2.2, label="Quarterly Gross Margin (%)")
    for xi, gv in zip(xq, q_gm):
        ax2.text(xi, gv + 0.25, f"{gv:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=RED)
    ax2.set_ylim(52, 58.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylabel("Gross Profit Margin (%)", fontsize=10.5, fontweight="bold", color=RED)
    ax2.grid(False)
    ax1.set_title("Figure 7 - Quarterly Revenue Acceleration vs. Gross Margin Compression (Q1'25–Q3'26)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, [ax1, ax2], "chart_07_quarterly_momentum_2025_2026.png",
                   "MNST FY2025 10-K, Q1–Q3 2026 10-Qs (SEC EDGAR XBRL).")
    generated.append(("chart_07_quarterly_momentum_2025_2026.png", "Financial Analysis", "Quarterly Revenue & Gross Margin Progression"))

    # -------------------------------------------------------------------------
    # CHART 08: Energy Drink Case Volume & Average Net Sales per Case (FY23A-FY31E)
    # -------------------------------------------------------------------------
    case_cols = [4, 5, 6, 8, 9, 10, 11, 12, 13]
    case_lbls = [ws_rev.cell(5, c).value for c in case_cols]
    cases = get_series(ws_rev, 38, case_cols)
    asps  = get_series(ws_rev, 41, case_cols)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    xc = np.arange(len(case_lbls))
    bars = ax1.bar(xc, cases, width=0.55, color=[NAVY]*3 + [BLUE]*6, label="Energy Drink Case Volume (M 192-oz Cases)")
    for b in bars:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 25, f"{b.get_height():,.0f}M", ha="center", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, max(cases) * 1.18)
    ax1.set_ylabel("Case Volume (Millions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(xc)
    ax1.set_xticklabels(case_lbls, rotation=25, ha="right", fontsize=9)

    ax2 = ax1.twinx()
    ax2.plot(xc, asps, color=ORANGE, marker="s", linewidth=2.2, label="Avg. Net Sales / Case ($)")
    for xi, av in zip(xc, asps):
        ax2.text(xi, av + 0.08, f"${av:.2f}", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylim(7.5, 9.6)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax2.set_ylabel("Average Net Sales per Case ($)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.grid(False)
    ax1.set_title("Figure 8 - Energy Drink Case Volume & Realized Net Sales per Case (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, [ax1, ax2], "chart_08_case_volume_and_asp.png",
                   "MNST FY2025 10-K, Q3 2026 10-Q, internal Base Case estimates [ASSUMPTION].")
    generated.append(("chart_08_case_volume_and_asp.png", "Operating KPIs", "Energy Drink Case Volume & Net Sales per Case"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Margin, OpEx % & GAAP Operating (EBIT) Margin Trajectory
    # -------------------------------------------------------------------------
    gm_s = [v * 100 for v in get_series(ws_is, 10)]
    opex_s = [v * 100 for v in get_series(ws_is, 12)]
    ebit_m = [v * 100 for v in get_series(ws_is, 14)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.plot(x, gm_s, color=NAVY, marker="o", linewidth=2.4, label="Gross Profit Margin (%)")
    ax.plot(x, ebit_m, color=GREEN, marker="s", linewidth=2.4, label="GAAP Operating (EBIT) Margin (%)")
    ax.plot(x, opex_s, color=ORANGE, marker="^", linewidth=2.0, linestyle="--", label="Operating Expenses (% of Sales)")
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    for xi in (0, 1, 4, 5, 10):
        ax.text(xi, gm_s[xi] + 1.0, f"{gm_s[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xi, ebit_m[xi] + 1.0, f"{ebit_m[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=9)
    ax.set_ylim(20, 62)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Percentage of Net Sales (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 10 - Margin Recovery & Operating Leverage Pathway (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, ax, "chart_10_gross_and_operating_margins.png",
                   "MNST SEC filings (FY21A–FY25A), internal Base Case estimates [ASSUMPTION].")
    generated.append(("chart_10_gross_and_operating_margins.png", "Financial Analysis", "Gross, OpEx & Operating Margin Trajectory"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBITDA ($M) & Split-Adjusted Diluted EPS ($)
    # -------------------------------------------------------------------------
    ebitda_s = get_series(ws_is, 16)
    eps_s = get_series(ws_is, 29)
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bars = ax1.bar(x, ebitda_s, width=0.56, color=[NAVY if i <= last_act_idx else BLUE for i in range(len(yr_labels))], alpha=0.88, label="GAAP EBITDA ($M)")
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    for b in bars:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 80, f"${b.get_height()/1000:.2f}B", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_ylim(0, max(ebitda_s) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("GAAP EBITDA ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=9)

    ax2 = ax1.twinx()
    ax2.plot(x, eps_s, color=GREEN, marker="o", linewidth=2.4, label="Split-Adjusted Diluted EPS ($)")
    for xi, ev in zip(x, eps_s):
        ax2.text(xi, ev + 0.06, f"${ev:.2f}", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 2.55)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax2.set_ylabel("Split-Adjusted Diluted EPS ($)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.grid(False)
    ax1.set_title("Figure 11 - GAAP EBITDA ($M) & Split-Adjusted Diluted EPS Growth (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, [ax1, ax2], "chart_11_ebitda_and_eps_trajectory.png",
                   "MNST SEC filings (adjusted for Aug 2026 2-for-1 split), internal Base Case model [ASSUMPTION].")
    generated.append(("chart_11_ebitda_and_eps_trajectory.png", "Financial Analysis", "GAAP EBITDA & Split-Adjusted Diluted EPS"))

    # -------------------------------------------------------------------------
    # CHART 12: Free Cash Flow, CapEx & FCF Margin %
    # -------------------------------------------------------------------------
    cfo_s = get_series(ws_cf, 13)
    capex_s = [abs(v) for v in get_series(ws_cf, 15)]
    fcf_s = get_series(ws_cf, 29)
    fcf_m = [v * 100 for v in get_series(ws_cf, 30)]

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bw = 0.38
    ax1.bar(x - bw/2, fcf_s, bw, color=NAVY, label="Levered Free Cash Flow ($M)")
    ax1.bar(x + bw/2, capex_s, bw, color=ORANGE, label="Capital Expenditures ($M)")
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax1.set_ylim(0, max(fcf_s) * 1.2)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("Cash Flow ($M)", fontsize=10.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=9)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=GREEN, marker="o", linewidth=2.2, label="FCF Margin (% of Sales)")
    for xi in (0, 1, 4, 5, 10):
        ax2.text(xi, fcf_m[xi] + 0.9, f"{fcf_m[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 34)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("FCF Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.grid(False)
    ax1.set_title("Figure 12 - Asset-Light Cash Generation: Levered FCF, CapEx & FCF Margin (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, [ax1, ax2], "chart_12_free_cash_flow_and_conversion.png",
                   "MNST FY2023 & FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
    generated.append(("chart_12_free_cash_flow_and_conversion.png", "Cash Flow Analysis", "Levered FCF, CapEx & FCF Margin"))

    # -------------------------------------------------------------------------
    # CHART 13: Net Cash Fortress & Annual Share Repurchases
    # -------------------------------------------------------------------------
    net_cash = get_series(ws_bs, 41)
    buybacks = [abs(v) for v in get_series(ws_cf, 21)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x, buybacks, width=0.52, color=ORANGE, alpha=0.85, label="Annual Share Repurchases ($M)")
    ax1.annotate("FY24: $3.0B Dutch\nAuction Tender Offer\n($3.77B Total)", xy=(3, buybacks[3]), xytext=(4.2, 3450),
                 arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.2, fontweight="bold", color=RED)
    ax1.set_ylim(0, 4400)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("Share Repurchases ($M)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, rotation=30, ha="right", fontsize=9)

    ax2 = ax1.twinx()
    ax2.plot(x, [v/1000 for v in net_cash], color=NAVY, marker="s", linewidth=2.4, label="Net Cash & Marketable Sec. ($B)")
    for xi in (0, 3, 4, 5, 10):
        ax2.text(xi, net_cash[xi]/1000 + 0.5, f"${net_cash[xi]/1000:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 19)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax2.set_ylabel("Net Cash & Marketable Securities ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.grid(False)
    ax1.set_title("Figure 13 - Capital Return & Net Cash Accumulation (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, [ax1, ax2], "chart_13_balance_sheet_cash_and_buybacks.png",
                   "MNST SEC filings ($0 bank debt post-Apr 2025), internal Base Case model [ASSUMPTION].")
    generated.append(("chart_13_balance_sheet_cash_and_buybacks.png", "Balance Sheet & Capital Allocation", "Net Cash & Share Repurchases"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull FY2031E Operating Output Comparison
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_rev = [ws_sc.cell(51, c).value / 1000 for c in (2, 3, 4)]
    sc_ebitda = [ws_sc.cell(52, c).value / 1000 for c in (2, 3, 4)]
    sc_fcf = [ws_sc.cell(54, c).value / 1000 for c in (2, 3, 4)]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    xs = np.arange(3)
    bw = 0.25
    b_r = ax.bar(xs - bw, sc_rev, bw, label="FY2031E Revenue ($B)", color=NAVY)
    b_e = ax.bar(xs, sc_ebitda, bw, label="FY2031E GAAP EBITDA ($B)", color=BLUE)
    b_f = ax.bar(xs + bw, sc_fcf, bw, label="FY2031E Levered FCF ($B)", color=GREEN)
    for grp in (b_r, b_e, b_f):
        for b in grp:
            ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, f"${b.get_height():.1f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xs)
    ax.set_xticklabels(sc_names, fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(sc_rev) * 1.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 14 - Scenario Comparison: FY2031E Revenue, EBITDA & FCF (Bear / Base / Bull)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, ax, "chart_14_scenario_revenue_and_ebitda.png",
                   "MNST_Financial_Model_2026-11-28.xlsx (Scenarios tab; LibreOffice-verified Bear/Base/Bull) [ASSUMPTION].")
    generated.append(("chart_14_scenario_revenue_and_ebitda.png", "Scenario Analysis", "Bear/Base/Bull FY2031E Operating Comparison"))

    # -------------------------------------------------------------------------
    # CHART 17: U.S. RTD Energy Drink Market Share (Q2 2026 Circana)
    # -------------------------------------------------------------------------
    brands = ["Red Bull GmbH", "Monster Beverage\n(MNST Portfolio)", "Celsius Holdings\n(Celsius+Alani+Rockstar)", "KDP (Ghost/C4)\n& Other Brands"]
    shares = [34.4, 32.2, 20.1, 13.3]
    colors_sh = [RED, NAVY, ORANGE, LTGREY]
    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    y_pos = np.arange(len(brands))
    bars = ax.barh(y_pos, shares, height=0.55, color=colors_sh, alpha=0.9)
    for b, sh in zip(bars, shares):
        ax.text(sh + 0.6, b.get_y() + b.get_height()/2, f"{sh:.1f}%", va="center", fontsize=10, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, 42)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_yticks(y_pos)
    ax.set_yticklabels(brands, fontsize=9.8, fontweight="bold")
    ax.set_xlabel("Share of U.S. Tracked RTD Energy Drink Dollar Sales (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 17 - U.S. RTD Energy Drink Market Share by Portfolio (Q2 2026 Circana)", fontsize=12, fontweight="bold", pad=12)
    finalize_chart(fig, ax, "chart_17_us_energy_market_share.png",
                   "Celsius Holdings Q2 2026 Investor Presentation citing Circana 13W ended June 28, 2026 (Other = residual).")
    generated.append(("chart_17_us_energy_market_share.png", "Competitive Landscape", "U.S. RTD Energy Drink Dollar Market Share"))

    # -------------------------------------------------------------------------
    # CHART 27: Major Stockholders & Ownership Structure (2026 DEF 14A)
    # -------------------------------------------------------------------------
    owners = ["The Coca-Cola\nCompany", "Officers & Directors\n(Sacks/Schlosberg)", "The Vanguard\nGroup", "BlackRock, Inc.", "Other Institutional\n& Public Float"]
    own_pct = [20.9, 8.1, 6.5, 5.2, 59.3]
    fig, ax = plt.subplots(figsize=(8.2, 4.8))
    wedges, texts, autotexts = ax.pie(
        own_pct, labels=owners, autopct="%1.1f%%", startangle=140,
        colors=[RED, NAVY, BLUE, GREEN, LTGREY], pctdistance=0.78,
        wedgeprops=dict(width=0.46, edgecolor="white", linewidth=1.8)
    )
    for t in autotexts:
        t.set_fontsize(9)
        t.set_fontweight("bold")
        t.set_color("white")
    autotexts[-1].set_color("#333333")
    ax.set_title("Figure 27 - Monster Beverage Beneficial Ownership Structure (March 2026)", fontsize=12, fontweight="bold", pad=12)
    finalize_chart(fig, None, "chart_27_ownership_structure.png",
                   "MNST 2026 Definitive Proxy Statement (Form DEF 14A, filed March 27, 2026).")
    generated.append(("chart_27_ownership_structure.png", "Governance & Ownership", "Beneficial Ownership Structure"))

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF Sensitivity 5x5 Heatmap (Float-Safe fmt='.2f')
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_dcf.cell(r, 1).value) * 100 for r in range(64, 69)]
    g_vals = [float(ws_dcf.cell(63, c).value) * 100 for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(64, 69)], dtype=float)

    df_sens = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_sens, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax
    )
    # Highlight Base center cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 - DCF Two-Way Sensitivity Heatmap ($/Share, Perpetuity Growth Method)", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finalize_chart(fig, None, "chart_28_dcf_sensitivity_heatmap.png",
                   f"MNST_Financial_Model_2026-11-28.xlsx (DCF tab; Base WACC 8.30% / g 3.00% = $32.04 vs. Current ${curr_px:.2f}).")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF", "DCF 5x5 Sensitivity Heatmap (WACC vs. g)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall ($B, Perpetuity Method)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C42"].value) / 1000
    pv_tv   = float(ws_dcf["C44"].value) / 1000
    ev_val  = float(ws_dcf["C45"].value) / 1000
    cash_st = float(ws_dcf["C18"].value) / 1000
    lt_inv  = float(ws_dcf["C19"].value) / 1000
    debt_v  = -float(ws_dcf["C15"].value) / 1000
    eq_val  = float(ws_dcf["C46"].value) / 1000

    wf_lbls = ["PV of Explicit\nUFCFs (5Y)", "PV of Perpetuity\nTerminal Value", "Implied\nEnterprise Value", "Cash & ST\nInvestments", "LT Marketable\nBonds", "Gross Debt\n(Leases)", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_val, cash_st, lt_inv, debt_v, eq_val]
    bottoms = [0, pv_ufcf, 0, ev_val, ev_val + cash_st, ev_val + cash_st + lt_inv, 0]
    wf_cols = [BLUE, NAVY, LTBLUE, GREEN, "#70AD47", RED, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    xw = np.arange(len(wf_lbls))
    bars = ax.bar(xw, wf_vals, bottom=bottoms, width=0.55, color=wf_cols, edgecolor="white")
    for xi, (v, b) in enumerate(zip(wf_vals, bottoms)):
        top_y = b + v if v >= 0 else b
        ax.text(xi, top_y + 1.3, f"${v:+.2f}B" if xi in (3, 4, 5) else f"${v:.2f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_lbls, fontsize=8.5, fontweight="bold")
    ax.set_ylim(0, eq_val * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 29 - DCF Enterprise-to-Equity Value Bridge Waterfall ($B, Base Case Perpetuity)", fontsize=12, fontweight="bold", pad=12)
    finalize_chart(fig, ax, "chart_29_dcf_value_bridge.png",
                   "MNST_Financial_Model_2026-11-28.xlsx (DCF tab; Equity Value $63.43B / 1,979.5M shares = $32.04/sh).")
    generated.append(("chart_29_dcf_value_bridge.png", "Valuation — DCF", "DCF Enterprise-to-Equity Value Bridge"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Trading Multiples Comparison (EV/LTM EBITDA & NTM P/E)
    # -------------------------------------------------------------------------
    comp_tickers = ["KO", "PEP", "KDP", "CELH", "CCEP", "MDLZ", "PG", "MNST"]
    comp_ev_eb = [float(ws_comp.cell(r, 10).value) for r in list(range(6, 13)) + [20]]
    comp_pe    = [float(ws_comp.cell(r, 11).value) for r in list(range(6, 13)) + [20]]
    med_ev_eb  = float(ws_comp["J16"].value)
    med_pe     = float(ws_comp["K16"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
    xp = np.arange(len(comp_tickers))
    c_bars = [BLUE]*7 + [RED]

    b1 = ax1.bar(xp, comp_ev_eb, width=0.58, color=c_bars)
    ax1.axhline(med_ev_eb, color=NAVY, linestyle="--", lw=1.4, label=f"Peer Median: {med_ev_eb:.1f}x")
    for b in b1:
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.5, f"{b.get_height():.1f}x", ha="center", fontsize=8, fontweight="bold")
    ax1.set_xticks(xp); ax1.set_xticklabels(comp_tickers, fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 33); ax1.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / LTM EBITDA Comparison", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", fontsize=8.5)

    b2 = ax2.bar(xp, comp_pe, width=0.58, color=c_bars)
    ax2.axhline(med_pe, color=NAVY, linestyle="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for b in b2:
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.6, f"{b.get_height():.1f}x", ha="center", fontsize=8, fontweight="bold")
    ax2.set_xticks(xp); ax2.set_xticklabels(comp_tickers, fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 37); ax2.set_ylabel("NTM P/E (x)", fontweight="bold")
    ax2.set_title("NTM P/E Comparison", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=8.5)
    for a in (ax1, ax2):
        a.spines["top"].set_visible(False); a.spines["right"].set_visible(False)

    fig.suptitle("Figure 31 - Beverage & Consumer Staples Peer Valuation Multiples (Nov 27, 2026)", fontsize=12.5, fontweight="bold", y=1.01)
    finalize_chart(fig, None, "chart_31_peer_multiples_comparison.png",
                   "MNST_Financial_Model_2026-11-28.xlsx (Comparable Companies tab; Nov 27, 2026 market data & SEC filings).")
    generated.append(("chart_31_peer_multiples_comparison.png", "Valuation — Comps", "Peer Trading Multiples Comparison"))

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [6, 7, 8, 9, 10, 11]
    ff_lbls = [
        "DCF — Perpetuity Growth\n(30% Wt | Base $32.04)",
        "DCF — Exit EV/EBITDA\n(20% Wt | Base $41.25)",
        "Comps — EV / FY27E EBITDA\n(25% Wt | Base $39.65)",
        "Comps — FY27E NTM P/E\n(25% Wt | Base $39.43)",
        "Precedent Beverage M&A\n(0% Wt Cross-Check)",
        "52-Week Trading Range\n(Reference Only)"
    ]
    ff_lo = [float(ws_val.cell(r, 2).value) for r in ff_rows]
    ff_ba = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_hi = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    ff_cols = [NAVY, BLUE, GREEN, "#70AD47", ORANGE, LTGREY]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    yf = np.arange(len(ff_lbls))
    for i, (lo, ba, hi, col) in enumerate(zip(ff_lo, ff_ba, ff_hi, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor="white")
        ax.plot(ba, i, "D", color="white", markeredgecolor="black", markersize=6)
        ax.text(lo - 0.5, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 0.5, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f}")
    ax.axvline(tgt_px, color="black", linestyle="-", linewidth=2.0, label=f"12M Target Price: ${tgt_px:.2f} (SELL)")
    ax.invert_yaxis()
    ax.set_xlim(22, 56)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_yticks(yf)
    ax.set_yticklabels(ff_lbls, fontsize=9, fontweight="bold")
    ax.set_xlabel("Implied Value Per Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 32 - Monster Beverage (MNST) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    finalize_chart(fig, ax, "chart_32_valuation_football_field.png",
                   "MNST_Financial_Model_2026-11-28.xlsx (Valuation Summary tab; white diamonds denote Base midpoint).")
    generated.append(("chart_32_valuation_football_field.png", "Valuation Summary", "Valuation Football Field"))

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Prices & Probability-Weighted Value
    # -------------------------------------------------------------------------
    s_lbls = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
    s_vals = [float(ws_val["C24"].value), float(ws_val["C25"].value), float(ws_val["C27"].value), float(ws_val["C26"].value)]
    s_cols = [RED, NAVY, GOLD, GREEN]

    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    xs = np.arange(len(s_lbls))
    bars = ax.bar(xs, s_vals, width=0.52, color=s_cols, alpha=0.9)
    ax.axhline(curr_px, color="black", linestyle="--", lw=1.6, label=f"Current Share Price: ${curr_px:.2f}")
    for b, v in zip(bars, s_vals):
        ret = (v / curr_px - 1) * 100
        ax.text(b.get_x() + b.get_width()/2, v + 0.9, f"${v:.2f}\n({ret:+.1f}%)", ha="center", fontsize=9, fontweight="bold")
    ax.set_xticks(xs)
    ax.set_xticklabels(s_lbls, fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 54)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_ylabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 33 - Scenario Valuation Spectrum & Probability-Weighted Expected Value", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    finalize_chart(fig, ax, "chart_33_scenario_implied_prices.png",
                   "MNST_Financial_Model_2026-11-28.xlsx (Valuation Summary & Scenarios tabs; as of Nov 27, 2026).")
    generated.append(("chart_33_scenario_implied_prices.png", "Valuation Summary", "Scenario Implied Prices & Expected Value"))

    # -------------------------------------------------------------------------
    # CHART 34: Comps Margin vs. EV/EBITDA Valuation Scatter
    # -------------------------------------------------------------------------
    comp_om = [float(ws_comp.cell(r, 8).value) * 100 for r in list(range(6, 13)) + [20]]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    for i, (tkr, om, mult) in enumerate(zip(comp_tickers, comp_om, comp_ev_eb)):
        col = RED if tkr == "MNST" else (NAVY if tkr == "KO" else BLUE)
        sz = 180 if tkr == "MNST" else 110
        ax.scatter(om, mult, s=sz, color=col, edgecolors="black", linewidth=0.9, zorder=5)
        ox = 0.5 if tkr not in ("KO", "MNST") else (-2.6 if tkr == "MNST" else 0.5)
        oy = 0.4 if tkr != "MNST" else 0.9
        ax.text(om + ox, mult + oy, f"{tkr} ({mult:.1f}x)", fontsize=9, fontweight="bold", color=col)
    # Linear trendline across peers
    z = np.polyfit(comp_om[:-1], comp_ev_eb[:-1], 1)
    xp_line = np.linspace(12, 32, 50)
    ax.plot(xp_line, np.polyval(z, xp_line), color=GREY, linestyle="--", linewidth=1.2, label="Peer Regression Trendline")
    ax.set_xlim(12, 34)
    ax.set_ylim(10, 32)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("LTM Operating (EBIT) Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA Multiple (x)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 34 - Beverage Peers: Operating Margin vs. EV/EBITDA Valuation", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finalize_chart(fig, ax, "chart_34_peer_margin_vs_multiple_scatter.png",
                   "MNST_Financial_Model_2026-11-28.xlsx (Comparable Companies tab; Nov 27, 2026).")
    generated.append(("chart_34_peer_margin_vs_multiple_scatter.png", "Valuation — Comps", "Peer Operating Margin vs. EV/EBITDA Scatter"))

    # -------------------------------------------------------------------------
    # Verify ALL PNGs & Write chart_index.txt
    # -------------------------------------------------------------------------
    idx_lines = [
        "MONSTER BEVERAGE CORPORATION (NASDAQ: MNST) — CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI PNG | Total Generated Charts: " + str(len(generated)),
        "=" * 86,
        "",
        "GENERATED CHARTS:",
    ]
    for fname, sec, desc in generated:
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w, h = im.size
        kb = fpath.stat().st_size / 1024.0
        idx_lines.append(f"  - {fname:<46s} | {sec:<28s} | {desc} ({w}x{h}px, {kb:.0f} KB)")

    idx_lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "  - chart_09 (Customer Cohort / Retention): Not applicable/disclosed — MNST sells through CPG/Coca-Cola bottlers, not SaaS subscriptions.",
        "  - chart_19 / chart_20 (SaaS CAC / LTV Unit Economics): Not applicable to CPG energy beverage business model.",
        "  - chart_26 (Debt Maturity Schedule): Omitted — MNST repaid 100% of its $750M term loan in April 2025 and carries $0 funded bank debt as of Q3 2026.",
    ]

    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated and verified {len(generated)} charts in {OUT_DIR}")
    for line in idx_lines[4:4+len(generated)+1]:
        print(line)


if __name__ == "__main__":
    main()
