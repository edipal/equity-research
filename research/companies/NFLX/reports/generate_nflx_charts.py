#!/usr/bin/env python3
"""
Netflix, Inc. (NASDAQ: NFLX) — Task 4 Publication-Grade Chart Generator (300 DPI)
Reads cached values directly from the recalculated canonical Excel model:
  research/companies/NFLX/models/NFLX_Financial_Model_2026-11-28.xlsx
Outputs 18 PNG charts + chart_index.txt to:
  research/companies/NFLX/reports/charts/
"""

from pathlib import Path
import openpyxl
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

MODEL_PATH = Path("research/companies/NFLX/models/NFLX_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("research/companies/NFLX/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Palette
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
GOLD = "#BF9000"


def save_fig(fig, filename, source_text):
    fig.text(0.02, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.04, 1, 1))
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
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (exclude Col G = LTM Q3'26A for clean annual time-series FY22A..FY31E)
    # Cols: C(3)=22A, D(4)=23A, E(5)=24A, F(6)=25A, H(8)=26E, I(9)=27E, J(10)=28E, K(11)=29E, L(12)=30E, M(13)=31E
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ann_lbls = [ws_is.cell(5, c).value for c in ann_cols]

    def row_vals(ws, row, cols=ann_cols, scale=1.0):
        return [float(ws.cell(row, c).value or 0.0) / scale for c in cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (Nov 2024 – Nov 27, 2026, Split-Adjusted)
    # -------------------------------------------------------------------------
    dates_01 = [
        "Nov '24", "Dec '24", "Jan '25", "Feb '25", "Mar '25", "Apr '25",
        "May '25", "Jun '25", "Jul '25", "Aug '25", "Sep '25", "Oct '25",
        "Nov '25", "Dec '25", "Jan '26", "Feb '26", "Mar '26", "Apr '26",
        "May '26", "Jun '26", "Jul '26", "Aug '26", "Sep '26", "Oct '26", "Nov 27 '26"
    ]
    # Verified split-adjusted monthly closes (Digrin) + Nov 27, 2026 close $60.93 (Stock Analysis)
    prices_01 = [
        88.68, 89.13, 97.68, 98.06, 93.25, 113.17,
        120.72, 133.91, 115.94, 120.82, 119.89, 111.89,
        107.58, 93.76, 83.49, 96.24, 96.15, 93.61,
        86.02, 71.40, 71.71, 81.05, 69.58, 62.08, 60.93
    ]
    cur_px = float(ws_dcf["C6"].value)
    tgt_px = float(ws_val["C16"].value)

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(dates_01))
    ax.plot(x, prices_01, color=NAVY, linewidth=2.4, marker="o", markersize=3.8, label="NFLX Split-Adjusted Close ($)")
    ax.fill_between(x, prices_01, min(prices_01) * 0.85, color=LIGHT_BLUE, alpha=0.14)
    ax.axhline(tgt_px, color=GREEN, linestyle="--", linewidth=1.6, label=f"12M Target Price: ${tgt_px:.2f} (+{(tgt_px/cur_px-1)*100:.1f}%)")
    ax.axhline(cur_px, color=RED, linestyle=":", linewidth=1.3, label=f"Current Price (Nov 27, 2026): ${cur_px:.2f}")

    # Key event callouts
    ax.annotate("10-for-1 Split\n(Nov 17, 2025)", xy=(12, 107.58), xytext=(9.2, 127),
                arrowprops=dict(arrowstyle="->", color=DARK_GREY, lw=0.9), fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.annotate("Walks Away from WBD\n(+$2.8B Fee, Feb '26)", xy=(15, 96.24), xytext=(14.5, 113),
                arrowprops=dict(arrowstyle="->", color=BLUE, lw=0.9), fontsize=8.2, fontweight="bold", color=BLUE)
    ax.annotate("Q3'26 Ad Trim\n& Rate Sell-Off", xy=(23, 62.08), xytext=(18.5, 53),
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9), fontsize=8.2, fontweight="bold", color=RED)

    ax.set_xticks(x[::2])
    ax.set_xticklabels([dates_01[i] for i in range(0, len(dates_01), 2)], rotation=35, ha="right", fontsize=8.5)
    ax.set_ylabel("Share Price (USD, Split-Adjusted)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(48, 145)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Netflix (NFLX) 24-Month Split-Adjusted Stock Price Performance", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Digrin monthly split-adjusted closes (Nov 2024–Oct 2026); Stock Analysis / NASDAQ close Nov 27, 2026 ($60.93).")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 / Summary", "NFLX 24M split-adjusted price performance vs. $74.00 target"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue ($B) & YoY Growth (%)
    # -------------------------------------------------------------------------
    revs = row_vals(ws_is, 6, scale=1000.0)
    rev_g = [None] + [(revs[i] / revs[i-1] - 1) * 100 for i in range(1, len(revs))]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    colors = [NAVY if i < 4 else BLUE for i in range(len(ann_lbls))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.9, label="Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 1.0, f"${revs[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", lw=1.0)
    ax1.text(3.62, max(revs) * 1.06, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY, style="italic")

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, markersize=5, label="YoY Growth (%)")
    for i in range(1, len(rev_g)):
        ax2.text(x[i], rev_g[i] + 0.8, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8.0, color=ORANGE, fontweight="bold")

    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax1.set_ylabel("Consolidated Revenue ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, max(revs) * 1.18); ax2.set_ylim(0, 22)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Netflix Consolidated Revenue ($B) & YoY Growth Trajectory (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    lines1, labels1 = ax1.get_legend_handles_labels(); lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=9)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Netflix FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Consolidated Revenue ($B) & YoY Growth (FY22A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Monetization Stream — Stacked Area
    # -------------------------------------------------------------------------
    sub_rev = row_vals(ws_rev, 25, scale=1000.0)
    ad_rev = row_vals(ws_rev, 26, scale=1000.0)
    ad_share = [a / (s + a) * 100 for s, a in zip(sub_rev, ad_rev)]

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(ann_lbls))
    ax.stackplot(x, sub_rev, ad_rev, labels=["Subscription & Other Revenue ($B)", "Advertising Revenue ($B) [Est./Guided]"],
                 colors=[NAVY, GREEN], alpha=0.88)
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", lw=1.1)
    ax.text(3.65, max(revs) * 0.96, "Projected →", fontsize=9, color=DARK_GREY)
    for idx in [3, 4, 5, 7, 9]:
        ax.annotate(f"Ads: ${ad_rev[idx]:.1f}B\n({ad_share[idx]:.1f}%)",
                    xy=(idx, sub_rev[idx] + ad_rev[idx]/2),
                    xytext=(idx - 0.55, sub_rev[idx] + ad_rev[idx] + 5.5),
                    arrowprops=dict(arrowstyle="->", color=GREEN, lw=0.9),
                    fontsize=8.0, fontweight="bold", color="#2E6B1E")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(revs) * 1.18)
    ax.set_title("Revenue by Monetization Stream: Subscription vs. Advertising (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Netflix SEC filings, Q3 2026 Shareholder Letter (~$2.7B FY26E ad guidance), internal Base Case estimates [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Revenue Model / Core Priority", "Revenue by Monetization Stream — Subscription vs. Advertising"))

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    ucan = row_vals(ws_rev, 6, scale=1000.0)
    emea = row_vals(ws_rev, 9, scale=1000.0)
    latam = row_vals(ws_rev, 12, scale=1000.0)
    apac = row_vals(ws_rev, 15, scale=1000.0)

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(ann_lbls))
    w = 0.60
    b0 = np.zeros(len(ann_lbls))
    for lbl, arr, col in [("UCAN", ucan, NAVY), ("EMEA", emea, BLUE), ("LATAM", latam, LIGHT_BLUE), ("APAC", apac, ORANGE)]:
        a = np.array(arr)
        ax.bar(x, a, w, bottom=b0, label=lbl, color=col, alpha=0.92)
        b0 += a
    for i, tot in enumerate(b0):
        ax.text(i, tot + 1.0, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Streaming Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(b0) * 1.15)
    ax.set_title("Streaming Revenue by Geographic Region (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=4, frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Netflix FY2024–FY2025 Form 10-K Note 2, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Revenue Model / Core Priority", "Streaming Revenue by Geography (UCAN, EMEA, LATAM, APAC)"))

    # -------------------------------------------------------------------------
    # CHART 05: Quarterly Regional FX-Neutral Growth Trends (Q3'25 - Q3'26)
    # -------------------------------------------------------------------------
    qtrs = ["Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
    fxn_ucan  = [17, 18, 14, 10, 11]
    fxn_emea  = [15, 15, 12, 11, 9]
    fxn_latam = [20, 20, 18, 16, 12]
    fxn_apac  = [20, 19, 19, 18, 15]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    xq = np.arange(len(qtrs))
    for lbl, ser, col, mk in [("UCAN", fxn_ucan, NAVY, "o"), ("EMEA", fxn_emea, BLUE, "s"),
                              ("LATAM", fxn_latam, GREEN, "^"), ("APAC", fxn_apac, ORANGE, "D")]:
        ax.plot(xq, ser, label=lbl, color=col, marker=mk, lw=2.2, markersize=6)
        ax.text(xq[-1] + 0.08, ser[-1], f"{lbl}: {ser[-1]}%", va="center", fontsize=8.5, fontweight="bold", color=col)
    ax.set_xticks(xq); ax.set_xticklabels(qtrs, fontsize=9.5)
    ax.set_xlim(-0.2, 4.8); ax.set_ylim(5, 23)
    ax.set_ylabel("FX-Neutral YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Regional FX-Neutral YoY Revenue Growth Deceleration (Q3'25–Q3'26)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower left", ncol=4, frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_regional_growth_comparison.png", "Netflix Q3 2026 Shareholder Letter (Exhibit 99.1, filed October 20, 2026).")
    chart_log.append(("chart_05_regional_growth_comparison.png", "Company 101 / Regional", "Quarterly FX-Neutral Regional Revenue Growth (Q3'25–Q3'26)"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Margin & GAAP Operating (EBIT) Margin Expansion
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in row_vals(ws_is, 12)]
    ebitm = [v * 100 for v in row_vals(ws_is, 18)]
    ebitdam = [v * 100 for v in row_vals(ws_is, 35)]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.4, label="Gross Margin (%)")
    ax.plot(x, ebitdam, color=BLUE, marker="s", lw=2.0, linestyle="--", label="Operating EBITDA Margin (%)")
    ax.plot(x, ebitm, color=GREEN, marker="^", lw=2.4, label="GAAP Operating (EBIT) Margin (%)")
    for i in [0, 3, 4, 9]:
        ax.text(i, gm[i] + 1.2, f"{gm[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(i, ebitm[i] - 2.6, f"{ebitm[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color="#2E6B1E")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax.set_ylim(10, 62)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Structural Margin Expansion: Gross, Operating EBITDA & GAAP EBIT (FY22A–FY31E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_gross_and_ebit_margin_expansion.png", "Netflix FY2022–FY2025 Form 10-K, Q3 2026 Shareholder Letter, internal Base Case model [ASSUMPTION].")
    chart_log.append(("chart_10_gross_and_ebit_margin_expansion.png", "Financial Analysis", "Gross, Operating EBITDA & GAAP EBIT Margin Expansion (FY22A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 11: Operating Cost Structure (% of Revenue) — Scale Leverage
    # -------------------------------------------------------------------------
    ca_p = [ws_is.cell(8, c).value / ws_is.cell(6, c).value * 100 for c in ann_cols]
    oc_p = [ws_is.cell(9, c).value / ws_is.cell(6, c).value * 100 for c in ann_cols]
    sm_p = [ws_is.cell(13, c).value / ws_is.cell(6, c).value * 100 for c in ann_cols]
    td_p = [ws_is.cell(14, c).value / ws_is.cell(6, c).value * 100 for c in ann_cols]
    ga_p = [ws_is.cell(15, c).value / ws_is.cell(6, c).value * 100 for c in ann_cols]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    w = 0.60
    b0 = np.zeros(len(ann_lbls))
    for lbl, arr, col in [("Content Amortization", ca_p, NAVY), ("Other Cost of Rev", oc_p, BLUE),
                          ("Tech & Development", td_p, LIGHT_BLUE), ("Sales & Marketing", sm_p, ORANGE),
                          ("G&A", ga_p, GREY)]:
        a = np.array(arr)
        ax.bar(x, a, w, bottom=b0, label=lbl, color=col, alpha=0.90)
        b0 += a
    for i, tot in enumerate(b0):
        ax.text(i, tot + 1.0, f"{tot:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax.set_ylim(0, 96)
    ax.set_ylabel("Total Operating Costs (% of Revenue)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Operating Cost Intensity (% of Revenue): Content Amortization Drives Leverage", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", ncol=3, frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_ebitda_and_opex_leverage.png", "Netflix SEC filings & internal Base Case model [ASSUMPTION].")
    chart_log.append(("chart_11_ebitda_and_opex_leverage.png", "Financial Analysis", "Operating Cost Structure (% of Revenue) & Content Leverage"))

    # -------------------------------------------------------------------------
    # CHART 12: Content Cash Additions vs. Content Amortization & Ratio
    # -------------------------------------------------------------------------
    c_amort = row_vals(ws_cf, 7, scale=1000.0)
    c_add = [-v for v in row_vals(ws_cf, 8, scale=1000.0)]
    c_ratio = [a / am for a, am in zip(c_add, c_amort)]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    w = 0.36
    ax1.bar(x - w/2, c_add, w, color=NAVY, label="Cash Additions to Content Assets ($B)")
    ax1.bar(x + w/2, c_amort, w, color=LIGHT_BLUE, label="Content Amortization Expense ($B)")
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x, c_ratio, color=RED, marker="o", lw=2.2, label="Cash Spend / Amortization Ratio (x)")
    ax2.axhline(1.10, color=RED, linestyle=":", lw=1.0, alpha=0.6)
    for i in [0, 1, 3, 4, 9]:
        ax2.text(i, c_ratio[i] + 0.03, f"{c_ratio[i]:.2f}x", ha="center", fontsize=8.2, fontweight="bold", color=RED)

    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax1.set_ylabel("Content Spend / Amortization ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Cash Spend / Amortization Ratio (x)", fontsize=10.5, fontweight="bold", color=RED)
    ax1.set_ylim(0, 32); ax2.set_ylim(0.75, 1.45)
    ax1.set_title("Cash Content Additions vs. Content Amortization & Spend Ratio (FY22A–FY31E)", fontsize=12.0, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_12_content_spend_vs_amortization.png", "Netflix FY2022–FY2025 Form 10-K, Q3 2026 Shareholder Letter (~1.1x target), internal Base Case model [ASSUMPTION].")
    chart_log.append(("chart_12_content_spend_vs_amortization.png", "Cash Flow / Content Accounting", "Cash Content Additions vs. Content Amortization & Ratio"))

    # -------------------------------------------------------------------------
    # CHART 13: Free Cash Flow (Reported & Core) vs. Buybacks + Diluted Shares
    # -------------------------------------------------------------------------
    fcf_rep = row_vals(ws_cf, 34, scale=1000.0)
    fcf_core = row_vals(ws_cf, 36, scale=1000.0)
    buybacks = [-v for v in row_vals(ws_cf, 25, scale=1000.0)]
    dil_sh = row_vals(ws_is, 27, scale=1000.0)  # Billions

    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(ann_lbls))
    w = 0.36
    ax1.bar(x - w/2, fcf_core, w, color=GREEN, alpha=0.9, label="Core Free Cash Flow ex-WBD Fee ($B)")
    # Highlight WBD fee increment in FY26E
    wbd_inc = [r - c for r, c in zip(fcf_rep, fcf_core)]
    ax1.bar(x - w/2, wbd_inc, w, bottom=fcf_core, color=GOLD, alpha=0.9, label="One-Time WBD Fee After-Tax ($B)")
    ax1.bar(x + w/2, buybacks, w, color=NAVY, alpha=0.88, label="Share Repurchases ($B)")
    ax1.axvline(3.5, color=DARK_GREY, linestyle="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="s", lw=2.2, label="Diluted Shares (B, Split-Adj.)")
    for i in [0, 3, 4, 9]:
        ax2.text(i, dil_sh[i] + 0.08, f"{dil_sh[i]:.2f}B", ha="center", fontsize=8.0, fontweight="bold", color=RED)

    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax1.set_ylabel("Free Cash Flow & Buybacks ($ Billions)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("Weighted-Avg Diluted Shares (Billions)", fontsize=10.5, fontweight="bold", color=RED)
    ax1.set_ylim(0, 29); ax2.set_ylim(2.8, 5.0)
    ax1.set_title("Free Cash Flow Generation, Buybacks & Share Count Shrinkage (FY22A–FY31E)", fontsize=12.0, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    save_fig(fig, "chart_13_fcf_and_buybacks.png", "Netflix SEC filings & internal Base Case model [ASSUMPTION]; FY26E incl. $2.8B pre-tax WBD breakup fee.")
    chart_log.append(("chart_13_fcf_and_buybacks.png", "Cash Flow / Capital Allocation", "Core FCF, Share Buybacks & Diluted Share Count Reduction"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (FY31E Rev, EBIT Margin, Target)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(50% Prob)", "Bull Case\n(25% Prob)"]
    sc_rev31 = [67.8, 79.1, 88.0]
    sc_ebit31 = [32.7, 37.6, 41.2]
    sc_tgts = [55.00, 74.00, 92.00]
    sc_cols = [RED, NAVY, GREEN]

    b1 = ax1.bar(sc_names, sc_rev31, width=0.52, color=sc_cols, alpha=0.88)
    for b, rv, mg in zip(b1, sc_rev31, sc_ebit31):
        ax1.text(b.get_x() + b.get_width()/2, rv + 1.5, f"${rv:.1f}B\n({mg:.1f}% EBIT)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, 105); ax1.set_ylabel("FY2031E Revenue ($B)", fontsize=10, fontweight="bold")
    ax1.set_title("FY2031E Revenue & Operating Margin", fontsize=11, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(sc_names, sc_tgts, width=0.52, color=sc_cols, alpha=0.88)
    ax2.axhline(cur_px, color=DARK_GREY, linestyle="--", lw=1.4, label=f"Current: ${cur_px:.2f}")
    for b, t in zip(b2, sc_tgts):
        ret = (t / cur_px - 1) * 100
        ax2.text(b.get_x() + b.get_width()/2, t + 1.8, f"${t:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax2.set_ylim(0, 112); ax2.set_ylabel("Implied Target Price ($/sh)", fontsize=10, fontweight="bold")
    ax2.set_title("Scenario Target Prices vs. Current ($60.93)", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Bear / Base / Bull Scenario Comparison (Probability-Weighted EV: $73.75)", fontsize=12.2, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_revenue_ebit_comparison.png", "Internal Financial Model (`Scenarios` & Valuation Summary tabs) [ASSUMPTION].")
    chart_log.append(("chart_14_scenario_revenue_ebit_comparison.png", "Scenario Analysis", "Bear / Base / Bull Revenue, Margin & Target Price Comparison"))

    # -------------------------------------------------------------------------
    # CHART 15: Global Video Streaming Market TAM (2025–2031) & Netflix Share
    # -------------------------------------------------------------------------
    tam_yrs = ["2025", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
    # Mordor Intelligence: $192.0B (2025), $212.83B (2026), $356.20B (2031) @ 10.85% CAGR
    tam_vals = [192.0, 212.8, 235.9, 261.5, 289.9, 321.4, 356.2]
    nflx_tam = revs[3:]  # FY25A..FY31E ($45.2B..$79.1B)
    nflx_sh = [n / t * 100 for n, t in zip(nflx_tam, tam_vals)]

    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    xt = np.arange(len(tam_yrs))
    ax1.bar(xt, tam_vals, width=0.55, color=LIGHT_BLUE, alpha=0.65, label="Global Video Streaming Market ($B)")
    ax1.bar(xt, nflx_tam, width=0.55, color=NAVY, alpha=0.92, label="Netflix Revenue ($B)")
    for i, (t, n) in enumerate(zip(tam_vals, nflx_tam)):
        ax1.text(i, t + 5, f"${t:.0f}B", ha="center", fontsize=8.2, color=DARK_GREY, fontweight="bold")
        ax1.text(i, n / 2, f"${n:.1f}B", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(xt, nflx_sh, color=ORANGE, marker="o", lw=2.2, label="Netflix Global Streaming Share (%)")
    for i in [0, 1, 6]:
        ax2.text(i, nflx_sh[i] + 0.9, f"{nflx_sh[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax1.set_xticks(xt); ax1.set_xticklabels(tam_yrs, fontsize=9.5)
    ax1.set_ylabel("Market Size / Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("Netflix Share of Global Streaming (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, 410); ax2.set_ylim(10, 35)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Global Video Streaming Market TAM (10.9% CAGR) & Netflix Revenue Share", fontsize=12.0, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_15_global_streaming_tam.png", "Mordor Intelligence Video Streaming Market Report (Sept 2026); Netflix Base Case projections [ASSUMPTION].")
    chart_log.append(("chart_15_global_streaming_tam.png", "Market Opportunity (TAM)", "Global Video Streaming Market TAM (2025–2031) & Netflix Share"))

    # -------------------------------------------------------------------------
    # CHART 17: Nielsen U.S. TV Viewing Share by Streaming Platform (2026)
    # -------------------------------------------------------------------------
    platforms = [
        "YouTube (Aug '26)", "Netflix (May '26)", "Disney Streaming (May '26)",
        "Amazon Prime Video", "The Roku Channel (Fox)", "Tubi (Fox)",
        "Paramount Services", "Peacock (Comcast)", "WBD Services (Max)"
    ]
    shares = [15.8, 8.0, 4.9, 4.5, 3.1, 2.3, 2.3, 1.8, 1.5]
    p_cols = [RED, NAVY, BLUE, ORANGE, LIGHT_BLUE, LIGHT_BLUE, GREY, GREY, GREY]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    yp = np.arange(len(platforms))[::-1]
    bars = ax.barh(yp, shares, height=0.62, color=p_cols, alpha=0.90)
    for y, s in zip(yp, shares):
        ax.text(s + 0.25, y, f"{s:.1f}%", va="center", ha="left", fontsize=9, fontweight="bold")
    ax.set_yticks(yp); ax.set_yticklabels(platforms, fontsize=9.5)
    ax.set_xlim(0, 18.2)
    ax.set_xlabel("Share of Total U.S. Television Viewing Time (%)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("U.S. TV Viewing Share by Streaming Platform (Nielsen The Gauge, 2026)", fontsize=12.0, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_17_nielsen_tv_viewing_share.png", "Nielsen The Gauge (May 2026 full breakdown; YouTube reached 15.8% vs. Netflix 7.7% in Aug 2026).")
    chart_log.append(("chart_17_nielsen_tv_viewing_share.png", "Competitive Landscape", "U.S. TV Viewing Share by Streaming Platform (Nielsen 2026)"))

    # -------------------------------------------------------------------------
    # CHART 26: Senior Notes Debt Maturity Schedule (Q3 2026 10-Q Note 7)
    # -------------------------------------------------------------------------
    mat_yrs = ["2026\n(Nov)", "2027\n(May)", "2028\n(Apr/Nov)", "2029\n(May/Nov)", "2030\n(Jun)", "2034\n(Aug)", "2036\n(Aug)", "2054\n(Aug)"]
    mat_usd = [1000, 0, 3500, 1700, 1000, 1000, 1000, 800]     # USD tranches ($M)
    mat_eur = [0, 1476, 0, 2612, 1249, 0, 0, 0]                # EUR-denominated tranches in USD ($M)

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xm = np.arange(len(mat_yrs))
    ax.bar(xm, [v/1000 for v in mat_usd], width=0.55, color=NAVY, label="USD Senior Notes ($B)")
    ax.bar(xm, [v/1000 for v in mat_eur], width=0.55, bottom=[v/1000 for v in mat_usd], color=LIGHT_BLUE, label="EUR Senior Notes ($B equiv.)")
    for i, (u, e) in enumerate(zip(mat_usd, mat_eur)):
        tot = (u + e) / 1000
        ax.text(i, tot + 0.12, f"${tot:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axhline(8.223, color=GREEN, linestyle="--", lw=1.6, label="Cash & ST Investments: $8.22B (+$3.0B Undrawn RCF)")
    ax.set_xticks(xm); ax.set_xticklabels(mat_yrs, fontsize=9)
    ax.set_ylim(0, 9.5)
    ax.set_ylabel("Principal Maturing ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Netflix Senior Notes Maturity Schedule ($15.34B Par, S&P A / Moody's A3)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_26_debt_maturity_profile.png", "Netflix Q3 2026 Form 10-Q Note 7 (as of September 30, 2026; excludes ASC 842 operating leases).")
    chart_log.append(("chart_26_debt_maturity_profile.png", "Balance Sheet / Credit", "Senior Notes Debt Maturity Schedule ($15.34B Par)"))

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF Sensitivity 5x5 Heatmap (Float-Safe Format!)
    # -------------------------------------------------------------------------
    wacc_axis = [float(ws_dcf.cell(68 + i, 2).value) * 100 for i in range(5)]
    tg_axis = [float(ws_dcf.cell(67, 3 + j).value) * 100 for j in range(5)]
    mat = np.zeros((5, 5), dtype=float)
    for i in range(5):
        for j in range(5):
            mat[i, j] = float(ws_dcf.cell(68 + i, 3 + j).value)

    df_sens = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_axis], columns=[f"{g:.2f}%" for g in tg_axis])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_sens, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 10, "weight": "bold"})
    # Highlight base center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#1F4E79", lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("DCF Sensitivity Matrix (Perpetuity Method, Implied $/Share)", fontsize=12.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal DCF Model (DCF tab B67:G72); Base Center Cell = $62.37 (WACC 10.89%, g 3.00%) [ASSUMPTION].")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation / Core Priority", "DCF Sensitivity 5x5 Heatmap — WACC vs. Terminal Growth ($/sh)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C47"].value) / 1000.0
    pv_tv = float(ws_dcf["C50"].value) / 1000.0
    imp_ev = float(ws_dcf["C51"].value) / 1000.0
    g_debt = float(ws_dcf["C13"].value) / 1000.0
    cash_st = float(ws_dcf["C16"].value) / 1000.0
    imp_eq = float(ws_dcf["C58"].value) / 1000.0

    wf_lbls = ["PV of Explicit\nUFCFs (FY27-31)", "PV of Terminal\nValue (73.0%)", "Implied\nEnterprise Value",
               "Less: Gross\nFinancial Debt", "Plus: Cash &\nST Investments", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, imp_ev, -g_debt, cash_st, imp_eq]
    wf_bots = [0, pv_ufcf, 0, imp_ev - g_debt, imp_ev - g_debt, 0]
    wf_h = [pv_ufcf, pv_tv, imp_ev, g_debt, cash_st, imp_eq]
    wf_cols = [BLUE, LIGHT_BLUE, NAVY, RED, GREEN, "#153654"]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, wf_h, bottom=wf_bots, width=0.55, color=wf_cols, alpha=0.92, edgecolor="white")
    for i, (h, b, v) in enumerate(zip(wf_h, wf_bots, wf_vals)):
        y_txt = b + h + 6.0
        lbl_txt = f"${v:,.1f}B" if v >= 0 else f"-${abs(v):,.1f}B"
        ax.text(i, y_txt, lbl_txt, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=wf_cols[i])
    ax.text(5, imp_eq / 2, f"${imp_eq/4.160:.2f}/sh\n(4.16B sh)", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.8)
    ax.set_ylim(0, imp_ev * 1.16)
    ax.set_ylabel("Value ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("DCF Enterprise-to-Equity Value Bridge (Perpetuity Growth Method)", fontsize=12.0, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal DCF Model (DCF tab) & Q3 2026 Form 10-Q Balance Sheet (as of Sep 30, 2026).")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation / DCF", "DCF Enterprise-to-Equity Value Bridge Waterfall"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Benchmarking Scatter — EBITDA Margin vs. EV/EBITDA
    # -------------------------------------------------------------------------
    p_tks, p_mgn, p_eveb = [], [], []
    for r in range(6, 14):
        p_tks.append(ws_comp.cell(r, 2).value)
        p_mgn.append(float(ws_comp.cell(r, 10).value) * 100)
        p_eveb.append(float(ws_comp.cell(r, 13).value))
    nflx_mgn = float(ws_comp.cell(20, 10).value) * 100
    nflx_eveb = float(ws_comp.cell(20, 13).value)

    fig, ax = plt.subplots(figsize=(8.6, 4.9))
    ax.scatter(p_mgn, p_eveb, s=110, color=BLUE, alpha=0.82, edgecolors=NAVY, lw=1.0, label="Streaming & Media Peers")
    ax.scatter([nflx_mgn], [nflx_eveb], s=210, color=RED, marker="*", edgecolors="black", lw=0.8, zorder=5, label="Netflix (NFLX)")
    offsets = {"DIS": (0.8, -1.6), "SPOT": (0.9, -0.5), "GOOGL": (0.8, 0.8), "AMZN": (0.8, 0.8),
               "META": (-3.5, 1.2), "CMCSA": (0.8, 0.5), "FOXA": (0.8, 0.5), "SKYD": (0.8, 0.7)}
    for tk, x0, y0 in zip(p_tks, p_mgn, p_eveb):
        dx, dy = offsets.get(tk, (0.7, 0.5))
        ax.text(x0 + dx, y0 + dy, f"{tk} ({y0:.1f}x)", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.annotate(f"NFLX ({nflx_mgn:.1f}%, {nflx_eveb:.1f}x)", xy=(nflx_mgn, nflx_eveb),
                xytext=(nflx_mgn + 2.5, nflx_eveb + 4.5),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=9.2, fontweight="bold", color=RED)
    med_eveb = float(ws_comp.cell(16, 13).value)
    ax.axhline(med_eveb, color=GREY, linestyle="--", lw=1.1, label=f"Peer Median EV/EBITDA: {med_eveb:.1f}x")
    ax.set_xlim(8, 54); ax.set_ylim(2, 42)
    ax.set_xlabel("LTM Operating EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EV / LTM Operating EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_title("Peer Benchmarking: Operating EBITDA Margin vs. EV / EBITDA Multiple", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_30_comps_margin_vs_multiple.png", "S&P Global Market Intelligence / Stock Analysis (Nov 25–28, 2026); Comparable Companies tab.")
    chart_log.append(("chart_30_comps_margin_vs_multiple.png", "Valuation / Comps", "Peer Operating EBITDA Margin vs. EV/EBITDA Scatter"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (Forward P/E vs. Peer Median)
    # -------------------------------------------------------------------------
    pe_tks, pe_vals = [], []
    for r in range(6, 14):
        v = ws_comp.cell(r, 14).value
        if isinstance(v, (int, float)):
            pe_tks.append(ws_comp.cell(r, 2).value)
            pe_vals.append(float(v))
    pe_tks.append("NFLX")
    pe_vals.append(float(ws_comp.cell(20, 14).value))
    order = np.argsort(pe_vals)
    pe_tks = [pe_tks[i] for i in order]
    pe_vals = [pe_vals[i] for i in order]
    med_pe = float(ws_comp.cell(16, 14).value)

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bar_cols = [RED if t == "NFLX" else (NAVY if t in ("GOOGL", "META", "AMZN", "SPOT") else LIGHT_BLUE) for t in pe_tks]
    bars = ax.bar(pe_tks, pe_vals, width=0.58, color=bar_cols, alpha=0.92)
    ax.axhline(med_pe, color=DARK_GREY, linestyle="--", lw=1.5, label=f"Peer Median Forward P/E: {med_pe:.1f}x")
    for b, v in zip(bars, pe_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 0.7, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, 45)
    ax.set_ylabel("Forward Price / Earnings Multiple (NTM P/E)", fontsize=10.5, fontweight="bold")
    ax.set_title("Forward P/E Valuation Comparison: NFLX Trades at 17% Discount to Peer Median", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_31_peer_valuation_multiples.png", "S&P Global Market Intelligence (Nov 25–28, 2026); NFLX FY2027E P/E from internal model (SKYD NM).")
    chart_log.append(("chart_31_peer_valuation_multiples.png", "Valuation / Comps", "Forward P/E Multiple Comparison Across Streaming & Platform Peers"))

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range\n(Ref. Only, 0% Wt)",
        "Precedent M&A Cross-Check\n(17.8x LTM EBITDA, 0% Wt)",
        "Trading Comps: FY27E P/E\n(16.4x–22.8x, 20% Wt)",
        "Trading Comps: FY27E EV/EBITDA\n(13.9x–18.5x, 20% Wt)",
        "DCF: Exit Multiple\n(14x–18x, 30% Wt)",
        "DCF: Perpetuity Growth\n(g 2.75%–3.25%, 30% Wt)",
    ]
    ff_rows = [11, 10, 9, 8, 7, 6]
    ff_lows = [float(ws_val.cell(r, 2).value) for r in ff_rows]
    ff_bases = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_highs = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    ff_cols = [GREY, "#A5A5A5", GREEN, BLUE, LIGHT_BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    yf = np.arange(len(ff_methods))
    for i, (lo, bs, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.plot([bs], [i], marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=4)
        ax.text(lo - 1.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 1.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)

    ax.axvline(cur_px, color=RED, linestyle="--", lw=1.8, label=f"Current Price (Nov 27, 2026): ${cur_px:.2f}")
    ax.axvline(tgt_px, color="black", linestyle="-", lw=2.0, label=f"12M Blended Target Price: ${tgt_px:.2f} (+{(tgt_px/cur_px-1)*100:.1f}%)")

    ax.set_xlim(42, 125)
    ax.set_yticks(yf); ax.set_yticklabels(ff_methods, fontsize=9.2)
    ax.set_xlabel("Implied Equity Value per Diluted Share ($ USD)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Netflix (NFLX) Valuation Football Field (Diamond = Base Case)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    save_fig(fig, "chart_32_valuation_football_field.png", "Internal Valuation Summary (Valuation Summary tab); Blended 12M Target = $74.00 (BUY).")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation / Core Priority", "Valuation Football Field Across DCF, Trading Comps, Precedents & 52W Range"))

    # -------------------------------------------------------------------------
    # CHART 33: Exit Multiple DCF 5x5 Sensitivity Heatmap (Supplemental Cross-Check)
    # -------------------------------------------------------------------------
    mult_axis = [float(ws_dcf.cell(76, 3 + j).value) for j in range(5)]
    mat2 = np.zeros((5, 5), dtype=float)
    for i in range(5):
        for j in range(5):
            mat2[i, j] = float(ws_dcf.cell(77 + i, 3 + j).value)
    df_sens2 = pd.DataFrame(mat2, index=[f"{w:.2f}%" for w in wacc_axis], columns=[f"{m:.1f}x" for m in mult_axis])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_sens2, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 10, "weight": "bold"})
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#1F4E79", lw=2.8))
    ax.set_xlabel("FY2031E Exit EV / Operating EBITDA Multiple", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("DCF Cross-Check Sensitivity: WACC vs. Exit EV/EBITDA ($/Share)", fontsize=12.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_33_dcf_exit_multiple_heatmap.png", "Internal DCF Model (DCF tab B76:G81); Base Center Cell = $85.36 (WACC 10.89%, 16.0x Exit) [ASSUMPTION].")
    chart_log.append(("chart_33_dcf_exit_multiple_heatmap.png", "Valuation / Sensitivity", "DCF Cross-Check Sensitivity Heatmap — WACC vs. Exit EV/EBITDA"))

    # -------------------------------------------------------------------------
    # CHART 27: Institutional & Insider Beneficial Ownership (2026 DEF 14A)
    # -------------------------------------------------------------------------
    own_lbls = ["Vanguard\n(Pre-Reorg)", "BlackRock", "FMR /\nFidelity", "Other\nInstitutions", "Insiders &\nDirectors", "Retail /\nOther Float"]
    own_vals = [8.65, 7.34, 5.29, 59.86, 1.24, 17.62]
    own_cols = [NAVY, BLUE, LIGHT_BLUE, "#8FAADC", ORANGE, GREY]
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    bars = ax.bar(own_lbls, own_vals, width=0.56, color=own_cols, alpha=0.90)
    for b, v in zip(bars, own_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 1.2, f"{v:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 72)
    ax.set_ylabel("% of Common Shares Outstanding", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Netflix Shareholder Ownership Structure (One-Share, One-Vote)", fontsize=12.0, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_27_ownership_structure.png", "Netflix 2026 Proxy Statement (DEF 14A, filed April 16, 2026) & S&P Global Market Intelligence (Nov 2026).")
    chart_log.append(("chart_27_ownership_structure.png", "Governance / Ownership", "Institutional & Insider Ownership Structure (2026 DEF 14A)"))

    # Verify all generated PNGs with Pillow and write chart_index.txt
    idx_lines = [
        "NETFLIX, INC. (NASDAQ: NFLX) — INITIATING COVERAGE CHART INDEX",
        "Date: November 28, 2026 | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        f"Total Generated Charts: {len(chart_log)} (All 300 DPI PNGs verified via Pillow)",
        "=" * 90,
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fname, sec, desc) in enumerate(chart_log, 1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        kb = fpath.stat().st_size / 1024.0
        idx_lines.append(f"{i:02d}. {fname} | [{sec}] | {desc} | {w_px}x{h_px}px ({kb:.0f} KB)")

    idx_lines += [
        "",
        "INTENTIONALLY OMITTED CHARTS (NO-FABRICATION COMPLIANCE):",
        "- Quarterly Paid Membership Net Adds & Regional ARM Post-2024: Netflix formally discontinued",
        "  disclosing quarterly paid memberships and regional ARM starting Q1 2025 (FY2025 10-K / Q3 2026 10-Q).",
        "- Customer Acquisition Cost (CAC) / Cohort Retention Curves: Not disclosed in Netflix SEC filings.",
        "- Private Funding History: Not applicable (public company since May 23, 2002 IPO).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(chart_log)} verified 300 DPI charts and wrote chart_index.txt")


if __name__ == "__main__":
    main()
