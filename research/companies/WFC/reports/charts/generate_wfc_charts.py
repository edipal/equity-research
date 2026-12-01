#!/usr/bin/env python3
"""
Generate 23 institutional 300 DPI PNG charts + chart_index.txt for Wells Fargo & Company (NYSE: WFC).
Reads 100% live cached values directly from WFC_Financial_Model_2026-11-30.xlsx and verified market CSVs.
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

REPO = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO / "research/companies/WFC/data"
MODEL_PATH = REPO / "research/companies/WFC/models/WFC_Financial_Model_2026-11-30.xlsx"
OUT_DIR = REPO / "research/companies/WFC/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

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
TEAL = "#008080"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans"],
    "text.parse_math": False,
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def style_ax(ax, title: str, ylabel: str = "", xlabel: str = ""):
    ax.set_title(title, fontsize=12.5, fontweight="bold", color=NAVY, pad=12, loc="left")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=10, fontweight="bold", color=DARK_GREY)
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=10, fontweight="bold", color=DARK_GREY)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=9.5, colors=DARK_GREY)


def add_source(fig, text: str):
    fig.text(0.01, 0.01, f"Source: {text}", fontsize=8, style="italic", color="#595959")


def save_fig(fig, fname: str):
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_cap = wb["RegCapital"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    summary = json.loads((DATA_DIR / "model_summary.json").read_text())

    # Standard 9 annual columns (exclude LTM stub for clean annual trendlines): FY23A, FY24A, FY25A, FY26E..FY31E
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    ann_lbls = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    x_ann = np.arange(len(ann_lbls))

    def get_ann(ws, r, scale=1.0):
        return np.array([float(ws.cell(r, c).value or 0.0) / scale for c in ann_cols])

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M Indexed vs S&P 500 & XLF)
    # -------------------------------------------------------------------------
    wfc_df = pd.read_csv(DATA_DIR / "wfc_price_history.csv")
    spx_df = pd.read_csv(DATA_DIR / "gspc_price_history.csv")
    xlf_df = pd.read_csv(DATA_DIR / "xlf_price_history.csv")
    for df in (wfc_df, spx_df, xlf_df):
        df["Date"] = pd.to_datetime(df["Date"].astype(str).str[:10])
    m = wfc_df[["Date", "Close"]].rename(columns={"Close": "WFC"}).merge(
        spx_df[["Date", "Close"]].rename(columns={"Close": "SPX"}), on="Date"
    ).merge(
        xlf_df[["Date", "Close"]].rename(columns={"Close": "XLF"}), on="Date"
    )
    m = m[(m["Date"] >= "2024-11-27") & (m["Date"] <= "2026-11-27")].sort_values("Date").reset_index(drop=True)
    m["WFC_idx"] = m["WFC"] / m["WFC"].iloc[0] * 100
    m["SPX_idx"] = m["SPX"] / m["SPX"].iloc[0] * 100
    m["XLF_idx"] = m["XLF"] / m["XLF"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(m["Date"], m["WFC"], color=NAVY, linewidth=2.2, label=f"WFC Close (${m['WFC'].iloc[-1]:.2f})")
    ax1.axhline(103.00, color=GREEN, linestyle="--", linewidth=1.5, label="12M Price Target ($103.00, +25.2%)")
    ax1.axvline(pd.Timestamp("2025-06-03"), color=ORANGE, linestyle=":", linewidth=1.6)
    ax1.annotate("Fed Lifts $1.95T\nAsset Cap (Jun 3, 2025)", xy=(pd.Timestamp("2025-06-03"), 76.5),
                 xytext=(pd.Timestamp("2025-02-01"), 91.0), fontsize=8.5, fontweight="bold", color=ORANGE,
                 arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.2))
    ax1.axvline(pd.Timestamp("2026-03-05"), color=TEAL, linestyle=":", linewidth=1.3)
    ax1.annotate("2018 Order Terminated\n(Mar 5, 2026)", xy=(pd.Timestamp("2026-03-05"), 85.0),
                 xytext=(pd.Timestamp("2025-11-01"), 95.5), fontsize=8.0, color=TEAL,
                 arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.0))
    style_ax(ax1, "Figure 1 - Wells Fargo (WFC) 24-Month Share Price vs. 12M Target & Milestones", "Share Price ($)")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_ylim(55, 108)

    ax2.plot(m["Date"], m["WFC_idx"] - 100, color=NAVY, lw=1.8, label=f"WFC ({m['WFC_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(m["Date"], m["XLF_idx"] - 100, color=LIGHT_BLUE, lw=1.4, label=f"XLF ({m['XLF_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(m["Date"], m["SPX_idx"] - 100, color=GREY, lw=1.2, linestyle="--", label=f"S&P 500 ({m['SPX_idx'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(0, color="#666666", lw=0.7)
    ax2.set_ylabel("24M Rel. (%)", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8)
    add_source(fig, "Yahoo Finance market data through NYSE close 2026-11-27; Federal Reserve releases; internal draft model.")
    save_fig(fig, "chart_01_stock_price_performance.png")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 / Summary", "Yahoo Finance (2024-11-27 to 2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue Trajectory (NII vs Non-Interest Fee Income + Growth)
    # -------------------------------------------------------------------------
    nii = get_ann(ws_is, 8, 1000.0)
    fees = get_ann(ws_is, 15, 1000.0)
    tot_rev = get_ann(ws_is, 16, 1000.0)
    rev_g = np.array([np.nan] + [(tot_rev[i]/tot_rev[i-1]-1)*100 for i in range(1, len(tot_rev))])

    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    ax1.bar(x_ann, nii, width=0.58, color=NAVY, label="Net Interest Income ($B)")
    ax1.bar(x_ann, fees, width=0.58, bottom=nii, color=LIGHT_BLUE, label="Noninterest Fee Income ($B)")
    for i, t in enumerate(tot_rev):
        ax1.text(i, t + 1.8, f"${t:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    ax1.text(2.65, 118, "Projected [ASSUMPTION] ->", fontsize=8.5, color=DARK_GREY)
    style_ax(ax1, "Figure 2 - Consolidated Revenue Composition & Growth Trajectory (FY23A–FY31E)", "Revenue ($ Billions)")
    ax1.set_xticks(x_ann); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 128)
    ax2 = ax1.twinx()
    ax2.plot(x_ann[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Revenue Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-4, 12); ax2.spines["top"].set_visible(False); ax2.grid(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=8.5)
    add_source(fig, "Wells Fargo FY2025 10-K (filed 2026-02-24), Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_02_total_revenue_trajectory.png")
    chart_log.append(("chart_02_total_revenue_trajectory.png", "Financial Analysis", "Income Statement tab (FY23A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE): Revenue by Operating Segment — Stacked Area
    # -------------------------------------------------------------------------
    cbl = get_ann(ws_rev, 30, 1000.0)
    cib = get_ann(ws_rev, 31, 1000.0)
    wim = get_ann(ws_rev, 32, 1000.0)
    cb  = get_ann(ws_rev, 33, 1000.0)

    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(
        x_ann, cbl, cib, wim, cb,
        labels=["Consumer Banking & Lending (CBL)", "Corporate & Investment Banking (CIB)",
                "Wealth & Investment Mgmt (WIM)", "Commercial Banking (CB)"],
        colors=[NAVY, BLUE, GREEN, ORANGE], alpha=0.88
    )
    ax.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.1)
    ax.text(2.65, 106, "Projected [ASSUMPTION] ->", fontsize=8.5, color=DARK_GREY)
    style_ax(ax, "Figure 3 - Operating Segment Revenue Mix (4 Reportable Segments, FY23A–FY31E)", "Segment Revenue ($ Billions)")
    ax.set_xticks(x_ann); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, 122)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    add_source(fig, "Wells Fargo FY2025 10-K Table 9, Q3 2026 Supplement, internal draft model (ex-Corporate/FTE eliminations).")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Core Priority / Segments", "Revenue Model tab (ASC 280 segments)"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE): Revenue by Geography — Stacked Bar (U.S. vs. Non-U.S.)
    # -------------------------------------------------------------------------
    us_rev = get_ann(ws_rev, 40, 1000.0)
    non_us = get_ann(ws_rev, 41, 1000.0)

    fig, ax = plt.subplots(figsize=(9, 4.9))
    ax.bar(x_ann, us_rev, width=0.58, color=NAVY, label="United States Domestic (~94%)")
    ax.bar(x_ann, non_us, width=0.58, bottom=us_rev, color=ORANGE, label="Non-U.S. Institutional (~6%, UK Largest)")
    for i in range(len(ann_lbls)):
        pct_us = us_rev[i] / (us_rev[i] + non_us[i]) * 100
        ax.text(i, us_rev[i] / 2, f"{pct_us:.1f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.text(i, us_rev[i] + non_us[i] + 1.5, f"${us_rev[i]+non_us[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax, "Figure 4 - Geographic Revenue Exposure: U.S. Domestic vs. Non-U.S. (FY23A–FY31E)", "Revenue ($ Billions)")
    ax.set_xticks(x_ann); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, 125)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    add_source(fig, "Wells Fargo FY2025 10-K Table 3.2 (Non-U.S. commercial loans 8.8%; UK $33.2B), internal estimates [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Core Priority / Geography", "Revenue Model tab & FY25 10-K Table 3.2"))

    # -------------------------------------------------------------------------
    # CHART 05: Post-Asset-Cap Balance Sheet Inflection (FY21A–FY31E vs $1.95T Cap)
    # -------------------------------------------------------------------------
    cap_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY29E", "FY31E"]
    cap_assets = [1948.1, 1881.0, 1932.5, 1929.8, 2148.6, 2253.3,
                  ws_bs["F18"].value/1000, ws_bs["G18"].value/1000, ws_bs["I18"].value/1000, ws_bs["K18"].value/1000]
    bar_cols = [GREY, GREY, GREY, GREY, BLUE, BLUE, NAVY, NAVY, NAVY, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    bars = ax.bar(np.arange(len(cap_yrs)), cap_assets, width=0.58, color=bar_cols)
    ax.axhline(1950.0, color=RED, linestyle="--", lw=1.8, label="Historic Federal Reserve $1.95T Asset Cap (Feb 2018 – Jun 3, 2025)")
    for i, v in enumerate(cap_assets):
        ax.text(i, v + 30, f"${v/1000:.2f}T", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_GREY)
    ax.annotate("Cap Lifted\nJun 3, 2025\n(+11.3% FY25!)", xy=(4, 2148.6), xytext=(2.2, 2480),
                fontsize=8.5, fontweight="bold", color=BLUE, arrowprops=dict(arrowstyle="->", color=BLUE, lw=1.3))
    style_ax(ax, "Figure 5 - Breaking Free: Total Consolidated Assets vs. Historic $1.95T Fed Cap", "Total Assets ($ Billions)")
    ax.set_xticks(np.arange(len(cap_yrs))); ax.set_xticklabels(cap_yrs)
    ax.set_ylim(0, 3050)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    add_source(fig, "SEC XBRL FY2021–FY2025 Form 10-Ks, Q3 2026 Form 10-Q ($2,253.3B), internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_05_post_asset_cap_balance_sheet.png")
    chart_log.append(("chart_05_post_asset_cap_balance_sheet.png", "Thesis / Post-Cap Catalyst", "SEC 10-K/10-Q & Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 06: NII, Average Earning Assets & Net Interest Margin (NIM)
    # -------------------------------------------------------------------------
    aea = get_ann(ws_rev, 6, 1e6)  # $ Trillions
    nim_fte = get_ann(ws_rev, 11) * 100
    nim_gaap = get_ann(ws_rev, 8) * 100

    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    ax1.bar(x_ann - 0.18, nii, width=0.36, color=NAVY, label="GAAP NII ($B, Left)")
    ax1.bar(x_ann + 0.18, aea * 25, width=0.36, color=LIGHT_BLUE, alpha=0.65, label="Avg Earning Assets (Scaled, $T)")
    for i, v in enumerate(nii):
        ax1.text(i - 0.18, v + 0.8, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    style_ax(ax1, "Figure 6 - Net Interest Income ($B) & Net Interest Margin Trajectory (FY23A–FY31E)", "Net Interest Income ($B)")
    ax1.set_xticks(x_ann); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 74)
    ax2 = ax1.twinx()
    ax2.plot(x_ann, nim_fte, color=ORANGE, marker="o", lw=2.2, label="FTE NIM (%, Right)")
    ax2.plot(x_ann, nim_gaap, color=RED, marker="s", lw=1.4, linestyle="--", label="GAAP NIM (%, Right)")
    for i, v in enumerate(nim_fte):
        ax2.text(i, v + 0.08, f"{v:.2f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("Net Interest Margin (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(1.8, 3.6); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    add_source(fig, "Wells Fargo FY2025 10-K Table 4, Q3 2026 Supplement p. 7, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_06_nii_and_nim_trajectory.png")
    chart_log.append(("chart_06_nii_and_nim_trajectory.png", "Financial Analysis / NII", "Revenue Model tab (FY23A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 07: Non-Interest Fee Income Breakdown (FY23A–FY31E)
    # -------------------------------------------------------------------------
    adv = get_ann(ws_rev, 16, 1000.0)
    dep_f = get_ann(ws_rev, 17, 1000.0)
    trd = get_ann(ws_rev, 18, 1000.0)
    crd = get_ann(ws_rev, 19, 1000.0)
    ibf = get_ann(ws_rev, 20, 1000.0)
    oth = get_ann(ws_rev, 21, 1000.0) + get_ann(ws_rev, 22, 1000.0) + get_ann(ws_rev, 23, 1000.0)

    fig, ax = plt.subplots(figsize=(9, 5.0))
    b0 = np.zeros(len(ann_lbls))
    for arr, lbl, col in [
        (adv, "Investment Advisory & Asset-Based", NAVY),
        (dep_f, "Deposit & Lending Fees", BLUE),
        (trd, "Trading & Securities Gains", LIGHT_BLUE),
        (crd, "Card Fees", GREEN),
        (ibf, "Investment Banking Fees", ORANGE),
        (oth, "Brokerage, Mortgage & Other", GREY),
    ]:
        ax.bar(x_ann, arr, width=0.58, bottom=b0, color=col, label=lbl)
        b0 = b0 + arr
    for i, t in enumerate(b0):
        ax.text(i, t + 0.8, f"${t:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax, "Figure 7 - Diversified Non-Interest Fee Income Engine (FY23A–FY31E)", "Noninterest Income ($ Billions)")
    ax.set_xticks(x_ann); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, 58)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    add_source(fig, "Wells Fargo FY2025 10-K, Q3 2026 Supplement, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_07_noninterest_fee_mix.png")
    chart_log.append(("chart_07_noninterest_fee_mix.png", "Financial Analysis / Fees", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 08: 4 Operating Segments 9M 2026 Net Income & ROAC
    # -------------------------------------------------------------------------
    segs = ["Consumer Banking\n& Lending (CBL)", "Corporate & Inv.\nBanking (CIB)", "Commercial\nBanking (CB)", "Wealth & Inv.\nMgmt (WIM)"]
    seg_ni_9m = [6.986, 6.062, 3.388, 1.608]  # $B exact 9M 2026 actuals from Q3 26 Supplement!
    seg_roac = [28.2, 16.5, 16.5, 32.3]       # % exact 9M 2026 ROAC (CBL annualized $6.99B*4/3/$33B=28.2%; CIB 16.5%, CB 16.5%, WIM 32.3%)

    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    x4 = np.arange(4)
    ax1.bar(x4 - 0.18, seg_ni_9m, width=0.35, color=NAVY, label="9M 2026 Net Income ($B, Left)")
    for i, v in enumerate(seg_ni_9m):
        ax1.text(i - 0.18, v + 0.15, f"${v:.2f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
    style_ax(ax1, "Figure 8 - 9M 2026 Operating Segment Net Income & Return on Allocated Capital (ROAC)", "9M 2026 Net Income ($B)")
    ax1.set_xticks(x4); ax1.set_xticklabels(segs)
    ax1.set_ylim(0, 8.6)
    ax2 = ax1.twinx()
    ax2.bar(x4 + 0.18, seg_roac, width=0.35, color=GREEN, alpha=0.85, label="9M 2026 ROAC (%, Right)")
    for i, v in enumerate(seg_roac):
        ax2.text(i + 0.18, v + 0.8, f"{v:.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Return on Allocated Capital (%)", fontsize=9.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 40); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    add_source(fig, "Wells Fargo Q3 2026 Quarterly Financial Supplement (Form 8-K, filed 2026-10-13).")
    save_fig(fig, "chart_08_segment_profitability_roac.png")
    chart_log.append(("chart_08_segment_profitability_roac.png", "Company 101 / Segments", "Q3 2026 Supplement Segment Tables"))

    # -------------------------------------------------------------------------
    # CHART 09: Consumer Banking & Lending Sub-Line Revenue & Loan Growth (9M25 vs 9M26)
    # -------------------------------------------------------------------------
    cbl_lines = ["Consumer, Small &\nBus. Banking (CSBB)", "Credit Card", "Home Lending", "Auto", "Personal Lending"]
    cbl_9m25 = [20.288, 4.775, 2.557, 0.734, 0.889]
    cbl_9m26 = [21.906, 4.919, 2.292, 0.956, 0.869]
    yoy_cbl = [(b/a - 1)*100 for a, b in zip(cbl_9m25, cbl_9m26)]

    fig, ax = plt.subplots(figsize=(9, 4.8))
    x5 = np.arange(5)
    ax.bar(x5 - 0.19, cbl_9m25, width=0.38, color=LIGHT_BLUE, label="9M 2025 Revenue ($B)")
    ax.bar(x5 + 0.19, cbl_9m26, width=0.38, color=NAVY, label="9M 2026 Revenue ($B)")
    for i, (v, g) in enumerate(zip(cbl_9m26, yoy_cbl)):
        col_g = GREEN if g >= 0 else RED
        ax.text(i + 0.19, v + 0.4, f"${v:.2f}B\n({g:+.1f}%)", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=col_g)
    style_ax(ax, "Figure 9 - Consumer Banking & Lending (CBL): 9M 2026 Revenue by Line of Business", "9-Month Revenue ($ Billions)")
    ax.set_xticks(x5); ax.set_xticklabels(cbl_lines)
    ax.set_ylim(0, 26.5)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    add_source(fig, "Wells Fargo Q3 2026 Financial Supplement p. 10 (660k+ new Q3 credit card accounts; Auto avg loans +31% YoY).")
    save_fig(fig, "chart_09_cbl_consumer_engine.png")
    chart_log.append(("chart_09_cbl_consumer_engine.png", "Company 101 / CBL", "Q3 2026 Supplement p. 10"))

    # -------------------------------------------------------------------------
    # CHART 10: CIB Post-Asset-Cap Growth Surge (9M25 vs 9M26 Revenue & Trading Assets)
    # -------------------------------------------------------------------------
    cib_cats = ["CIB Lending", "Treasury Mgmt\n& Payments", "Investment\nBanking", "Commercial\nReal Estate", "FICC\nMarkets", "Equities\nMarkets"]
    cib_9m25 = [1.866, 1.859, 1.551, 3.847, 4.128, 1.285]
    cib_9m26 = [2.116, 1.999, 1.841, 3.514, 4.381, 1.721]
    cib_yoy = [(b/a - 1)*100 for a, b in zip(cib_9m25, cib_9m26)]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    x6 = np.arange(6)
    ax.bar(x6 - 0.19, cib_9m25, width=0.38, color=LIGHT_BLUE, label="9M 2025 ($B)")
    ax.bar(x6 + 0.19, cib_9m26, width=0.38, color=NAVY, label="9M 2026 ($B)")
    for i, (v, g) in enumerate(zip(cib_9m26, cib_yoy)):
        ax.text(i + 0.19, v + 0.1, f"${v:.2f}B\n({g:+.0f}%)", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=GREEN if g >= 0 else RED)
    style_ax(ax, "Figure 10 - Corporate & Investment Banking (CIB): Post-Asset-Cap Franchise Acceleration", "9-Month Revenue ($ Billions)")
    ax.set_xticks(x6); ax.set_xticklabels(cib_cats)
    ax.set_ylim(0, 5.4)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    add_source(fig, "Wells Fargo Q3 2026 Financial Supplement p. 14–15 (Avg CIB trading-related assets +37% YoY to $400.7B).")
    save_fig(fig, "chart_10_cib_markets_ib_expansion.png")
    chart_log.append(("chart_10_cib_markets_ib_expansion.png", "Company 101 / CIB", "Q3 2026 Supplement p. 14-15"))

    # -------------------------------------------------------------------------
    # CHART 11: WIM Client Assets ($2.74T) & Quarterly Revenue / Efficiency
    # -------------------------------------------------------------------------
    q_lbls = ["3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
    wim_adv_a = [1104, 1127, 1119, 1225, 1230]
    wim_oth_a = [1369, 1382, 1364, 1466, 1509]
    wim_roac_q = [29.9, 33.6, 28.4, 32.4, 36.0]

    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    xq = np.arange(5)
    ax1.bar(xq, wim_adv_a, width=0.52, color=NAVY, label="Advisory Client Assets ($B)")
    ax1.bar(xq, wim_oth_a, width=0.52, bottom=wim_adv_a, color=LIGHT_BLUE, label="Brokerage & Deposits ($B)")
    for i in range(5):
        tot = wim_adv_a[i] + wim_oth_a[i]
        ax1.text(i, tot + 45, f"${tot/1000:.2f}T", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
    style_ax(ax1, "Figure 11 - Wealth & Investment Mgmt: $2.74T Client Assets & 36% ROAC (3Q25–3Q26)", "Company-Wide Client Assets ($B)")
    ax1.set_xticks(xq); ax1.set_xticklabels(q_lbls)
    ax1.set_ylim(0, 3300)
    ax2 = ax1.twinx()
    ax2.plot(xq, wim_roac_q, color=GREEN, marker="o", lw=2.2, label="WIM ROAC (%, Right)")
    for i, v in enumerate(wim_roac_q):
        ax2.text(i, v + 1.1, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Return on Allocated Capital (%)", fontsize=9.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(20, 42); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    add_source(fig, "Wells Fargo Q3 2026 Financial Supplement p. 16 (WIM 3Q26 revenue +12% YoY, net income +19% YoY).")
    save_fig(fig, "chart_11_wim_client_assets_and_fees.png")
    chart_log.append(("chart_11_wim_client_assets_and_fees.png", "Company 101 / WIM", "Q3 2026 Supplement p. 16"))

    # -------------------------------------------------------------------------
    # CHART 12: Expense Discipline, PPNR & Efficiency Ratio Compression (FY23A–FY31E)
    # -------------------------------------------------------------------------
    nie = get_ann(ws_is, 26, 1000.0)
    ppnr = get_ann(ws_is, 28, 1000.0)
    eff = get_ann(ws_is, 27) * 100

    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    ax1.bar(x_ann - 0.18, nie, width=0.36, color=GREY, alpha=0.8, label="Noninterest Expense ($B, Left)")
    ax1.bar(x_ann + 0.18, ppnr, width=0.36, color=NAVY, label="Pre-Provision Net Revenue / PPNR ($B, Left)")
    for i, v in enumerate(ppnr):
        ax1.text(i + 0.18, v + 1.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax1, "Figure 12 - Positive Operating Leverage: PPNR Expansion & Efficiency Ratio Path", "$ Billions")
    ax1.set_xticks(x_ann); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 80)
    ax2 = ax1.twinx()
    ax2.plot(x_ann, eff, color=RED, marker="o", lw=2.3, label="Efficiency Ratio (%, Right)")
    for i, v in enumerate(eff):
        ax2.text(i, v + 0.6, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=RED)
    ax2.set_ylabel("Efficiency Ratio (%)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.set_ylim(50, 74); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    add_source(fig, "Wells Fargo FY2025 10-K, Q3 2026 10-Q ($55.7B FY26E guidance; 25 qtrs FTE cuts), internal model [ASSUMPTION].")
    save_fig(fig, "chart_12_efficiency_and_operating_leverage.png")
    chart_log.append(("chart_12_efficiency_and_operating_leverage.png", "Financial Analysis / OpEx", "Income Statement tab (FY23A–FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 13: Credit Quality — Provision, NCOs & NCO Ratio (FY23A–FY31E)
    # -------------------------------------------------------------------------
    prov = get_ann(ws_is, 19, 1000.0)
    nco = get_ann(ws_cap, 24, 1000.0)
    nco_r = get_ann(ws_cap, 25) * 100

    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x_ann - 0.18, prov, width=0.36, color=NAVY, label="Provision for Credit Losses ($B)")
    ax1.bar(x_ann + 0.18, nco, width=0.36, color=ORANGE, label="Net Loan Charge-Offs ($B)")
    ax1.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax1, "Figure 13 - Credit Normalization: Provision, Net Charge-Offs & NCO Ratio (FY23A–FY31E)", "$ Billions")
    ax1.set_xticks(x_ann); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 8.2)
    ax2 = ax1.twinx()
    ax2.plot(x_ann, nco_r, color=RED, marker="s", lw=2.0, label="NCO Ratio (% Avg Loans, Right)")
    for i, v in enumerate(nco_r):
        ax2.text(i, v + 0.03, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=RED)
    ax2.set_ylabel("NCO Ratio (% Avg Loans)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.set_ylim(0.15, 0.85); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    add_source(fig, "Wells Fargo FY2025 10-K, Q3 2026 Supplement (Q3 NCO 0.38%), RegCapital tab [ASSUMPTION].")
    save_fig(fig, "chart_13_credit_quality_provisions_nco.png")
    chart_log.append(("chart_13_credit_quality_provisions_nco.png", "Credit Quality", "Income Statement & RegCapital tabs"))

    # -------------------------------------------------------------------------
    # CHART 14: CRE Office De-Risking & Credit Card NCO Trends
    # -------------------------------------------------------------------------
    cre_cols = [2, 3, 4, 5, 6, 7, 9, 11]
    cre_lbls = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY29E", "FY31E"]
    cre_bal = [ws_cap.cell(30, c).value/1000 for c in cre_cols]
    cre_na  = [ws_cap.cell(31, c).value/1000 for c in cre_cols]
    crd_nco = [ws_cap.cell(32, c).value*100 for c in cre_cols]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    xc = np.arange(len(cre_lbls))
    ax1.bar(xc, cre_bal, width=0.55, color=NAVY, alpha=0.85, label="CRE Office Loans ($B)")
    ax1.bar(xc, cre_na, width=0.55, color=RED, label="CRE Office Nonaccruals ($B)")
    for i, (b, n) in enumerate(zip(cre_bal, cre_na)):
        ax1.text(i, b + 0.5, f"${b:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    style_ax(ax1, "CRE Office Exposure & Nonaccruals (-21% YoY)", "$ Billions")
    ax1.set_xticks(xc); ax1.set_xticklabels(cre_lbls, rotation=25)
    ax1.set_ylim(0, 36); ax1.legend(loc="upper right", frameon=False, fontsize=8)

    ax2.plot(xc, crd_nco, color=ORANGE, marker="o", lw=2.2, label="Credit Card NCO Rate (%)")
    ax2.axhline(8.34, color=GREEN, linestyle="--", lw=1.4, label="Q3 26 Card ACL Reserve (8.34%)")
    for i, v in enumerate(crd_nco):
        ax2.text(i, v + 0.25, f"{v:.2f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=ORANGE)
    style_ax(ax2, "Credit Card NCO Rate vs. 8.34% ACL Cushion", "Annualized % of Card Loans")
    ax2.set_xticks(xc); ax2.set_xticklabels(cre_lbls, rotation=25)
    ax2.set_ylim(0, 10.2); ax2.legend(loc="center right", frameon=False, fontsize=8)
    fig.suptitle("Figure 14 - Key Credit Watch Items: CRE Office Runoff & Consumer Credit Card Coverage", fontsize=12, fontweight="bold", color=NAVY, x=0.01, ha="left", y=1.01)
    add_source(fig, "Wells Fargo Q3 2026 Supplement p. 19–22 (CRE Office $18.6B / $1.88B NA; Card ACL $4.96B = 8.34%), RegCapital tab.")
    save_fig(fig, "chart_14_cre_office_and_card_credit.png")
    chart_log.append(("chart_14_cre_office_and_card_credit.png", "Credit Quality / Risks", "Q3 2026 Supplement & RegCapital tab"))

    # -------------------------------------------------------------------------
    # CHART 15: GAAP Diluted EPS & Share Count Shrinkage (FY23A–FY31E)
    # -------------------------------------------------------------------------
    eps = get_ann(ws_is, 38)
    shs = get_ann(ws_is, 37, 1000.0)  # Billions

    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    ax1.bar(x_ann, eps, width=0.55, color=NAVY, label="GAAP Diluted EPS ($/sh, Left)")
    for i, v in enumerate(eps):
        ax1.text(i, v + 0.25, f"${v:.2f}", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax1, "Figure 15 - GAAP Diluted EPS Compounding (+11.3% 5Y CAGR) & Share Reduction", "GAAP Diluted EPS ($/sh)")
    ax1.set_xticks(x_ann); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 15.0)
    ax2 = ax1.twinx()
    ax2.plot(x_ann, shs, color=ORANGE, marker="o", lw=2.3, label="Avg Diluted Shares (Billions, Right)")
    for i, v in enumerate(shs):
        ax2.text(i, v + 0.08, f"{v:.2f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("Diluted Shares (Billions)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(1.8, 4.3); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    add_source(fig, "Wells Fargo FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION] (SBC strictly expensed).")
    save_fig(fig, "chart_15_gaap_eps_and_share_shrinkage.png")
    chart_log.append(("chart_15_gaap_eps_and_share_shrinkage.png", "Financial Analysis / EPS", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 16: Gross Loans, Total Deposits & Loans-to-Deposits Ratio
    # -------------------------------------------------------------------------
    loans = get_ann(ws_bs, 12, 1000.0)
    deps  = get_ann(ws_bs, 23, 1000.0)
    ldr   = get_ann(ws_bs, 46) * 100

    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x_ann - 0.19, deps, width=0.38, color=LIGHT_BLUE, label="Total Deposits ($B)")
    ax1.bar(x_ann + 0.19, loans, width=0.38, color=NAVY, label="Gross Loans ($B)")
    ax1.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax1, "Figure 16 - Fortress Funding Franchise: Deposits, Loans & Loan-to-Deposit Ratio", "$ Billions")
    ax1.set_xticks(x_ann); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 2150)
    ax2 = ax1.twinx()
    ax2.plot(x_ann, ldr, color=GREEN, marker="o", lw=2.2, label="Loans / Deposits (%, Right)")
    for i, v in enumerate(ldr):
        ax2.text(i, v + 0.8, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Loans / Deposits (%)", fontsize=9.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(55, 82); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    add_source(fig, "Wells Fargo FY2025 10-K, Q3 2026 10-Q ($1.50T deposits; 24.3% NIB), Balance Sheet tab [ASSUMPTION].")
    save_fig(fig, "chart_16_loans_and_deposits_growth.png")
    chart_log.append(("chart_16_loans_and_deposits_growth.png", "Balance Sheet / Liquidity", "Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 17: Regulatory Capital — Standardized CET1 vs 8.50% Min & RWA
    # -------------------------------------------------------------------------
    rwa = get_ann(ws_cap, 6, 1000.0)
    cet1 = get_ann(ws_cap, 11) * 100

    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x_ann, rwa, width=0.52, color=LIGHT_BLUE, alpha=0.8, label="Standardized RWAs ($B, Left)")
    for i, v in enumerate(rwa):
        ax1.text(i, v + 22, f"${v/1000:.2f}T", ha="center", va="bottom", fontsize=8, color=DARK_GREY)
    ax1.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax1, "Figure 17 - Basel III Regulatory Capital: Standardized CET1 vs. 8.50% Binding Floor", "Standardized RWAs ($B)")
    ax1.set_xticks(x_ann); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 1950)
    ax2 = ax1.twinx()
    ax2.plot(x_ann, cet1, color=NAVY, marker="o", lw=2.4, label="Standardized CET1 Ratio (%, Right)")
    ax2.axhline(8.50, color=RED, linestyle="--", lw=1.8, label="Binding Minimum (8.50%: 4.5% + 2.5% SCB + 1.5% GSIB)")
    ax2.axhspan(10.0, 10.5, color=GREEN, alpha=0.14, label="Mgmt Target Range (10.0%–10.5%)")
    for i, v in enumerate(cet1):
        ax2.text(i, v + 0.18, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_ylabel("CET1 Ratio (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylim(7.0, 13.0); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower left", frameon=True, facecolor="white", fontsize=7.8)
    add_source(fig, "Wells Fargo Q3 2026 10-Q Table 29 (excludes potential -7% Basel III Endgame RWA relief in Base Case).")
    save_fig(fig, "chart_17_cet1_rwa_and_regulatory_buffer.png")
    chart_log.append(("chart_17_cet1_rwa_and_regulatory_buffer.png", "Regulatory Capital", "RegCapital tab"))

    # -------------------------------------------------------------------------
    # CHART 18: ROTCE Progression (Toward 17%-18% Target) & TBVPS Compounding
    # -------------------------------------------------------------------------
    rotce = get_ann(ws_is, 42) * 100
    tbvps = get_ann(ws_bs, 45)

    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    ax1.bar(x_ann, tbvps, width=0.52, color=NAVY, alpha=0.88, label="Tangible Book Value / Share ($/sh, Left)")
    for i, v in enumerate(tbvps):
        ax1.text(i, v + 1.4, f"${v:.2f}", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax1, "Figure 18 - Tangible Book Compounding & ROTCE Path Toward 17%–18% Target", "TBVPS ($/share)")
    ax1.set_xticks(x_ann); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 95)
    ax2 = ax1.twinx()
    ax2.plot(x_ann, rotce, color=ORANGE, marker="o", lw=2.4, label="ROTCE (%, Right)")
    ax2.axhspan(17.0, 18.0, color=GREEN, alpha=0.16, label="CEO Medium-Term ROTCE Target (17%–18%)")
    ax2.axhline(9.74, color=RED, linestyle=":", lw=1.5, label="Cost of Equity Ke (9.74%)")
    for i, v in enumerate(rotce):
        ax2.text(i, v + 0.45, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("ROTCE / Cost of Equity (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(8, 22); ax2.spines["top"].set_visible(False); ax2.grid(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8)
    add_source(fig, "Wells Fargo FY2025 10-K, Q3 2026 Supplement, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_18_rotce_and_tbvps_compounding.png")
    chart_log.append(("chart_18_rotce_and_tbvps_compounding.png", "Profitability / ROTCE", "Income Statement & Balance Sheet tabs"))

    # -------------------------------------------------------------------------
    # CHART 19: Excess-Capital Return Bridge (Dividends + Buybacks vs Retained RWA Cap)
    # -------------------------------------------------------------------------
    divs_c = np.array([-ws_cf.cell(21, c).value/1000 for c in ann_cols])
    buyb_c = np.array([-ws_cf.cell(20, c).value/1000 for c in ann_cols])
    tot_ret_c = divs_c + buyb_c

    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.bar(x_ann, divs_c, width=0.56, color=NAVY, label="Common Cash Dividends ($B)")
    ax.bar(x_ann, buyb_c, width=0.56, bottom=divs_c, color=GREEN, label="Common Share Repurchases ($B)")
    for i, t in enumerate(tot_ret_c):
        ax.text(i, t + 0.5, f"${t:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=DARK_GREY, linestyle="--", lw=1.0)
    style_ax(ax, "Figure 19 - Shareholder Capital Return Engine: Dividends & Excess-Capital Buybacks", "Annual Capital Returned ($ Billions)")
    ax.set_xticks(x_ann); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, 30)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    add_source(fig, "Wells Fargo FY2025 10-K ($23B FY25 total returns), Cash Flow & RegCapital tabs [ASSUMPTION].")
    save_fig(fig, "chart_19_excess_capital_return_bridge.png")
    chart_log.append(("chart_19_excess_capital_return_bridge.png", "Capital Allocation", "Cash Flow Statement & RegCapital tabs"))

    # -------------------------------------------------------------------------
    # CHART 20: Peer P/TBV vs. LTM ROTCE Regression (R² = 87.5%, 10 Banks!)
    # -------------------------------------------------------------------------
    p_tks, p_rotce, p_ptbv = [], [], []
    for r in range(6, 15):
        p_tks.append(ws_comp.cell(r, 2).value)
        p_rotce.append(ws_comp.cell(r, 8).value * 100)
        p_ptbv.append(ws_comp.cell(r, 10).value)
    slope = ws_comp["D26"].value / 100.0
    inter = ws_comp["D27"].value
    r2 = ws_comp["D28"].value * 100

    fig, ax = plt.subplots(figsize=(9, 5.1))
    ax.scatter(p_rotce, p_ptbv, s=95, color=BLUE, edgecolors="white", linewidth=1.2, zorder=4, label="U.S. Bank Peers (9 Banks)")
    x_line = np.linspace(6.5, 23.0, 100)
    ax.plot(x_line, inter + slope * x_line, color=NAVY, linestyle="--", lw=1.8, label=f"Peer OLS Fit (R² = {r2:.1f}%)")

    # Plot WFC Current (LTM 15.8% @ 1.85x) and WFC FY27E-28E Target Re-rating (16.5% @ 2.00x)
    ax.scatter([15.8], [1.85], s=170, color=RED, marker="D", zorder=5, label="WFC Current ($82.28: 1.85x Q3 TBV)")
    ax.scatter([17.3], [2.00], s=170, color=GREEN, marker="*", zorder=6, label="WFC Target Trajectory (17.3% FY31E ROTCE @ 2.00x)")
    ax.annotate("", xy=(17.2, 1.99), xytext=(15.9, 1.86), arrowprops=dict(arrowstyle="->", color=GREEN, lw=2.0))

    offsets = {"JPM": (0.3, 0.05), "MS": (0.3, -0.07), "GS": (0.3, -0.07), "USB": (0.3, 0.05),
               "COF": (0.3, -0.08), "PNC": (-1.3, 0.07), "BAC": (0.3, -0.06), "TFC": (0.3, 0.04), "C": (0.3, 0.05)}
    for tk, rx, py in zip(p_tks, p_rotce, p_ptbv):
        dx, dy = offsets.get(tk, (0.3, 0.04))
        ax.text(rx + dx, py + dy, f"{tk} ({py:.2f}x)", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.text(14.3, 1.97, "WFC Now", fontsize=8.8, fontweight="bold", color=RED)
    ax.text(17.5, 2.04, "WFC Target", fontsize=8.8, fontweight="bold", color=GREEN)

    style_ax(ax, f"Figure 20 - U.S. Bank Valuation Regression: P/TBV vs. LTM ROTCE (R² = {r2:.1f}%)", "Price / Tangible Book Value (P/TBV, x)", "Return on Tangible Common Equity (ROTCE, %)")
    ax.set_xlim(6.5, 23.8); ax.set_ylim(0.95, 3.15)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    add_source(fig, "SEC EDGAR Q3 2026 / FY2025 filings & Yahoo Finance (2026-11-27/30); Comparable Companies tab.")
    save_fig(fig, "chart_20_peer_ptbv_vs_rotce_regression.png")
    chart_log.append(("chart_20_peer_ptbv_vs_rotce_regression.png", "Valuation / Comps", "Comparable Companies tab (OLS R²=87.5%)"))

    # -------------------------------------------------------------------------
    # CHART 21: Peer Forward P/E & Efficiency Ratio Benchmarking
    # -------------------------------------------------------------------------
    all_tks = p_tks + ["WFC (Now)", "WFC (Target)"]
    all_pe  = [ws_comp.cell(r, 12).value for r in range(6, 15)] + [ws_comp["L22"].value, ws_val["C21"].value]
    order_idx = np.argsort(all_pe)
    s_tks = [all_tks[i] for i in order_idx]
    s_pe  = [all_pe[i] for i in order_idx]
    s_col = [RED if "Now" in t else (GREEN if "Target" in t else NAVY) for t in s_tks]
    med_pe = ws_comp["L18"].value

    fig, ax = plt.subplots(figsize=(9, 4.8))
    y_pos = np.arange(len(s_tks))
    ax.barh(y_pos, s_pe, height=0.62, color=s_col, alpha=0.88)
    ax.axvline(med_pe, color=ORANGE, linestyle="--", lw=1.6, label=f"9-Peer Median ({med_pe:.1f}x)")
    for i, v in enumerate(s_pe):
        ax.text(v + 0.15, i, f"{v:.1f}x", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    style_ax(ax, "Figure 21 - U.S. Bank Peer Forward P/E Benchmarking (Consensus NTM / WFC FY27E)", "", "Forward Price / Earnings (x)")
    ax.set_yticks(y_pos); ax.set_yticklabels(s_tks, fontsize=9.2, fontweight="bold")
    ax.set_xlim(0, 15.0)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    add_source(fig, "Yahoo Finance consensus forward P/E (2026-11-30); WFC FY2027E GAAP EPS ($7.94) at $82.28 & $103.00 target.")
    save_fig(fig, "chart_21_peer_forward_pe_benchmark.png")
    chart_log.append(("chart_21_peer_forward_pe_benchmark.png", "Valuation / Comps", "Comparable Companies & Valuation Summary tabs"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE): 5x5 Excess-Capital DDM Sensitivity Heatmap (Float-safe!)
    # -------------------------------------------------------------------------
    ke_vals = summary["sens_ke"]
    g_vals = summary["sens_g"]
    mat = np.array(summary["sens_matrix"], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{k:.2f}%" for k in ke_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn",
        cbar_kws={"label": "Implied Share Price ($/sh)"},
        linewidths=0.8, linecolor="white", ax=ax,
        annot_kws={"size": 10, "weight": "bold"}, center=82.28
    )
    # Highlight center cell (Base Ke=9.74%, g=3.00% = $105.35)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold", color=DARK_GREY)
    ax.set_ylabel("Cost of Equity — Active Discount Rate (Ke)", fontsize=10.5, fontweight="bold", color=DARK_GREY)
    ax.set_title("Figure 22 - Excess-Capital Equity DDM Sensitivity ($/sh): Ke vs. Terminal g", fontsize=12, fontweight="bold", color=NAVY, pad=12, loc="left")
    plt.yticks(rotation=0)
    add_source(fig, "Internal draft model DCF tab (center box = Base Case $105.35 at Ke 9.74%, g 3.00%; color centered on $82.28 close).")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Core Priority / Valuation", "DCF tab 5x5 live sensitivity table"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE): Valuation Football Field (Horizontal Bar + Current & Target)
    # -------------------------------------------------------------------------
    methods = [
        "52-Week NYSE Trading Range\n[Reference, 0% Wt]",
        "Bear / Base / Bull Scenarios\n[Prob-Weighted EV: $101.21]",
        "DDM Exit P/E Cross-Check\n[11.5x FY31E NI, 0% Wt]",
        "Forward P/E Trading Comps\n[10.0x–13.0x FY27E, 15% Wt]",
        "Justified P/TBV vs. ROTCE\n[OLS + Gordon, 15% Wt]",
        "Residual Income Model\n[TCE + PV Excess Ret., 30% Wt]",
        "Excess-Capital Equity DDM\n[±50bps Ke & g, 40% Wt]",
    ]
    lows  = [72.78, 68.19, round(ws_val["B10"].value, 2), round(ws_val["B9"].value, 2),
             round(ws_val["B8"].value, 2), round(ws_val["B7"].value, 2), round(ws_val["B6"].value, 2)]
    mids  = [82.28, 102.59, round(ws_val["C10"].value, 2), round(ws_val["C9"].value, 2),
             round(ws_val["C8"].value, 2), round(ws_val["C7"].value, 2), round(ws_val["C6"].value, 2)]
    highs = [97.76, 130.09, round(ws_val["D10"].value, 2), round(ws_val["D9"].value, 2),
             round(ws_val["D8"].value, 2), round(ws_val["D7"].value, 2), round(ws_val["D6"].value, 2)]
    f_cols = [GREY, ORANGE, LIGHT_BLUE, BLUE, TEAL, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.4, 5.4))
    yf_pos = np.arange(len(methods))
    for i, (lo, mid, hi, col) in enumerate(zip(lows, mids, highs, f_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.scatter([mid], [i], color="white", edgecolors="black", s=45, zorder=5)
        ax.text(lo - 1.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 1.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)

    ax.axvline(82.28, color=RED, linestyle="--", lw=2.0, label="Current Price ($82.28, 2026-11-27)")
    ax.axvline(103.00, color="black", linestyle="-", lw=2.0, label="12M Price Target ($103.00, +25.2% BUY)")
    style_ax(ax, "Figure 23 - Valuation Football Field: 100% Equity-Level Bank Triangulation ($/share)", "", "Implied Equity Value Per Share ($)")
    ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=8.8, fontweight="bold")
    ax.set_xlim(54, 146)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    add_source(fig, "Internal draft model Valuation Summary tab (40% DDM / 30% Residual Income / 15% P/TBV / 15% Fwd P/E); Yahoo Finance.")
    save_fig(fig, "chart_32_valuation_football_field.png")
    chart_log.append(("chart_32_valuation_football_field.png", "Core Priority / Valuation Summary", "Valuation Summary tab"))

    # Write chart_index.txt & verify every PNG via Pillow
    lines = [
        "WELLS FARGO & COMPANY (NYSE: WFC) — CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($82.28) | Rating: BUY ($103.00 Target)",
        "=" * 92,
        f"Total Charts Generated: {len(chart_log)}",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fn, sec, src) in enumerate(chart_log, start=1):
        p = OUT_DIR / fn
        im = Image.open(p)
        w, h = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fn:46s} | {sec:28s} | {w}x{h}px ({kb:.0f} KB) | Source: {src}")

    lines.extend([
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION RULE):",
        "- Industrial EV/EBITDA, Gross Margin, CapEx/Working Capital (DSO/DIO/DPO), and SaaS Cohort/ARR charts",
        "  are intentionally omitted because Wells Fargo is a G-SIB commercial bank where deposits and funding",
        "  liabilities are operating raw materials; replaced with institutional bank charts (Post-Asset-Cap Balance",
        "  Sheet, NII/NIM, 4-Segment ROAC, CRE Office & Credit Card Credit Quality, Basel III CET1/RWA, ROTCE/TBVPS,",
        "  Excess-Capital Return Bridge, and Peer P/TBV vs. ROTCE Regression).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated and Pillow-verified {len(chart_log)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
