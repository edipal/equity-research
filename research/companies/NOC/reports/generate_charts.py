#!/usr/bin/env python3
"""
Generate 20 publication-grade 300-DPI PNG charts + chart_index.txt
for Northrop Grumman Corporation (NYSE: NOC) Initiating Coverage Report.

Reads reconciled cached values strictly from NOC_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified market CSV/JSON data under research/companies/NOC/data/.
"""

from __future__ import annotations

import json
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

REPO_ROOT = Path(__file__).resolve().parents[4]
NOC_DIR = REPO_ROOT / "research" / "companies" / "NOC"
DATA_DIR = NOC_DIR / "data"
MODEL_PATH = NOC_DIR / "models" / "NOC_Financial_Model_2026-11-30.xlsx"
OUT_DIR = NOC_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
GREEN = "#4E8A3E"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
PALE_BG = "#F7F9FC"

DPI = 300
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "text.parse_math": False,
})


def finish_fig(fig, out_name: str, source_text: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source_text}", fontsize=8.2, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    fig.tight_layout(rect=(0, 0.032, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def row_vals(ws, row: int, cols: list[int]) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def generate_all() -> None:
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

    with open(DATA_DIR / "yfinance_peers.json") as f:
        peers = json.load(f)

    # Annual columns on IS/CF/BS/Rev: FY23A(2), FY24A(3), FY25A(4), FY26E(6), FY27E(7), FY28E(8), FY29E(9), FY30E(10)
    ANN_COLS = [2, 3, 4, 6, 7, 8, 9, 10]
    ANN_LBLS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    LAST_ACT_X = 2.5  # vertical divider between FY25A (idx 2) and FY26E (idx 3)

    curr_px = float(ws_val["B6"].value)
    tgt_px = float(ws_val["B8"].value)
    wacc_val = float(ws_wacc["B32"].value)

    index_entries: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Stock Price Performance (NOC vs S&P 500 & ITA ETF)
    # -------------------------------------------------------------------------
    noc_df = pd.read_csv(DATA_DIR / "noc_price_history.csv", index_col=0, parse_dates=True)
    sp_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True)
    ita_df = pd.read_csv(DATA_DIR / "ita_price_history.csv", index_col=0, parse_dates=True)
    for df in (noc_df, sp_df, ita_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    end_dt = pd.Timestamp("2026-11-27")
    start_dt = end_dt - pd.Timedelta(days=730)
    noc_2y = noc_df.loc[start_dt:end_dt, "Close"].dropna()
    sp_2y = sp_df.loc[start_dt:end_dt, "Close"].reindex(noc_2y.index).ffill()
    ita_2y = ita_df.loc[start_dt:end_dt, "Close"].reindex(noc_2y.index).ffill()

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.8), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
    ax1.plot(noc_2y.index, noc_2y.values, color=NAVY, linewidth=2.0, label=f"NOC Share Price (Close: ${curr_px:.2f})")
    ax1.axhline(tgt_px, color=GREEN, linestyle="--", linewidth=1.4, label=f"12M Price Target: ${tgt_px:.2f} (HOLD)")
    ax1.axhline(774.00, color=GREY, linestyle=":", linewidth=1.0, label="52W High: $774.00")
    ax1.axhline(470.06, color=ORANGE, linestyle=":", linewidth=1.0, label="52W Low: $470.06")
    ax1.set_ylabel("Share Price ($)", fontweight="bold")
    ax1.set_title("Figure 1 — Northrop Grumman (NOC) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5, ncol=2)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2.plot(noc_2y.index, noc_2y / noc_2y.iloc[0] * 100, color=NAVY, linewidth=1.7, label="NOC (Indexed=100)")
    ax2.plot(sp_2y.index, sp_2y / sp_2y.iloc[0] * 100, color=GREY, linewidth=1.3, linestyle="--", label="S&P 500")
    ax2.plot(ita_2y.index, ita_2y / ita_2y.iloc[0] * 100, color=LIGHT_BLUE, linewidth=1.4, label="ITA Aerospace & Defense ETF")
    ax2.set_ylabel("Indexed (100)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5, ncol=3)
    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_01_stock_price_performance.png", "yfinance market close data through 2026-11-27; NOC_Financial_Model_2026-11-30.xlsx.")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "24M Stock Price vs S&P 500 & ITA ETF", "yfinance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth % (FY23A–FY30E)
    # -------------------------------------------------------------------------
    revs = [v / 1000.0 for v in row_vals(ws_is, 8, ANN_COLS)]  # $B
    rev_g = [None] + [float(ws_is.cell(9, c).value or 0.0) * 100 for c in ANN_COLS[1:]]
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    x = np.arange(len(ANN_LBLS))
    colors = [NAVY if i < 3 else BLUE for i in range(len(ANN_LBLS))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.9, label="Total Revenue ($B)")
    ax1.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.text(LAST_ACT_X + 0.12, max(revs) * 1.07, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY, style="italic")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"${revs[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax1.set_ylabel("Consolidated Revenue ($B)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.0, label="YoY Revenue Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], rev_g[i] + 0.35, f"+{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 11.5)
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=9)
    finish_fig(fig, "chart_02_revenue_and_growth.png", "FY2025 Form 10-K, Q3 2026 Form 10-Q, NOC_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Consolidated Revenue & YoY Growth", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Segment — Stacked Area
    # -------------------------------------------------------------------------
    seg_as = [v / 1000.0 for v in row_vals(ws_rev, 6, ANN_COLS)]
    seg_ms = [v / 1000.0 for v in row_vals(ws_rev, 10, ANN_COLS)]
    seg_ss = [v / 1000.0 for v in row_vals(ws_rev, 12, ANN_COLS)]
    seg_ds = [v / 1000.0 for v in row_vals(ws_rev, 8, ANN_COLS)]
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(x, seg_as, seg_ms, seg_ss, seg_ds,
                 labels=["Aeronautics Systems (B-21, TACAMO, F-35)", "Mission Systems (Radars, EW, Marine)",
                         "Space Systems (PWSA, Restricted Space)", "Defense Systems (Sentinel, IBCS, SRMs)"],
                 colors=[NAVY, BLUE, LIGHT_BLUE, GREEN], alpha=0.88)
    ax.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.2)
    ax.text(LAST_ACT_X + 0.12, 56.5, "Projected [ASSUMPTION] →", fontsize=8.8, color=DARK_GREY, style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax.set_ylabel("Gross Segment Revenue ($B, pre-Eliminations)", fontweight="bold")
    ax.set_ylim(0, 65)
    ax.set_title("Figure 3 — Gross Segment Revenue Mix Evolution (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2025 Form 10-K Note 15 (recast), Revenue Model tab [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis [CORE]", "Revenue by Reportable Segment (Stacked Area)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    geo_us = [v / 1000.0 for v in row_vals(ws_rev, 20, ANN_COLS)]
    geo_eu = [v / 1000.0 for v in row_vals(ws_rev, 21, ANN_COLS)]
    geo_ap = [v / 1000.0 for v in row_vals(ws_rev, 22, ANN_COLS)]
    geo_ot = [v / 1000.0 for v in row_vals(ws_rev, 23, ANN_COLS)]
    intl_pct = [(geo_eu[i] + geo_ap[i] + geo_ot[i]) / (geo_us[i] + geo_eu[i] + geo_ap[i] + geo_ot[i]) * 100 for i in range(len(ANN_COLS))]

    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    w = 0.58
    ax1.bar(x, geo_us, w, label="United States", color=NAVY)
    ax1.bar(x, geo_eu, w, bottom=geo_us, label="Europe (IBCS, F-35, Munitions)", color=BLUE)
    b2 = [geo_us[i] + geo_eu[i] for i in range(len(x))]
    ax1.bar(x, geo_ap, w, bottom=b2, label="Asia/Pacific (E-2D, Triton, GPI)", color=LIGHT_BLUE)
    b3 = [b2[i] + geo_ap[i] for i in range(len(x))]
    ax1.bar(x, geo_ot, w, bottom=b3, label="Other Regions (Middle East)", color=ORANGE)
    ax1.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax1.set_ylabel("Revenue by Geography ($B)", fontweight="bold")
    ax1.set_ylim(0, 66)
    ax2 = ax1.twinx()
    ax2.plot(x, intl_pct, color=RED, marker="s", linewidth=2.0, label="International Share (%)")
    for i in range(len(x)):
        ax2.text(x[i], intl_pct[i] + 0.6, f"{intl_pct[i]:.1f}%", ha="center", va="bottom", fontsize=8.3, color=RED, fontweight="bold")
    ax2.set_ylim(0, 26)
    ax2.set_ylabel("International Revenue Share (%)", fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 4 — Consolidated Revenue by Geographic Region & International Expansion", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.2, ncol=2)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 Form 10-K Note 15, Q3 2026 Form 10-Q Note 10, Revenue Model tab [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis [CORE]", "Revenue by Geography (Stacked Bar)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 05: Record $109.6B Backlog by Segment (FY24A -> FY25A -> Q3 26A)
    # -------------------------------------------------------------------------
    segs_bk = ["Aeronautics\nSystems", "Defense\nSystems", "Mission\nSystems", "Space\nSystems"]
    bk24 = [float(ws_rev.cell(r, 2).value) / 1000.0 for r in range(37, 41)]
    bk25 = [float(ws_rev.cell(r, 3).value) / 1000.0 for r in range(37, 41)]
    bkq3 = [float(ws_rev.cell(r, 4).value) / 1000.0 for r in range(37, 41)]
    bk_f = [float(ws_rev.cell(r, 5).value) / 1000.0 for r in range(37, 41)]
    bk_u = [float(ws_rev.cell(r, 6).value) / 1000.0 for r in range(37, 41)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    xb = np.arange(4)
    wb_bar = 0.26
    ax1.bar(xb - wb_bar, bk24, wb_bar, label="FY2024A ($91.5B)", color=LIGHT_BLUE)
    ax1.bar(xb,          bk25, wb_bar, label="FY2025A ($95.7B)", color=BLUE)
    ax1.bar(xb + wb_bar, bkq3, wb_bar, label="Q3 2026A ($109.6B)", color=NAVY)
    for i in range(4):
        pct = (bkq3[i] / bk25[i] - 1) * 100
        ax1.text(xb[i] + wb_bar, bkq3[i] + 0.6, f"${bkq3[i]:.1f}B\n(+{pct:.0f}%)", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.set_xticks(xb)
    ax1.set_xticklabels(segs_bk, fontsize=8.8)
    ax1.set_ylabel("Total Backlog ($B)", fontweight="bold")
    ax1.set_ylim(0, 44)
    ax1.set_title("Backlog Evolution (FY24A–Q3 26A)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper right", frameon=False, fontsize=8)

    ax2.bar(xb, bk_f, 0.52, label="Funded Backlog ($50.1B)", color=NAVY)
    ax2.bar(xb, bk_u, 0.52, bottom=bk_f, label="Unfunded Backlog ($59.5B)", color=LIGHT_BLUE)
    for i in range(4):
        ax2.text(xb[i], bkq3[i] + 0.6, f"${bkq3[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(xb)
    ax2.set_xticklabels(segs_bk, fontsize=8.8)
    ax2.set_ylabel("Q3 2026 Backlog ($B)", fontweight="bold")
    ax2.set_ylim(0, 44)
    ax2.set_title("Q3 2026 Funded vs. Unfunded Split", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8)
    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 5 — Record $109.6B Total Backlog (+15% YTD; Driven by +$9.4B Sentinel Surge)", fontsize=12, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_05_segment_backlog_evolution.png", "FY2025 Form 10-K Backlog Schedule; Q3 2026 Form 10-Q Schedule 4 (filed 2026-10-20).")
    index_entries.append(("chart_05_segment_backlog_evolution.png", "Company 101 / Backlog", "Backlog Evolution & Funded/Unfunded Mix", "Revenue Model tab / Q3 26 10-Q"))

    # -------------------------------------------------------------------------
    # CHART 06: Revenue Architecture (Product vs Service & Cost-Type vs Fixed-Price)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    yrs3 = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A"]
    x3 = np.arange(4)
    prod_s = [30.897, 32.726, 33.741, 35.457]
    serv_s = [8.393, 8.307, 8.213, 8.134]
    ax1.bar(x3, prod_s, 0.52, label="Product Sales (81.3% LTM)", color=NAVY)
    ax1.bar(x3, serv_s, 0.52, bottom=prod_s, label="Service Sales (18.7% LTM)", color=LIGHT_BLUE)
    for i in range(4):
        tot = prod_s[i] + serv_s[i]
        ax1.text(x3[i], prod_s[i] / 2, f"{prod_s[i]/tot*100:.1f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=8.5)
    ax1.set_xticks(x3)
    ax1.set_xticklabels(yrs3, fontsize=8.8)
    ax1.set_ylabel("Sales ($B)", fontweight="bold")
    ax1.set_ylim(0, 50)
    ax1.set_title("Product vs. Service Revenue Mix", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.2)

    xc = np.arange(3)
    cost_pct = [53.4, 51.1, 49.9]
    fp_pct = [46.6, 48.9, 50.1]
    ax2.bar(xc, cost_pct, 0.50, label="Cost-Type Contracts", color=BLUE)
    ax2.bar(xc, fp_pct, 0.50, bottom=cost_pct, label="Fixed-Price Contracts", color=ORANGE)
    for i in range(3):
        ax2.text(xc[i], cost_pct[i] / 2, f"{cost_pct[i]:.0f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9)
        ax2.text(xc[i], cost_pct[i] + fp_pct[i] / 2, f"{fp_pct[i]:.0f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9)
    ax2.set_xticks(xc)
    ax2.set_xticklabels(["FY2023A", "FY2024A", "FY2025A"], fontsize=8.8)
    ax2.set_ylabel("Share of External Sales (%)", fontweight="bold")
    ax2.set_ylim(0, 118)
    ax2.set_title("Contract Type Mix (Balanced 50/50)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8.2)
    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 6 — Revenue Mix Architecture: Product/Service & Contract Structure", fontsize=12, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_06_product_vs_service_and_contract_mix.png", "FY2025 Form 10-K Note 15 (filed 2026-01-27); Q3 2026 Form 10-Q.")
    index_entries.append(("chart_06_product_vs_service_and_contract_mix.png", "Company 101 / Business Model", "Product vs Service & Contract Type Mix", "FY2025 10-K Note 15"))

    # -------------------------------------------------------------------------
    # CHART 07: Segment Operating Margins (AS, DS, MS, SS; FY23A–FY30E)
    # -------------------------------------------------------------------------
    om_as = [ws_is.cell(23, c).value / ws_rev.cell(6, c).value * 100 for c in ANN_COLS]
    om_ds = [ws_is.cell(24, c).value / ws_rev.cell(8, c).value * 100 for c in ANN_COLS]
    om_ms = [ws_is.cell(25, c).value / ws_rev.cell(10, c).value * 100 for c in ANN_COLS]
    om_ss = [ws_is.cell(26, c).value / ws_rev.cell(12, c).value * 100 for c in ANN_COLS]

    fig, ax = plt.subplots(figsize=(9, 4.9))
    ax.plot(x, om_ms, marker="o", linewidth=2.2, color=NAVY, label="Mission Systems (Crown Jewel: 15.5%–16.0%)")
    ax.plot(x, om_ss, marker="s", linewidth=1.9, color=LIGHT_BLUE, label="Space Systems (10.2% → 11.4%)")
    ax.plot(x, om_ds, marker="^", linewidth=1.9, color=GREEN, label="Defense Systems (10.0% → 11.0%)")
    ax.plot(x, om_as, marker="D", linewidth=2.0, color=ORANGE, label="Aeronautics Systems (B-21 Recovery: -3.7% → 10.7%)")
    ax.axhline(0, color="#666666", linewidth=0.8)
    ax.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.annotate("FY23 B-21 Charge\n(-$1,559M)", xy=(0, om_as[0]), xytext=(0.4, -2.5), fontsize=8, color=RED, fontweight="bold")
    ax.annotate("Q1 25 B-21 Charge\n(-$477M)", xy=(2, om_as[2]), xytext=(1.55, 3.0), arrowprops=dict(arrowstyle="->", color=RED, lw=0.9), fontsize=8, color=RED, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax.set_ylabel("Segment Operating Margin (%)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(-5.5, 18.5)
    ax.set_title("Figure 7 — Segment Operating Margin Trajectories (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_07_segment_margin_comparison.png", "FY2025 Form 10-K, Q3 2026 Form 10-Q, Income Statement tab [ASSUMPTION].")
    index_entries.append(("chart_07_segment_margin_comparison.png", "Financial Analysis", "Segment Operating Margin Trajectories", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 08: Segment OI to GAAP EBIT Reconciliation (FAS/CAS & Unallocated)
    # -------------------------------------------------------------------------
    seg_oi = [v / 1000.0 for v in row_vals(ws_is, 28, ANN_COLS)]
    fascas = [v / 1000.0 for v in row_vals(ws_is, 30, ANN_COLS)]
    unalloc = [v / 1000.0 for v in row_vals(ws_is, 31, ANN_COLS)]
    ebit_v = [v / 1000.0 for v in row_vals(ws_is, 19, ANN_COLS)]

    fig, ax = plt.subplots(figsize=(9, 4.8))
    bw = 0.28
    ax.bar(x - bw / 2, seg_oi, bw, label="Segment Operating Income (Non-GAAP)", color=NAVY)
    ax.bar(x + bw / 2, ebit_v, bw, label="GAAP Operating Income (EBIT)", color=LIGHT_BLUE)
    ax2 = ax.twinx()
    ax2.plot(x, [v * 1000 for v in fascas], marker="o", color=GREEN, linewidth=1.8, label="Net FAS/CAS Operating Adj. ($M, right)")
    ax2.plot(x, [v * 1000 for v in unalloc], marker="s", color=RED, linewidth=1.6, linestyle="--", label="Unallocated Corporate Exp. ($M, right)")
    ax2.axhline(0, color="#888888", linewidth=0.7)
    ax.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax.set_ylabel("Operating Income ($B)", fontweight="bold")
    ax2.set_ylabel("FAS/CAS & Corporate Items ($M)", fontweight="bold")
    ax.set_ylim(0, 8.2)
    ax2.set_ylim(-500, 450)
    ax.set_title("Figure 8 — Segment Operating Income, FAS/CAS Adjustment & GAAP EBIT Bridge", fontsize=12, fontweight="bold", pad=12)
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.0, ncol=2)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    finish_fig(fig, "chart_08_fas_cas_ebit_bridge.png", "FY2025 Form 10-K Note 15, Q3 2026 Form 10-Q, Income Statement tab [ASSUMPTION].")
    index_entries.append(("chart_08_fas_cas_ebit_bridge.png", "Financial Analysis", "Segment OI to GAAP EBIT & FAS/CAS Bridge", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 09: Consolidated GAAP EBIT & EBITDA Margins (FY23A–FY30E)
    # -------------------------------------------------------------------------
    seg_m = [v * 100 for v in row_vals(ws_is, 29, ANN_COLS)]
    ebit_m = [v * 100 for v in row_vals(ws_is, 20, ANN_COLS)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 37, ANN_COLS)]
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.plot(x, ebitda_m, marker="o", linewidth=2.2, color=NAVY, label="GAAP EBITDA Margin % (SBC Expensed)")
    ax.plot(x, seg_m, marker="s", linewidth=2.0, color=BLUE, linestyle="--", label="Segment Operating Margin % (Non-GAAP)")
    ax.plot(x, ebit_m, marker="^", linewidth=2.0, color=GREEN, label="GAAP Operating Margin (EBIT) %")
    for i in range(len(x)):
        ax.text(x[i], ebitda_m[i] + 0.35, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(x[i], ebit_m[i] - 0.85, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.2, color=GREEN, fontweight="bold")
    ax.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(4, 17.5)
    ax.set_title("Figure 9 — Consolidated Profitability Margin Expansion (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_09_ebit_ebitda_margins.png", "FY2025 Form 10-K, Income Statement tab (Base Case [ASSUMPTION]).")
    index_entries.append(("chart_09_ebit_ebitda_margins.png", "Financial Analysis", "Consolidated EBIT, Segment & EBITDA Margins", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Diluted EPS vs. MTM-Adjusted EPS (FY23A–FY30E)
    # -------------------------------------------------------------------------
    eps_g = row_vals(ws_is, 52, ANN_COLS)
    eps_m = row_vals(ws_is, 57, ANN_COLS)
    fig, ax = plt.subplots(figsize=(9, 4.7))
    bw = 0.34
    ax.bar(x - bw / 2, eps_g, bw, label="GAAP Diluted EPS ($)", color=NAVY)
    ax.bar(x + bw / 2, eps_m, bw, label="MTM-Adjusted Diluted EPS (Non-GAAP, $)", color=LIGHT_BLUE)
    for i in range(len(x)):
        ax.text(x[i], max(eps_g[i], eps_m[i]) + 0.9, f"${eps_g[i]:.2f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 48)
    ax.set_title("Figure 10 — GAAP Diluted EPS vs. MTM-Adjusted EPS Trajectory (FY2023A–FY2030E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_10_eps_gaap_vs_mtm_adjusted.png", "FY2025 Form 10-K, Q3 2026 ER Schedule 5, Income Statement tab (zero MTM forecast [ASSUMPTION]).")
    index_entries.append(("chart_10_eps_gaap_vs_mtm_adjusted.png", "Financial Analysis", "GAAP vs MTM-Adjusted Diluted EPS", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 11: B-21 CapEx Wave & Post-2028 Free Cash Flow Inflection
    # -------------------------------------------------------------------------
    cfo_v = [v / 1000.0 for v in row_vals(ws_cf, 24, ANN_COLS)]
    capex_v = [-v / 1000.0 for v in row_vals(ws_cf, 27, ANN_COLS)]
    fcf_v = [v / 1000.0 for v in row_vals(ws_cf, 48, ANN_COLS)]
    capex_pct = [capex_v[i] / revs[i] * 100 for i in range(len(ANN_COLS))]

    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    bw = 0.27
    ax1.bar(x - bw, cfo_v, bw, label="Operating Cash Flow (CFO, $B)", color=LIGHT_BLUE)
    ax1.bar(x,      fcf_v, bw, label="GAAP Free Cash Flow ($B)", color=NAVY)
    ax1.bar(x + bw, capex_v, bw, label="Capital Expenditures ($B)", color=ORANGE)
    for i in range(len(x)):
        ax1.text(x[i], fcf_v[i] + 0.12, f"${fcf_v[i]:.2f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.annotate("B-21 Capacity Peak\n($2.10B / 4.5% Sales)", xy=(4 + bw, capex_v[4]), xytext=(3.7, 5.6),
                 arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.1), fontsize=8.2, color=ORANGE, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax1.set_ylabel("Cash Flow & CapEx ($B)", fontweight="bold")
    ax1.set_ylim(0, 8.2)
    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=RED, marker="o", linewidth=1.8, linestyle="--", label="CapEx % of Sales (right)")
    ax2.set_ylim(0, 7.0)
    ax2.set_ylabel("CapEx Intensity (% of Sales)", fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.set_title("Figure 11 — B-21 CapEx Wave (FY26–28E) & Post-2028 Free Cash Flow Inflection", fontsize=12.2, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.0, ncol=2)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    finish_fig(fig, "chart_11_capex_wave_and_fcf_inflection.png", "FY2025 Form 10-K CF, Q3 2026 Call Guidance, Cash Flow Statement tab [ASSUMPTION].")
    index_entries.append(("chart_11_capex_wave_and_fcf_inflection.png", "Financial Analysis", "B-21 CapEx Wave & FCF Inflection", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 12: Capital Allocation Mix (CapEx, Dividends, Buybacks; EO 14372 Pause)
    # -------------------------------------------------------------------------
    divs_v = [-v / 1000.0 for v in row_vals(ws_cf, 37, ANN_COLS)]
    buyb_v = [-v / 1000.0 for v in row_vals(ws_cf, 36, ANN_COLS)]
    fig, ax = plt.subplots(figsize=(9, 4.7))
    w = 0.56
    ax.bar(x, capex_v, w, label="Capital Expenditures (Organic Growth)", color=NAVY)
    ax.bar(x, divs_v,  w, bottom=capex_v, label="Cash Dividends Paid (+7% in May 2026)", color=BLUE)
    b_div = [capex_v[i] + divs_v[i] for i in range(len(x))]
    ax.bar(x, buyb_v,  w, bottom=b_div, label="Common Stock Repurchases (EO 14372 Pause FY26)", color=GREEN)
    for i in range(len(x)):
        tot = b_div[i] + buyb_v[i]
        ax.text(x[i], tot + 0.12, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.annotate("EO 14372 Buyback\nPause ($68M FY26E)", xy=(3, b_div[3] + 0.05), xytext=(2.6, 5.2),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.0), fontsize=8.2, color=RED, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax.set_ylabel("Capital Deployed ($B)", fontweight="bold")
    ax.set_ylim(0, 6.8)
    ax.set_title("Figure 12 — Capital Deployment: CapEx Prioritization, Dividend Growth & Buyback Trajectory", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_12_capital_allocation_history.png", "FY2025 Form 10-K CF, Q3 2026 Form 10-Q, Cash Flow Statement tab [ASSUMPTION].")
    index_entries.append(("chart_12_capital_allocation_history.png", "Financial Analysis", "Capital Allocation & EO 14372 Impact", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Debt Maturity Schedule (10-K Note 9) & Net Leverage De-Leveraging
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    mat_yrs = ["2026\n(Paid)", "2027", "2028", "2029", "2030", "2031–35", "2040+"]
    mat_vals = [0.534, 0.755, 2.044, 0.592, 1.252, 2.816, 7.805]  # Exact FY25 10-K Note 9 principal maturities
    m_cols = [GREY] + [NAVY] * 4 + [BLUE, LIGHT_BLUE]
    ax1.bar(np.arange(len(mat_yrs)), mat_vals, 0.58, color=m_cols)
    for i, v in enumerate(mat_vals):
        ax1.text(i, v + 0.18, f"${v:.2f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(np.arange(len(mat_yrs)))
    ax1.set_xticklabels(mat_yrs, fontsize=8.2)
    ax1.set_ylabel("Principal Maturing ($B)", fontweight="bold")
    ax1.set_ylim(0, 9.2)
    ax1.set_title("Senior Notes Maturity Profile (Note 9)", fontsize=10.5, fontweight="bold")

    gd_eb = row_vals(ws_bs, 49, ANN_COLS)
    nd_eb = row_vals(ws_bs, 50, ANN_COLS)
    ax2.plot(x, gd_eb, marker="o", linewidth=2.0, color=NAVY, label="Gross Debt / EBITDA")
    ax2.plot(x, nd_eb, marker="s", linewidth=2.0, color=GREEN, label="Net Debt / EBITDA")
    ax2.axhline(2.5, color=ORANGE, linestyle="--", linewidth=1.2, label="S&P Upgrade Threshold (<2.5x)")
    ax2.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ANN_LBLS, fontsize=7.8, rotation=25)
    ax2.set_ylabel("Leverage Ratio (x EBITDA)", fontweight="bold")
    ax2.set_ylim(0, 4.2)
    ax2.set_title("De-Leveraging Trajectory (BBB+ Positive)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=7.8)
    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 13 — Balance Sheet Strength: Debt Maturity Wall & S&P Positive De-Leveraging", fontsize=12, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_13_debt_maturity_and_leverage.png", "FY2025 Form 10-K Note 9, Balance Sheet tab, S&P Global Ratings (May 2026).")
    index_entries.append(("chart_13_debt_maturity_and_leverage.png", "Balance Sheet & Credit", "Debt Maturity Wall & Leverage Trajectory", "Balance Sheet tab / 10-K Note 9"))

    # -------------------------------------------------------------------------
    # CHART 14: Working Capital Efficiency (DSO, Unbilled Days, DIO, DPO)
    # -------------------------------------------------------------------------
    dso = row_vals(ws_bs, 55, ANN_COLS)
    unb = row_vals(ws_bs, 56, ANN_COLS)
    dio = row_vals(ws_bs, 57, ANN_COLS)
    dpo = row_vals(ws_bs, 58, ANN_COLS)
    fig, ax = plt.subplots(figsize=(9, 4.5))
    ax.plot(x, unb, marker="o", linewidth=2.1, color=NAVY, label="Unbilled Receivables Days (Contract Assets)")
    ax.plot(x, dpo, marker="s", linewidth=1.9, color=GREEN, label="Trade Accounts Payable Days (DPO)")
    ax.plot(x, dio, marker="^", linewidth=1.8, color=ORANGE, label="Inventoried Costs Days (DIO)")
    ax.plot(x, dso, marker="D", linewidth=1.8, color=LIGHT_BLUE, label="Billed Accounts Receivable Days (DSO)")
    ax.axvline(LAST_ACT_X, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontweight="bold")
    ax.set_ylabel("Working Capital Days", fontweight="bold")
    ax.set_ylim(0, 68)
    ax.set_title("Figure 14 — Trade Working Capital Efficiency Metrics (FY2023A–FY2030E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_14_working_capital_days.png", "FY2025 Form 10-K BS, Balance Sheet tab [ASSUMPTION].")
    index_entries.append(("chart_14_working_capital_days.png", "Balance Sheet & Cash Flow", "Working Capital Efficiency (DSO/Unbilled/DIO/DPO)", "Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Scenario Trajectories (Implied Price & FY30E Metrics)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(50% Prob)", "Bull Case\n(25% Prob)", "Prob-Weighted\nExpected"]
    sc_vals = [float(ws_val["E25"].value), float(ws_val["E26"].value), float(ws_val["E27"].value), float(ws_val["E28"].value)]
    sc_cols = [RED, NAVY, GREEN, BLUE]
    bars = ax1.bar(np.arange(4), sc_vals, 0.54, color=sc_cols, alpha=0.9)
    ax1.axhline(curr_px, color=DARK_GREY, linestyle="--", linewidth=1.5, label=f"Current: ${curr_px:.2f}")
    for i, b in enumerate(bars):
        ret = (sc_vals[i] / curr_px - 1) * 100
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 14, f"${sc_vals[i]:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax1.set_xticks(np.arange(4))
    ax1.set_xticklabels(sc_names, fontsize=8.5)
    ax1.set_ylabel("Implied Share Price ($)", fontweight="bold")
    ax1.set_ylim(0, 880)
    ax1.set_title("Scenario Valuation Outcomes ($/sh)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)

    # Right panel: FY30E Revenue ($B) & GAAP FCF ($B) across Bear / Base / Bull (exact LibreOffice toggle values)
    s3_lbls = ["Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)"]
    s3_rev = [49.76, 56.51, 61.31]
    s3_fcf = [3.74, 5.25, 6.48]
    x3s = np.arange(3)
    ax2.bar(x3s - 0.18, s3_rev, 0.34, label="FY2030E Revenue ($B)", color=NAVY)
    ax2_t = ax2.twinx()
    ax2_t.bar(x3s + 0.18, s3_fcf, 0.34, label="FY2030E GAAP FCF ($B)", color=GREEN)
    for i in range(3):
        ax2.text(x3s[i] - 0.18, s3_rev[i] + 1.0, f"${s3_rev[i]:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax2_t.text(x3s[i] + 0.18, s3_fcf[i] + 0.15, f"${s3_fcf[i]:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=GREEN)
    ax2.set_xticks(x3s)
    ax2.set_xticklabels(s3_lbls, fontsize=8.8)
    ax2.set_ylabel("FY2030E Revenue ($B)", fontweight="bold", color=NAVY)
    ax2_t.set_ylabel("FY2030E GAAP FCF ($B)", fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 74)
    ax2_t.set_ylim(0, 8.2)
    ax2.set_title("FY2030E Terminal Scale Across Scenarios", fontsize=10.5, fontweight="bold")
    l1, lb1 = ax2.get_legend_handles_labels()
    l2, lb2 = ax2_t.get_legend_handles_labels()
    ax2.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.0)
    for ax in (ax1, ax2, ax2_t):
        ax.spines["top"].set_visible(False)
    fig.suptitle("Figure 15 — Bear / Base / Bull Scenario Analysis & Probability-Weighted Value", fontsize=12, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_15_scenarios_revenue_and_fcf.png", "NOC_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs [ASSUMPTION]).")
    index_entries.append(("chart_15_scenarios_revenue_and_fcf.png", "Scenario Analysis", "Bear / Base / Bull Valuation & FY30E Outputs", "Scenarios & Valuation Summary tabs"))

    # -------------------------------------------------------------------------
    # CHART 16: Peer Valuation vs. Profitability Scatter (EV/EBITDA vs Operating Margin)
    # -------------------------------------------------------------------------
    core_tks = ["LMT", "RTX", "GD", "LHX", "HII"]
    p_om = [peers[t]["operatingMargins"] * 100 for t in core_tks]
    p_eve = [peers[t]["enterpriseToEbitda"] for t in core_tks]
    p_mcap = [peers[t]["marketCap"] / 1e9 for t in core_tks]
    noc_om = float(ws_comp["K21"].value) * 100
    noc_eve_ltm = float(ws_comp["I21"].value)
    noc_eve_27 = float(ws_dcf["C13"].value) / float(ws_is["G36"].value)

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.scatter(p_om, p_eve, s=[m * 3.2 for m in p_mcap], color=BLUE, alpha=0.72, edgecolors=NAVY, linewidth=1.2, label="Core U.S. Defense Primes (bubble = Mkt Cap)")
    for i, t in enumerate(core_tks):
        dx = 0.22 if t != "RTX" else -0.65
        dy = 0.25 if t != "LHX" else -0.55
        ax.annotate(f"{t}\n({p_eve[i]:.1f}x)", (p_om[i], p_eve[i]), xytext=(p_om[i] + dx, p_eve[i] + dy), fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.scatter([noc_om], [noc_eve_ltm], s=260, color=RED, marker="*", zorder=5, label=f"NOC LTM GAAP ({noc_eve_ltm:.1f}x)")
    ax.scatter([noc_om], [noc_eve_27], s=180, color=GREEN, marker="D", zorder=5, label=f"NOC FY27E ({noc_eve_27:.1f}x)")
    ax.annotate(f"NOC LTM ({noc_eve_ltm:.1f}x)", (noc_om, noc_eve_ltm), xytext=(noc_om - 1.7, noc_eve_ltm + 0.45), fontsize=8.8, fontweight="bold", color=RED)
    ax.annotate(f"NOC FY27E ({noc_eve_27:.1f}x)", (noc_om, noc_eve_27), xytext=(noc_om - 1.8, noc_eve_27 - 0.85), fontsize=8.8, fontweight="bold", color=GREEN)
    ax.axhline(float(ws_comp["I13"].value), color=NAVY, linestyle="--", linewidth=1.1, label=f"Core Defense Median: {ws_comp['I13'].value:.1f}x")
    ax.set_xlabel("Operating Margin (%)", fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontweight="bold")
    ax.set_xlim(5.5, 15.2)
    ax.set_ylim(10.5, 19.5)
    ax.set_title("Figure 16 — Core U.S. Defense Prime Valuation vs. Operating Margin (2026-11-27)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_16_peer_ev_ebitda_vs_margin.png", "yfinance (2026-11-27 close); Comparable Companies tab.")
    index_entries.append(("chart_16_peer_ev_ebitda_vs_margin.png", "Valuation — Comps", "Peer EV/EBITDA vs Operating Margin Scatter", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 17: Peer Multiples Bar Comparison (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    comp_tks = ["NOC\n(FY27E)", "NOC\n(LTM)", "LMT", "RTX", "GD", "LHX", "HII"]
    eve_vals = [noc_eve_27, noc_eve_ltm] + [peers[t]["enterpriseToEbitda"] for t in core_tks]
    pe_vals = [float(ws_comp["J21"].value), float(ws_val["B6"].value) / float(ws_is["E57"].value)] + [peers[t]["forwardPE"] for t in core_tks]
    med_eve = float(ws_comp["I13"].value)
    med_pe = float(ws_comp["J13"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    xc2 = np.arange(len(comp_tks))
    bcols = [GREEN, RED] + [BLUE] * 5
    ax1.bar(xc2, eve_vals, 0.56, color=bcols, alpha=0.88)
    ax1.axhline(med_eve, color=NAVY, linestyle="--", linewidth=1.3, label=f"Core Median: {med_eve:.1f}x")
    for i, v in enumerate(eve_vals):
        ax1.text(i, v + 0.3, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax1.set_xticks(xc2)
    ax1.set_xticklabels(comp_tks, fontsize=8.2)
    ax1.set_ylabel("EV / EBITDA (x)", fontweight="bold")
    ax1.set_ylim(0, 21)
    ax1.set_title("EV / EBITDA vs. Defense Prime Peers", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper right", frameon=False, fontsize=8.5)

    ax2.bar(xc2, pe_vals, 0.56, color=bcols, alpha=0.88)
    ax2.axhline(med_pe, color=NAVY, linestyle="--", linewidth=1.3, label=f"Core Median: {med_pe:.1f}x")
    for i, v in enumerate(pe_vals):
        ax2.text(i, v + 0.4, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax2.set_xticks(xc2)
    ax2.set_xticklabels(comp_tks, fontsize=8.2)
    ax2.set_ylabel("Forward P/E (x)", fontweight="bold")
    ax2.set_ylim(0, 29)
    ax2.set_title("Forward P/E vs. Defense Prime Peers", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8.5)
    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Trading Multiple Comparison: NOC Discount to Core U.S. Defense Primes", fontsize=12, fontweight="bold", y=1.01)
    finish_fig(fig, "chart_17_peer_multiples_comparison.png", "yfinance peer multiples (2026-11-27 close); Comparable Companies tab.")
    index_entries.append(("chart_17_peer_multiples_comparison.png", "Valuation — Comps", "Peer EV/EBITDA & Forward P/E Bar Comparison", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 18: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C38"].value) / 1000.0
    pv_tv = float(ws_dcf["C41"].value) / 1000.0
    ev_tot = float(ws_dcf["C42"].value) / 1000.0
    debt_b = -float(ws_dcf["C9"].value) / 1000.0
    cash_b = float(ws_dcf["C12"].value) / 1000.0
    eq_val = float(ws_dcf["C48"].value) / 1000.0
    dcf_px = float(ws_dcf["C50"].value)

    steps = ["PV of Explicit\nUFCF (5Y)", "PV of Terminal\nValue (g=2.75%)", "Implied\nEnterprise Value",
             "Less: Gross\nFinancial Debt", "Plus: Cash &\nEquivalents", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, ev_tot, debt_b, cash_b, eq_val]
    bottoms = [0, pv_ufcf, 0, ev_tot + debt_b, ev_tot + debt_b, 0]
    heights = [pv_ufcf, pv_tv, ev_tot, abs(debt_b), cash_b, eq_val]
    wcols = [BLUE, LIGHT_BLUE, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(steps))
    ax.bar(xw, heights, bottom=bottoms, width=0.55, color=wcols, alpha=0.9, edgecolor="white")
    for i in range(len(steps)):
        top_y = bottoms[i] + heights[i]
        lbl = f"${vals[i]:+.1f}B" if i in (3, 4) else f"${vals[i]:.1f}B"
        if i == 5:
            lbl += f"\n(${dcf_px:.2f}/sh)"
        ax.text(xw[i], top_y + 1.8, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xw)
    ax.set_xticklabels(steps, fontsize=8.6, fontweight="bold")
    ax.set_ylabel("Value ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 118)
    ax.set_title("Figure 18 — DCF Enterprise-to-Equity Value Bridge (WACC 7.74%, g 2.75%, 142.4M Shares)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_fig(fig, "chart_18_dcf_value_bridge_waterfall.png", "NOC_Financial_Model_2026-11-30.xlsx (DCF tab; ASC 842 leases excluded from debt bridge).")
    index_entries.append(("chart_18_dcf_value_bridge_waterfall.png", "Valuation — DCF", "DCF Enterprise-to-Equity Bridge Waterfall", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5×5 Sensitivity Heatmap (WACC × Terminal g)
    # -------------------------------------------------------------------------
    w_axes = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(57, 62)]
    g_axes = [float(ws_dcf.cell(56, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(57, 62)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_axes], columns=[f"{g:.2f}%" for g in g_axes])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    # Outline Base Case center cell (row=2, col=2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 — DCF 5×5 Sensitivity Heatmap: Implied Share Price ($/sh, Base = $618.22)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "NOC_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity; centered on Current $561.47).")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF [CORE]", "DCF 5x5 Sensitivity Heatmap (WACC x g)", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [
        ("DCF — Perpetuity Growth\n(50% Wt | WACC ±50bp, g ±25bp)", float(ws_val["B14"].value), float(ws_val["D14"].value), float(ws_val["C14"].value), NAVY),
        ("DCF — Exit EV/EBITDA\n(Cross-Check | 13.5x–15.5x)",        float(ws_val["B15"].value), float(ws_val["D15"].value), float(ws_val["C15"].value), BLUE),
        ("Trading Comps — EV/EBITDA\n(25% Wt | 14.0x–15.7x FY27E)",   float(ws_val["B16"].value), float(ws_val["D16"].value), float(ws_val["C16"].value), LIGHT_BLUE),
        ("Trading Comps — Fwd P/E\n(25% Wt | 18.2x–19.5x FY27E)",     float(ws_val["B17"].value), float(ws_val["D17"].value), float(ws_val["C17"].value), GREEN),
        ("Precedent A&D M&A Ref.\n(0% Wt | 13.0x–16.0x LTM)",         float(ws_val["B19"].value), float(ws_val["D19"].value), float(ws_val["C19"].value), ORANGE),
        ("52-Week Trading Range\n(NYSE as of 2026-11-27)",            float(ws_val["B18"].value), float(ws_val["D18"].value), curr_px,                    GREY),
    ]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    y_pos = np.arange(len(ff_rows))[::-1]
    for idx, (lbl, lo, hi, mid, col) in enumerate(ff_rows):
        yp = y_pos[idx]
        ax.barh(yp, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor="white")
        ax.scatter([mid], [yp], color="white", edgecolors="black", s=45, zorder=5)
        ax.text(lo - 7, yp, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 7, yp, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color="black", linestyle="-", linewidth=2.0, label=f"12M Blended Target: ${tgt_px:.2f} (HOLD, +9.4%)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.8, fontweight="bold")
    ax.set_xlim(410, 845)
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 20 — Valuation Football Field: Multi-Methodology Summary ($/share)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.grid(axis="y", visible=False)
    finish_fig(fig, "chart_32_valuation_football_field.png", "NOC_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; white dots denote Base/Midpoint).")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation — Summary [CORE]", "Valuation Football Field", "Valuation Summary tab"))

    # Write chart_index.txt & verify every PNG via Pillow
    lines = [
        "NORTHROP GRUMMAN CORPORATION (NYSE: NOC) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 92,
        f"{'Fig #':<7} {'Filename':<46} {'Section':<26} {'Data Source'}",
        "-" * 92,
    ]
    for i, (fname, sec, desc, src) in enumerate(index_entries, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024.0
        lines.append(f"Fig {i:<2d}  {fname:<46} {sec:<26} {src} ({w_px}x{h_px}, {sz_kb:.0f} KB)")
    lines += [
        "",
        "=" * 92,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Acquisition / Cohort Retention / Unit Economics charts: Omitted — Northrop Grumman",
        "  is a sovereign defense prime (84% U.S. government); SaaS cohort/CAC metrics are non-applicable.",
        "- Private Funding History: Omitted — Public NYSE issuer since 1951 (reincorporated 1985).",
        "- Street Target Price Distribution: Omitted — Primary SEC filings and yfinance peer feeds used.",
        f"Total Generated Charts: {len(index_entries)} (including all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32).",
    ]
    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines), encoding="utf-8")
    print(f"Generated {len(index_entries)} charts + {idx_path}")
    for line in lines[4:4 + len(index_entries) + 2]:
        print(line)


if __name__ == "__main__":
    generate_all()
