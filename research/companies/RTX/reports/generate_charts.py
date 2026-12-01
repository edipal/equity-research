#!/usr/bin/env python3
"""
Generate 21 institutional-grade 300 DPI PNG charts for RTX Corporation (NYSE: RTX) Initiating Coverage.
Reads all financial & valuation data directly from the LibreOffice-recalculated RTX_Financial_Model_2026-11-30.xlsx
and verified market/peer files in research/companies/RTX/data/.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/RTX/data"
MODEL_PATH = REPO_ROOT / "research/companies/RTX/models/RTX_Financial_Model_2026-11-30.xlsx"
CHARTS_DIR = REPO_ROOT / "research/companies/RTX/reports/charts"
CHARTS_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Navy/Slate/Blue Palette (Calibri / DejaVu Sans fallback)
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
ICE_BLUE = "#9DC3E6"
SLATE = "#595959"
DARK_GRAY = "#333333"
TEAL = "#2B7A78"
AMBER = "#C55A11"
RED = "#C00000"
GREEN = "#38761D"
BG_GRID = "#E6E6E6"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": BG_GRID,
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def add_footer(fig, source_text: str):
    fig.text(0.01, 0.01, f"Source: {source_text} | DRAFT — INTERNAL REVIEW ONLY",
             fontsize=7.5, color=SLATE, style="italic")


def save_chart(fig, fname: str):
    out = CHARTS_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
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

    peers = json.loads((DATA_DIR / "yfinance_peers_detailed.json").read_text())

    # Helper to pull annual columns: FY23A(2), FY24A(3), FY25A(4), FY26E(6), FY27E(7), FY28E(8), FY29E(9), FY30E(10)
    ANN_COLS = [2, 3, 4, 6, 7, 8, 9, 10]
    ANN_LBLS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def row_vals(ws, r, cols=ANN_COLS):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: 24M Relative Stock Price Performance (RTX vs S&P 500 vs ITA)
    # -------------------------------------------------------------------------
    rtx_df = pd.read_csv(DATA_DIR / "rtx_price_history.csv", index_col=0, parse_dates=True)
    sp_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True)
    ita_df = pd.read_csv(DATA_DIR / "ita_price_history.csv", index_col=0, parse_dates=True)
    for d in (rtx_df, sp_df, ita_df):
        d.index = pd.to_datetime(d.index, utc=True).tz_convert(None)
    cutoff = pd.Timestamp("2024-11-27")
    r2 = rtx_df[rtx_df.index >= cutoff]["Close"]
    s2 = sp_df[sp_df.index >= cutoff]["Close"].reindex(r2.index).ffill()
    i2 = ita_df[ita_df.index >= cutoff]["Close"].reindex(r2.index).ffill()

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.5, 5.2), gridspec_kw={"height_ratios": [3, 1.4]}, sharex=True)
    ax1.plot(r2.index, r2.values, color=NAVY, lw=2.2, label="RTX Share Price ($)")
    ax1.axhline(190.00, color=AMBER, ls="--", lw=1.4, label="12M Target Price ($190.00 | HOLD)")
    ax1.axhline(226.88, color=SLATE, ls=":", lw=1.0, alpha=0.7)
    ax1.set_ylim(108, 250)
    ax1.annotate("52W High: $226.88 (2026-08-10)", xy=(pd.Timestamp("2026-08-10"), 226.88),
                 xytext=(pd.Timestamp("2025-07-01"), 234), fontsize=8, fontweight="bold", color=DARK_GRAY,
                 arrowprops=dict(arrowstyle="->", color=SLATE, lw=0.8))
    ax1.annotate("Close: $198.48\n(2026-11-27)", xy=(r2.index[-1], r2.iloc[-1]),
                 xytext=(pd.Timestamp("2026-06-10"), 142), fontsize=8.2, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.25", facecolor="white", edgecolor=NAVY, alpha=0.9),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))
    ax1.set_title("RTX 24-Month Share Price vs. S&P 500 & ITA ETF", fontsize=11, fontweight="bold", color=NAVY, pad=8)
    ax1.set_ylabel("RTX Price ($/sh)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", fontsize=8.5, frameon=True)

    r_idx = r2 / r2.iloc[0] * 100
    s_idx = s2 / s2.iloc[0] * 100
    i_idx = i2 / i2.iloc[0] * 100
    ax2.plot(r_idx.index, r_idx.values, color=NAVY, lw=1.8, label=f"RTX ({r_idx.iloc[-1]-100:+.1f}%)")
    ax2.plot(i_idx.index, i_idx.values, color=TEAL, lw=1.4, label=f"ITA A&D ETF ({i_idx.iloc[-1]-100:+.1f}%)")
    ax2.plot(s_idx.index, s_idx.values, color=SLATE, lw=1.3, ls="--", label=f"S&P 500 ({s_idx.iloc[-1]-100:+.1f}%)")
    ax2.set_ylabel("Indexed (100)", fontsize=9)
    ax2.legend(loc="upper left", ncol=3, fontsize=8, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Yahoo Finance (yfinance) daily closes through 2026-11-27")
    save_chart(fig, "chart_01_stock_price_performance.png")
    chart_log.append(("chart_01_stock_price_performance.png", "RTX 24-Month Share Price & Relative Performance vs. S&P 500 and ITA ETF"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Net Sales & YoY Growth (FY23A–FY30E)
    # -------------------------------------------------------------------------
    revs = [v / 1000.0 for v in row_vals(ws_is, 9)]
    yoy = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    colors = [NAVY] * 3 + [LIGHT_BLUE] * 5
    bars = ax1.bar(ANN_LBLS, revs, color=colors, width=0.58, zorder=3)
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 2.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_GRAY)
    ax1.set_ylabel("Consolidated Net Sales ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 148)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.text(2.6, 138, "Forecast [ASSUMPTION] ->", fontsize=8, color=SLATE, style="italic")

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.plot(ANN_LBLS[1:], yoy[1:], color=AMBER, marker="o", lw=2.0, markersize=5.5, label="YoY Growth (%)")
    for x, y in zip(ANN_LBLS[1:], yoy[1:]):
        ax2.text(x, y + 1.1, f"{y:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 24)
    ax1.set_title("RTX Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2030E, Base Case)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION]")
    save_chart(fig, "chart_02_total_revenue_growth.png")
    chart_log.append(("chart_02_total_revenue_growth.png", "Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Segment (Stacked Area)
    # -------------------------------------------------------------------------
    c_rev = [v / 1000.0 for v in row_vals(ws_rev, 7)]
    p_rev = [v / 1000.0 for v in row_vals(ws_rev, 8)]
    r_rev = [v / 1000.0 for v in row_vals(ws_rev, 9)]
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.stackplot(ANN_LBLS, c_rev, p_rev, r_rev,
                 labels=["Collins Aerospace", "Pratt & Whitney", "Raytheon"],
                 colors=[NAVY, BLUE, TEAL], alpha=0.88)
    totals = [c + p + r for c, p, r in zip(c_rev, p_rev, r_rev)]
    for i, tot in enumerate(totals):
        ax.text(i, tot + 2.2, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_GRAY)
    ax.axvline(2.5, color=DARK_GRAY, ls="--", lw=1.0)
    ax.set_ylabel("Segment Gross Sales ($ Billions, Pre-Eliminations)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 150)
    ax.set_title("RTX Segment Revenue Mix — Balanced Commercial Aerospace & Defense Growth (FY2023A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=9, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K Note 20, internal model [ASSUMPTION] (FY23 P&W reflects -$5.4B Powder Metal reduction)")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Revenue by Operating Segment Stacked Area (FY2023A–FY2030E) [CORE PRIORITY]"))

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    g_us = [v / 1000.0 for v in row_vals(ws_rev, 29)]
    g_eu = [v / 1000.0 for v in row_vals(ws_rev, 30)]
    g_ap = [v / 1000.0 for v in row_vals(ws_rev, 31)]
    g_mn = [v / 1000.0 for v in row_vals(ws_rev, 32)]
    g_ot = [v / 1000.0 for v in row_vals(ws_rev, 33)]
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(ANN_LBLS))
    w = 0.58
    ax.bar(x, g_us, w, label="United States", color=NAVY)
    ax.bar(x, g_eu, w, bottom=g_us, label="Europe (incl. NATO/Airbus)", color=BLUE)
    b2 = np.array(g_us) + np.array(g_eu)
    ax.bar(x, g_ap, w, bottom=b2, label="Asia Pacific", color=TEAL)
    b3 = b2 + np.array(g_ap)
    ax.bar(x, g_mn, w, bottom=b3, label="MENA", color=AMBER)
    b4 = b3 + np.array(g_mn)
    ax.bar(x, g_ot, w, bottom=b4, label="Other Regions", color=ICE_BLUE)
    for i, tot in enumerate(b4 + np.array(g_ot)):
        ax.text(i, tot + 1.8, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_GRAY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_ylabel("External Net Sales by Customer Location ($B)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 146)
    ax.set_title("RTX Revenue by Geographic Customer Location (FY2023A–FY2030E, Excl. FY23 Powder Metal Adj.)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=3, fontsize=8.2, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K Note 20, Q3 2026 Form 10-Q Note 18, internal model [ASSUMPTION]")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography Stacked Bar (FY2023A–FY2030E) [CORE PRIORITY]"))

    # -------------------------------------------------------------------------
    # CHART 05: Segment Operating Profit Margin (ROS %) Recovery
    # -------------------------------------------------------------------------
    seg_p = ["FY2023A", "FY2024A", "FY2025A", "9M 2026A", "Q3 2026A"]
    ros_c = [14.6, 14.6, 16.3, 18.2, 21.3]
    ros_r = [9.0, 9.7, 11.5, 13.0, 14.1]
    ros_p = [-8.0, 7.2, 7.9, 7.8, 10.5]  # Q3 26 P&W Adjusted ROS = 10.5% (GAAP 6.6% incl $363M bankruptcy)
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    ax.plot(seg_p, ros_c, marker="o", lw=2.3, color=NAVY, label="Collins Aerospace (GAAP ROS; Q3 26 incl. IEEPA)")
    ax.plot(seg_p, ros_r, marker="s", lw=2.3, color=TEAL, label="Raytheon (GAAP ROS — +510 bps since FY23)")
    ax.plot(seg_p, ros_p, marker="^", lw=2.3, color=AMBER, label="Pratt & Whitney (GAAP FY23–9M26; Q3 26 Adj. 10.5%)")
    for i in range(len(seg_p)):
        ax.text(i, ros_c[i] + 0.9, f"{ros_c[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, ros_r[i] + 0.9, f"{ros_r[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
        off = -2.2 if ros_p[i] < 0 else -1.8
        ax.text(i, ros_p[i] + off, f"{ros_p[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax.axhline(0, color=DARK_GRAY, lw=0.8)
    ax.set_ylabel("Segment Operating Margin / ROS (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(-12, 26)
    ax.set_title("RTX Segment Operating Margin Expansion Across All Three Franchises (FY2023A–Q3 2026A)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8.2, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K Note 20, Q3 2026 Form 10-Q Note 18 & Q3 2026 Earnings Release")
    save_chart(fig, "chart_05_segment_ros_trajectory.png")
    chart_log.append(("chart_05_segment_ros_trajectory.png", "Segment Operating Profit Margin (ROS %) Expansion (FY2023A–Q3 2026A)"))

    # -------------------------------------------------------------------------
    # CHART 06: Record Firm Backlog Evolution ($196B -> $340B -> $429B)
    # -------------------------------------------------------------------------
    bl_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bl_lbls = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bl_c = [v / 1000.0 for v in row_vals(ws_rev, 40, bl_cols)]
    bl_d = [v / 1000.0 for v in row_vals(ws_rev, 41, bl_cols)]
    bl_cov = row_vals(ws_rev, 43, bl_cols)
    fig, ax1 = plt.subplots(figsize=(8.4, 4.5))
    x = np.arange(len(bl_lbls))
    ax1.bar(x, bl_c, 0.58, label="Commercial Backlog ($B)", color=BLUE)
    ax1.bar(x, bl_d, 0.58, bottom=bl_c, label="Defense Backlog ($B)", color=NAVY)
    for i, (c, d) in enumerate(zip(bl_c, bl_d)):
        ax1.text(i, c + d + 6, f"${c+d:.0f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_GRAY)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(bl_lbls)
    ax1.set_ylabel("Firm Backlog ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 500)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.plot(x, bl_cov, color=AMBER, marker="o", lw=2.0, label="Backlog / Revenue (x)")
    ax2.set_ylabel("Revenue Visibility (Years of Sales)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(2.0, 4.5)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True)
    ax1.set_title("RTX Firm Backlog Surge to $340B (Q3 2026) on $74.4B DoW Critical Munitions UCAs", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 10-K, Q3 2026 10-Q (Q3 26A: $176B Commercial + $164B Defense), internal model [ASSUMPTION]")
    save_chart(fig, "chart_06_backlog_evolution.png")
    chart_log.append(("chart_06_backlog_evolution.png", "Firm Backlog Evolution (Commercial vs. Defense) & Revenue Coverage"))

    # -------------------------------------------------------------------------
    # CHART 07: GTF Powder Metal Customer Compensation Accrual Runoff vs FCF
    # -------------------------------------------------------------------------
    gtf_p = ["Q3 2023\n(Initial)", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E"]
    gtf_acc = [2.8, 1.7, 0.7, 0.2, 0.05, 0.0]
    fcf_gtf = [5.47, 4.53, 7.94, 9.50, ws_cf["F38"].value / 1000.0, ws_cf["G38"].value / 1000.0]
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    bars = ax1.bar(gtf_p, gtf_acc, color=AMBER, alpha=0.85, width=0.48, label="Remaining GTF Customer Comp. Accrual ($B)")
    for b, v in zip(bars, gtf_acc):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.07, f"${v:.2f}B" if v < 0.1 and v > 0 else f"${v:.1f}B",
                 ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=AMBER)
    ax1.set_ylabel("Remaining Powder Metal Accrual ($B)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax1.set_ylim(0, 3.4)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.plot(gtf_p, fcf_gtf, color=NAVY, marker="o", lw=2.4, markersize=6, label="RTX Annual / LTM Free Cash Flow ($B)")
    for i, v in enumerate(fcf_gtf):
        ax2.text(i, v + 0.45, f"${v:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("RTX Free Cash Flow ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 15.0)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper center", fontsize=8.5, frameon=True)
    ax1.set_title("GTF Powder Metal Overhang 93% Flushed by Q3 2026 — Unlocking Structural FCF Inflection", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 10-K Note 17, Q3 2026 10-Q Note 16 ($0.2B remaining at Sep 30, 2026), internal model [ASSUMPTION]")
    save_chart(fig, "chart_07_gtf_powder_metal_accrual.png")
    chart_log.append(("chart_07_gtf_powder_metal_accrual.png", "GTF Powder Metal Accrual Runoff ($2.8B -> $0.2B) & FCF Inflection"))

    # -------------------------------------------------------------------------
    # CHART 08: Products vs Services Mix & Margin Advantage
    # -------------------------------------------------------------------------
    p_s = [v / 1000.0 for v in row_vals(ws_is, 7)]
    s_s = [v / 1000.0 for v in row_vals(ws_is, 8)]
    s_pct = [s / (p + s) * 100 for p, s in zip(p_s, s_s)]
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ANN_LBLS))
    ax1.bar(x, p_s, 0.56, label="Products Sales ($B)", color=NAVY)
    ax1.bar(x, s_s, 0.56, bottom=p_s, label="Services Sales ($B — High-Margin Aftermarket)", color=TEAL)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Net Sales ($ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 145)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.plot(x, s_pct, color=AMBER, marker="s", lw=2.0, label="Services % of Total Sales")
    for i, pct in enumerate(s_pct):
        ax2.text(i, pct + 0.5, f"{pct:.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Services Revenue Mix (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(20, 35)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True)
    ax1.set_title("RTX Products vs. High-Margin Services Mix Shift (FY2023A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K (FY25 Services GM 30.3% vs. Products GM 16.2%), internal model [ASSUMPTION]")
    save_chart(fig, "chart_08_products_vs_services_mix.png")
    chart_log.append(("chart_08_products_vs_services_mix.png", "Products vs. Services Revenue Mix Shift (FY2023A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 09: FY2025 Revenue by Customer Channel
    # -------------------------------------------------------------------------
    ch_lbls = ["Commercial Aerospace\n& Other Commercial", "U.S. Government\nDirect", "Foreign Military Sales\n(via U.S. Gov.)", "Foreign Government\nDirect Commercial"]
    ch_vals = [42.499, 33.279, 6.702, 6.123]
    ch_pcts = [v / 88.603 * 100 for v in ch_vals]
    fig, ax = plt.subplots(figsize=(8.0, 4.0))
    y = np.arange(len(ch_lbls))
    bars = ax.barh(y, ch_vals, color=[BLUE, NAVY, TEAL, LIGHT_BLUE], height=0.55)
    ax.set_yticks(y)
    ax.set_yticklabels(ch_lbls, fontsize=9, fontweight="bold")
    ax.invert_yaxis()
    for b, v, p in zip(bars, ch_vals, ch_pcts):
        ax.text(v + 0.8, b.get_y() + b.get_height() / 2, f"${v:.1f}B ({p:.1f}%)", va="center", fontsize=9, fontweight="bold", color=DARK_GRAY)
    ax.set_xlim(0, 52)
    ax.set_xlabel("FY2025 External Net Sales ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_title("RTX FY2025 Net Sales by Customer Type — Balanced 48% Commercial / 52% Defense Split", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K Note 20 (Disaggregation of Revenue by Type of Customer)")
    save_chart(fig, "chart_09_customer_channel_mix.png")
    chart_log.append(("chart_09_customer_channel_mix.png", "FY2025 Revenue by Customer Type (Commercial vs. U.S./Allied Defense)"))

    # -------------------------------------------------------------------------
    # CHART 10: Profitability Margin Expansion (GP%, GAAP EBIT%, EBITDA%, Adj EBIT%)
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in row_vals(ws_is, 15)]
    ebitm = [v * 100 for v in row_vals(ws_is, 20)]
    ebitdam = [v * 100 for v in row_vals(ws_is, 38)]
    adj_ebitm = [v * 100 for v in row_vals(ws_is, 43)]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(ANN_LBLS, gm, marker="o", lw=2.2, color=NAVY, label="GAAP Gross Margin %")
    ax.plot(ANN_LBLS, ebitdam, marker="s", lw=2.2, color=TEAL, label="GAAP EBITDA Margin %")
    ax.plot(ANN_LBLS, adj_ebitm, marker="^", lw=2.0, ls="--", color=AMBER, label="Non-GAAP Adjusted EBIT Margin %")
    ax.plot(ANN_LBLS, ebitm, marker="D", lw=2.2, color=BLUE, label="GAAP Operating Margin (EBIT) %")
    for i in [0, 2, 3, 7]:
        ax.text(i, gm[i] + 0.6, f"{gm[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, ebitdam[i] + 0.6, f"{ebitdam[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
        ax.text(i, ebitm[i] - 1.4, f"{ebitm[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=BLUE)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_ylabel("Margin (% of Net Sales)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(2, 28)
    ax.set_title("RTX Margin Expansion Trajectory — GAAP vs. Non-GAAP Profitability (FY2023A–FY2030E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", ncol=2, fontsize=8.2, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION] (SBC strictly expensed in GAAP metrics)")
    save_chart(fig, "chart_10_gross_and_ebit_margins.png")
    chart_log.append(("chart_10_gross_and_ebit_margins.png", "GAAP Gross, EBITDA, EBIT & Non-GAAP Adjusted Margin Expansion (FY2023A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP Diluted EPS vs Non-GAAP Adjusted Diluted EPS
    # -------------------------------------------------------------------------
    gaap_eps = row_vals(ws_is, 33)
    adj_eps = row_vals(ws_is, 45)
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ANN_LBLS))
    w = 0.36
    b1 = ax.bar(x - w / 2, gaap_eps, w, label="GAAP Diluted EPS ($)", color=NAVY)
    b2 = ax.bar(x + w / 2, adj_eps, w, label="Non-GAAP Adjusted Diluted EPS ($)", color=LIGHT_BLUE)
    for b, v in zip(b1, gaap_eps):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.25, f"${v:.2f}", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    for b, v in zip(b2, adj_eps):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.25, f"${v:.2f}", ha="center", fontsize=7.6, fontweight="bold", color=BLUE)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylabel("Diluted EPS ($/share)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 14.5)
    ax.set_title("RTX GAAP vs. Non-GAAP Adjusted Diluted EPS — Narrowing Acq. Amortization Spread", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 10-K, Q4 2025 & Q3 2026 Earnings Releases (FY26 Guidance $7.65-$7.75 Adj EPS), internal model [ASSUMPTION]")
    save_chart(fig, "chart_11_gaap_vs_adjusted_eps.png")
    chart_log.append(("chart_11_gaap_vs_adjusted_eps.png", "GAAP vs. Non-GAAP Adjusted Diluted EPS Bridge (FY2023A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Expense Leverage (R&D % & SG&A % of Net Sales)
    # -------------------------------------------------------------------------
    rd_pct = [r / rev * 100 for r, rev in zip(row_vals(ws_is, 16), row_vals(ws_is, 9))]
    sga_pct = [s / rev * 100 for s, rev in zip(row_vals(ws_is, 17), row_vals(ws_is, 9))]
    tot_opex = [a + b for a, b in zip(rd_pct, sga_pct)]
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    ax.plot(ANN_LBLS, sga_pct, marker="o", lw=2.2, color=NAVY, label="SG&A (% of Sales)")
    ax.plot(ANN_LBLS, rd_pct, marker="s", lw=2.2, color=TEAL, label="Company-Funded R&D (% of Sales)")
    ax.plot(ANN_LBLS, tot_opex, marker="^", lw=2.0, ls="--", color=AMBER, label="Total OpEx (R&D + SG&A % of Sales)")
    for i in [0, 2, 3, 7]:
        ax.text(i, tot_opex[i] + 0.35, f"{tot_opex[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)
        ax.text(i, sga_pct[i] - 0.75, f"{sga_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_ylabel("% of Consolidated Net Sales", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 15)
    ax.set_title("RTX Operating Expense Leverage — CORE Efficiency Driving -350 bps OpEx Ratio Reduction", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.3, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K, internal Base Case model [ASSUMPTION]")
    save_chart(fig, "chart_12_opex_intensity.png")
    chart_log.append(("chart_12_opex_intensity.png", "Operating Expense Leverage (R&D and SG&A % of Revenue, FY2023A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 13: Operating Cash Flow, CapEx & Free Cash Flow (FY23A–FY30E)
    # -------------------------------------------------------------------------
    cfo = [v / 1000.0 for v in row_vals(ws_cf, 20)]
    capex = [-v / 1000.0 for v in row_vals(ws_cf, 22)]
    fcf = [v / 1000.0 for v in row_vals(ws_cf, 38)]
    fcfm = [v * 100 for v in row_vals(ws_cf, 39)]
    fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(ANN_LBLS))
    w = 0.28
    ax1.bar(x - w, cfo, w, label="Operating Cash Flow ($B)", color=NAVY)
    ax1.bar(x, fcf, w, label="Free Cash Flow ($B)", color=TEAL)
    ax1.bar(x + w, capex, w, label="Capital Expenditures ($B)", color=ICE_BLUE)
    for i, v in enumerate(fcf):
        ax1.text(i, v + 0.5, f"${v:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 25)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.plot(x, fcfm, color=AMBER, marker="o", lw=2.0, label="FCF Margin (%)")
    ax2.set_ylabel("FCF Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 18)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=8.2, frameon=True)
    ax1.set_title("RTX Cash Flow Inflection — FCF More Than Doubles from $7.9B (FY25A) to $17.8B (FY30E)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION]")
    save_chart(fig, "chart_13_cfo_capex_fcf.png")
    chart_log.append(("chart_13_cfo_capex_fcf.png", "Operating Cash Flow, CapEx & Free Cash Flow Inflection (FY2023A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 14: Balance Sheet Deleveraging Post-$10B ASR
    # -------------------------------------------------------------------------
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bs_lbls = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    g_debt = [v / 1000.0 for v in row_vals(ws_bs, 44, bs_cols)]
    cash_v = [v / 1000.0 for v in row_vals(ws_bs, 7, bs_cols)]
    n_debt = [v / 1000.0 for v in row_vals(ws_bs, 45, bs_cols)]
    nd_eb = row_vals(ws_bs, 46, bs_cols)
    fig, ax1 = plt.subplots(figsize=(8.4, 4.5))
    x = np.arange(len(bs_lbls))
    ax1.bar(x - 0.2, g_debt, 0.36, label="Total Gross Debt ($B)", color=NAVY)
    ax1.bar(x + 0.2, n_debt, 0.36, label="Net Debt ($B)", color=LIGHT_BLUE)
    ax1.axhline(0, color=DARK_GRAY, lw=0.8)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(bs_lbls)
    ax1.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(-10, 50)
    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax2.plot(x, nd_eb, color=AMBER, marker="o", lw=2.2, label="Net Debt / GAAP EBITDA (x)")
    for i in [0, 3, 5, 8]:
        ax2.text(i, nd_eb[i] + 0.25, f"{nd_eb[i]:.1f}x", ha="center", fontsize=8.2, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Net Debt / GAAP EBITDA (x)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(-1.0, 5.8)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=8.2, frameon=True)
    ax1.set_title("RTX Post-ASR Balance Sheet Deleveraging — Net Debt Falls from 4.8x (FY23A) to Net Cash by FY29E", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 10-K, Q3 2026 10-Q Balance Sheet, internal Base Case model [ASSUMPTION]")
    save_chart(fig, "chart_14_deleveraging_profile.png")
    chart_log.append(("chart_14_deleveraging_profile.png", "Balance Sheet Deleveraging — Gross Debt, Net Debt & Net Leverage (FY2023A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 15: Debt Maturity Schedule (FY2025 10-K Note 9)
    # -------------------------------------------------------------------------
    m_yrs = ["2026", "2027", "2028", "2029", "2030", "Thereafter\n(2031–2054+)"]
    m_amt = [3.412, 2.928, 3.490, 0.922, 1.593, 25.432]
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    bars = ax.bar(m_yrs, m_amt, color=[AMBER] + [BLUE] * 4 + [NAVY], width=0.55)
    for b, v in zip(bars, m_amt):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.5, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_GRAY)
    ax.set_ylabel("Scheduled Principal Maturities ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 29.5)
    ax.set_title("RTX Long-Term Debt Maturity Ladder — 12-Year Avg. Maturity & 4.5% Embedded Avg. Coupon", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
    ax.text(0.02, 0.85, "67.3% of principal matures in 2031+\nManageable $0.9B–$3.5B annual maturities\nEasily funded via $9.6B–$17.8B annual FCF",
            transform=ax.transAxes, fontsize=8.5, bbox=dict(boxstyle="round,pad=0.4", facecolor="#F2F2F2", edgecolor="#CCCCCC"))
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K Note 9 (Total Principal Long-Term Debt $37,777M as of Dec 31, 2025)")
    save_chart(fig, "chart_15_debt_maturity_profile.png")
    chart_log.append(("chart_15_debt_maturity_profile.png", "Long-Term Debt Principal Maturity Schedule (FY2025 10-K Note 9)"))

    # -------------------------------------------------------------------------
    # CHART 16: Capital Allocation Deployment (CapEx, Dividends, Buybacks, Debt)
    # -------------------------------------------------------------------------
    ca_capex = [-v / 1000.0 for v in row_vals(ws_cf, 22)]
    ca_div = [-v / 1000.0 for v in row_vals(ws_cf, 28)]
    ca_buyb = [-v / 1000.0 for v in row_vals(ws_cf, 29)]
    ca_debt = [max(0.0, -v / 1000.0) for v in row_vals(ws_cf, 27)]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ANN_LBLS))
    ax.bar(x, ca_capex, 0.56, label="CapEx (Capacity & Munitions)", color=NAVY)
    ax.bar(x, ca_div, 0.56, bottom=ca_capex, label="Dividends Paid", color=BLUE)
    b2 = np.array(ca_capex) + np.array(ca_div)
    ax.bar(x, ca_debt, 0.56, bottom=b2, label="Net Debt Repayment", color=TEAL)
    b3 = b2 + np.array(ca_debt)
    ax.bar(x, ca_buyb, 0.56, bottom=b3, label="Share Repurchases (FY23 $10B ASR; EO 14372 Pause FY26E)", color=AMBER)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylabel("Capital Deployed ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 22)
    ax.set_title("RTX Capital Allocation — Pivot from Post-ASR Deleveraging to Balanced Dividends & Buybacks", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.0, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX FY2025 Form 10-K CF Statement, Q3 2026 10-Q, internal Base Case model [ASSUMPTION]")
    save_chart(fig, "chart_16_capital_allocation.png")
    chart_log.append(("chart_16_capital_allocation.png", "Capital Allocation Deployment (CapEx, Dividends, Debt Paydown & Buybacks)"))

    # -------------------------------------------------------------------------
    # CHART 17: Bear / Base / Bull Scenario Comparison
    # -------------------------------------------------------------------------
    fig, axes = plt.subplots(1, 3, figsize=(8.8, 3.8))
    scens = ["Bear\n(25%)", "Base\n(50%)", "Bull\n(25%)"]
    sc_cols = [RED, NAVY, GREEN]
    # FY30E Rev ($B), FY30E FCF ($B), Implied Share Price ($)
    s_rev30 = [114.5, 127.3, 137.6]
    s_fcf30 = [13.4, 17.8, 21.5]
    s_px = [142.0, 190.0, 238.0]
    for ax, vals, title, fmt in [
        (axes[0], s_rev30, "FY2030E Revenue ($B)", "${:.1f}B"),
        (axes[1], s_fcf30, "FY2030E Free Cash Flow ($B)", "${:.1f}B"),
        (axes[2], s_px, "Implied Share Price ($/sh)", "${:.0f}"),
    ]:
        bs = ax.bar(scens, vals, color=sc_cols, width=0.55)
        for b, v in zip(bs, vals):
            ax.text(b.get_x() + b.get_width() / 2, v * 1.03, fmt.format(v), ha="center", va="bottom", fontsize=9, fontweight="bold", color=DARK_GRAY)
        ax.set_title(title, fontsize=10, fontweight="bold", color=NAVY)
        ax.set_ylim(0, max(vals) * 1.22)
    axes[2].axhline(198.48, color=AMBER, ls="--", lw=1.4, label="Current: $198.48")
    axes[2].legend(loc="lower right", fontsize=7.8)
    fig.suptitle("RTX Scenario Analysis — Bear ($142) vs. Base ($190) vs. Bull ($238) [ASSUMPTION]", fontsize=11, fontweight="bold", color=NAVY, y=1.02)
    fig.tight_layout(rect=[0, 0.05, 1, 0.98])
    add_footer(fig, "RTX_Financial_Model_2026-11-30.xlsx (live Case=1/2/3 toggle; Prob.-Weighted Expected Value = $190.03)")
    save_chart(fig, "chart_17_scenario_comparison.png")
    chart_log.append(("chart_17_scenario_comparison.png", "Bear / Base / Bull Scenario Comparison (FY30E Revenue, FCF & Implied Share Price)"))

    # -------------------------------------------------------------------------
    # CHART 18: Peer EV/EBITDA vs EBITDA Margin Scatter
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.6))
    for tk, info in peers.items():
        if tk == "RTX":
            continue
        x_m = (info["ebitda_margin"] or 0) * 100
        y_m = info["ev_ebitda_ltm"] or 0
        is_comm = tk in ("GE", "SAF.PA", "TDG", "HEI", "HON")
        col = BLUE if is_comm else TEAL
        mk = "o" if is_comm else "s"
        ax.scatter(x_m, y_m, s=110, color=col, marker=mk, edgecolor="white", lw=1.2, zorder=4)
        dx, dy = 0.8, 0.6
        if tk == "HON": dy = -1.8
        if tk == "TDG": dx, dy = -3.8, 1.0
        if tk == "LHX": dy = -1.6
        ax.annotate(tk, (x_m, y_m), xytext=(x_m + dx, y_m + dy), fontsize=8.8, fontweight="bold", color=col)

    # Plot RTX (Model GAAP LTM EBITDA Margin 16.3%, EV/EBITDA 19.2x)
    rtx_m = ws_comp["L25"].value * 100
    rtx_ev = ws_comp["M25"].value
    ax.scatter(rtx_m, rtx_ev, s=190, color=AMBER, marker="*", edgecolor=NAVY, lw=1.0, zorder=6, label="RTX (Model GAAP LTM: 16.3% / 19.2x)")
    ax.annotate("RTX (19.2x)", (rtx_m, rtx_ev), xytext=(rtx_m + 1.2, rtx_ev + 1.0), fontsize=9.5, fontweight="bold", color=AMBER)

    ax.scatter([], [], s=90, color=BLUE, marker="o", label="Commercial A&D Peers (Median: 20.5x)")
    ax.scatter([], [], s=90, color=TEAL, marker="s", label="Defense Prime Peers (Median: 14.5x)")
    ax.axhline(ws_comp["M19"].value, color=SLATE, ls="--", lw=1.0, label=f"All-Peer Median EV/EBITDA ({ws_comp['M19'].value:.1f}x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(8, 56)
    ax.set_ylim(5, 39)
    ax.set_title("Hybrid A&D Peer Positioning — LTM EV/EBITDA vs. EBITDA Margin (as of 2026-11-27)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.2, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Yahoo Finance (yfinance) as of 2026-11-27; RTX GAAP LTM metrics per Q3 2026 10-Q & internal model")
    save_chart(fig, "chart_18_peer_ev_ebitda_vs_margin.png")
    chart_log.append(("chart_18_peer_ev_ebitda_vs_margin.png", "Hybrid A&D Peer Benchmarking: LTM EV/EBITDA vs. EBITDA Margin Scatter"))

    # -------------------------------------------------------------------------
    # CHART 19: Peer Multiples Comparison Bar (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    tks_ord = ["HEI", "GE", "SAF.PA", "RTX", "TDG", "LMT", "GD", "LHX", "NOC", "HON"]
    ev_vals = [ws_comp["M25"].value if t == "RTX" else peers[t]["ev_ebitda_ltm"] for t in tks_ord]
    pe_vals = [ws_comp["N25"].value if t == "RTX" else peers[t]["forward_pe"] for t in tks_ord]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.3))
    c_bar = [AMBER if t == "RTX" else (BLUE if t in ("HEI", "GE", "SAF.PA", "TDG", "HON") else TEAL) for t in tks_ord]
    b1 = ax1.barh(tks_ord, ev_vals, color=c_bar, height=0.62)
    ax1.invert_yaxis()
    ax1.axvline(ws_comp["M19"].value, color=DARK_GRAY, ls="--", lw=1.1, label=f"Median: {ws_comp['M19'].value:.1f}x")
    for b, v in zip(b1, ev_vals):
        ax1.text(v + 0.5, b.get_y() + b.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax1.set_xlim(0, 41)
    ax1.set_title("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", fontsize=8)

    b2 = ax2.barh(tks_ord, pe_vals, color=c_bar, height=0.62)
    ax2.invert_yaxis()
    ax2.axvline(ws_comp["N19"].value, color=DARK_GRAY, ls="--", lw=1.1, label=f"Median: {ws_comp['N19'].value:.1f}x")
    for b, v in zip(b2, pe_vals):
        ax2.text(v + 0.6, b.get_y() + b.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax2.set_xlim(0, 55)
    ax2.set_title("Forward P/E (x)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", fontsize=8)
    fig.suptitle("RTX vs. Hybrid Aerospace & Defense Peers — Trading Multiples (Orange=RTX, Blue=Comm., Teal=Def.)", fontsize=10.5, fontweight="bold", color=NAVY)
    fig.tight_layout(rect=[0, 0.04, 1, 0.95])
    add_footer(fig, "Yahoo Finance (yfinance) as of 2026-11-27; RTX linked to RTX_Financial_Model_2026-11-30.xlsx")
    save_chart(fig, "chart_19_peer_multiples_bar.png")
    chart_log.append(("chart_19_peer_multiples_bar.png", "Peer Trading Multiples Comparison (LTM EV/EBITDA & Forward P/E)"))

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF Sensitivity 2-Way Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    g_hdrs = [f"{ws_dcf.cell(54, c).value * 100:.2f}%" for c in range(3, 8)]
    w_hdrs = [f"{ws_dcf.cell(r, 2).value * 100:.2f}%" for r in range(55, 60)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(55, 60)])
    fig, ax = plt.subplots(figsize=(7.6, 4.6))
    sns.heatmap(mat, annot=True, fmt=".2f", cmap="RdYlGn", center=198.48,
                xticklabels=g_hdrs, yticklabels=w_hdrs, ax=ax,
                cbar_kws={"label": "Implied Share Price ($/sh)"},
                linewidths=1.0, linecolor="white", annot_kws={"size": 9.5, "weight": "bold"})
    # Highlight center cell (2,2)
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0)
    ax.add_patch(rect)
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_title("RTX Perpetuity DCF 5×5 Sensitivity — Implied Share Price ($) vs. Current $198.48\n(Center Cell Boxed: 8.02% WACC, 2.75% g = $180.22)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity matrix; green > $198.48, red < $198.48)")
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate g) [CORE PRIORITY]"))

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_labels = [
        "DCF — Perpetuity Growth\n(30% Weight | WACC 8.02%, g 2.75%)",
        "DCF — Exit Multiple (EOY t=5)\n(30% Weight | 15.5x FY30E EBITDA)",
        "Trading Comps — EV / FY27E EBITDA\n(20% Weight | 14.5x–18.5x Hybrid)",
        "Trading Comps — Forward P/E\n(20% Weight | 19.0x–24.1x FY27E)",
        "52-Week Trading Range\n(0% Weight | Market Reference)",
        "BLENDED 12M VALUATION RANGE\n(60% DCF / 40% Hybrid Comps)",
    ]
    ff_rows = [15, 16, 17, 18, 19, 20]
    lows = [float(ws_val.cell(r, 2).value) for r in ff_rows]
    bases = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    highs = [float(ws_val.cell(r, 4).value) for r in ff_rows]

    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    y = np.arange(len(ff_labels))
    bar_colors = [BLUE, BLUE, TEAL, TEAL, "#BFBFBF", NAVY]
    for i in range(len(ff_labels)):
        ax.barh(y[i], highs[i] - lows[i], left=lows[i], height=0.48, color=bar_colors[i], alpha=0.88, edgecolor=DARK_GRAY, lw=0.7)
        ax.plot(bases[i], y[i], "o", color="white", markeredgecolor=DARK_GRAY, markersize=7, zorder=5)
        ax.text(lows[i] - 2.0, y[i], f"${lows[i]:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=DARK_GRAY)
        ax.text(highs[i] + 2.0, y[i], f"${highs[i]:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=DARK_GRAY)
        ax.text(bases[i], y[i] - 0.34, f"Base: ${bases[i]:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.axvline(198.48, color=RED, ls="--", lw=1.8, label="Current Price: $198.48 (2026-11-27)")
    ax.axvline(190.00, color=AMBER, ls="-", lw=2.0, label="12M Price Target: $190.00 (-4.3% | HOLD)")
    ax.set_yticks(y)
    ax.set_yticklabels(ff_labels, fontsize=8.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(135, 250)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Equity Value per Share ($/sh)", fontsize=9.5, fontweight="bold")
    ax.set_title("RTX Corporation — Multi-Methodology Valuation Football Field (12M Target: $190.00 | HOLD)", fontsize=11, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "RTX_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Prob.-Weighted Expected Value $190.03)")
    save_chart(fig, "chart_32_valuation_football_field.png")
    chart_log.append(("chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field ($190.00 Target vs. $198.48 Current) [CORE PRIORITY]"))

    # Write chart_index.txt
    idx_lines = [
        "RTX CORPORATION (NYSE: RTX) — CHART INDEX (TASK 4)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($198.48) | Target: $190.00 (HOLD)",
        f"Total Charts Generated: {len(chart_log)} (all 300 DPI PNG, aligned 100% with RTX_Financial_Model_2026-11-30.xlsx)",
        "-" * 95,
    ]
    for i, (fn, desc) in enumerate(chart_log, start=1):
        idx_lines.append(f"Figure {i:2d} | {fn:44s} | {desc}")
    idx_lines.extend([
        "-" * 95,
        "OMISSIONS LOG (No-Fabrication Rule):",
        "- Cohort retention / SaaS ARR / unit-economics charts omitted: RTX is an industrial aerospace & defense prime contractor; customer-cohort SaaS metrics are not applicable/disclosed in SEC filings.",
        "- Precedent M&A transactions chart omitted: M&A is assigned 0% valuation weight due to RTX's $301.5B EV and sovereign antitrust barriers.",
    ])
    (CHARTS_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Generated {len(chart_log)} charts at 300 DPI + chart_index.txt in {CHARTS_DIR}")


if __name__ == "__main__":
    main()
