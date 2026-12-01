#!/usr/bin/env python3
"""
Generate 20 institutional-quality 300 DPI PNG charts + chart_index.txt for
Palantir Technologies Inc. (NASDAQ: PLTR) Initiating Coverage Report.

Reads directly from the LibreOffice-recalculated Excel workbook
(research/companies/PLTR/models/PLTR_Financial_Model_2026-11-30.xlsx)
and verified market CSVs in research/companies/PLTR/data/.
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = ROOT / "research/companies/PLTR/data"
MODEL_PATH = ROOT / "research/companies/PLTR/models/PLTR_Financial_Model_2026-11-30.xlsx"
CHART_DIR = ROOT / "research/companies/PLTR/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Navy / Blue / Slate Palette
NAVY = "#1F4E79"
DARK_NAVY = "#123252"
MED_BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"
ACCENT_RED = "#C00000"
ACCENT_AMBER = "#BF8F00"
ACCENT_TEAL = "#2F8F83"
BG_WHITE = "#FFFFFF"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.facecolor": BG_WHITE,
    "figure.facecolor": BG_WHITE,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.8,
})


def add_footer(fig, source_text: str):
    fig.text(0.01, 0.01, f"Source: {source_text} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.8, color=SLATE, style="italic")


def save_chart(fig, filename: str):
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor=BG_WHITE)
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

    # Helper to read annual columns (skipping LTM col F=6 for smooth FY22A..FY30E charts):
    # Cols: 2=FY22A, 3=FY23A, 4=FY24A, 5=FY25A, 7=FY26E, 8=FY27E, 9=FY28E, 10=FY29E, 11=FY30E
    ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ANN_LBLS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def get_ann(ws, row):
        return [float(ws.cell(row, c).value or 0.0) for c in ANN_COLS]

    cur_px = float(ws_val["B7"].value)       # 172.17
    tgt_px = float(ws_val["B9"].value)       # 88.00
    wacc = float(ws_dcf["C19"].value)        # 0.1199
    tg = float(ws_dcf["C41"].value)          # 0.0300

    index_entries = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500 & IGV)
    # -------------------------------------------------------------------------
    pltr_h = pd.read_csv(DATA_DIR / "pltr_price_history.csv", parse_dates=["Date"])
    spx_h = pd.read_csv(DATA_DIR / "gspc_price_history.csv", parse_dates=["Date"])
    igv_h = pd.read_csv(DATA_DIR / "igv_price_history.csv", parse_dates=["Date"])
    for df in (pltr_h, spx_h, igv_h):
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_localize(None)
    cutoff = pltr_h["Date"].max() - pd.Timedelta(days=730)
    p2 = pltr_h[pltr_h["Date"] >= cutoff].set_index("Date")["Close"]
    s2 = spx_h[spx_h["Date"] >= cutoff].set_index("Date")["Close"]
    i2 = igv_h[igv_h["Date"] >= cutoff].set_index("Date")["Close"]
    joined = pd.DataFrame({"PLTR": p2, "SPX": s2, "IGV": i2}).dropna()

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [1.3, 1]}, sharex=True)
    ax1.plot(joined.index, joined["PLTR"], color=NAVY, lw=2.0, label=f"PLTR Close (${cur_px:.2f})")
    ax1.axhline(tgt_px, color=ACCENT_RED, ls="--", lw=1.4, label=f"12M Price Target (${tgt_px:.2f}, SELL)")
    ax1.fill_between(joined.index, joined["PLTR"].min()*0.9, joined["PLTR"], color=PALE_BLUE, alpha=0.20)
    ax1.set_title("Palantir Technologies (NASDAQ: PLTR) — 24-Month Stock Price & Relative Performance", color=DARK_NAVY, pad=10)
    ax1.set_ylabel("PLTR Share Price ($)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.grid(True, axis="y")
    ax1.legend(loc="upper left", frameon=True, facecolor=BG_WHITE)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    reb = joined / joined.iloc[0] * 100.0
    ax2.plot(reb.index, reb["PLTR"], color=NAVY, lw=1.8, label=f"PLTR ({reb['PLTR'].iloc[-1]-100:+.0f}%)")
    ax2.plot(reb.index, reb["SPX"], color=MED_BLUE, lw=1.4, ls="-.", label=f"S&P 500 ({reb['SPX'].iloc[-1]-100:+.0f}%)")
    ax2.plot(reb.index, reb["IGV"], color=SLATE, lw=1.4, ls=":", label=f"IGV Software ETF ({reb['IGV'].iloc[-1]-100:+.0f}%)")
    ax2.set_ylabel("Rebased (24M Ago = 100)")
    ax2.grid(True, axis="y")
    ax2.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, ncol=3)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Yahoo Finance daily closing prices through 2026-11-27; internal draft model")
    save_chart(fig, "chart_01_stock_price_performance.png")
    index_entries.append(("chart_01_stock_price_performance.png", "Figure 1: PLTR 24-Month Stock Price & Relative Performance vs. S&P 500 and IGV"))

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth Trajectory (FY22A-FY30E)
    # -------------------------------------------------------------------------
    revs = get_ann(ws_is, 6)
    grs = [23.6] + [(revs[i] / revs[i-1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    colors = [NAVY]*4 + [MED_BLUE]*5
    bars = ax1.bar(ANN_LBLS, [r/1000 for r in revs], color=colors, width=0.58, zorder=3)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0, alpha=0.8)
    ax1.text(3.58, max(revs)/1000 * 0.96, "Forecast [ASSUMPTION] →", fontsize=8.5, color=SLATE, style="italic")
    for b, r in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.55, f"${r/1000:.2f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
    ax1.set_ylabel("Total Revenue ($ Billions)", color=DARK_NAVY)
    ax1.set_ylim(0, max(revs)/1000 * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.grid(True, axis="y", zorder=0)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(ANN_LBLS, grs, color=ACCENT_RED, marker="o", lw=2.2, ms=5.5, label="YoY Revenue Growth (%)", zorder=4)
    for x, g in zip(ANN_LBLS, grs):
        ax2.text(x, g + 3.8, f"{g:.1f}%", ha="center", va="bottom", fontsize=8.0, color=ACCENT_RED, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", color=ACCENT_RED)
    ax2.set_ylim(0, 115)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Palantir Total Revenue ($B) & YoY Growth Trajectory (FY2022A–FY2030E)", color=DARK_NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2024/FY2025 10-K, Q3 2026 8-K Guidance, internal draft Base Case [ASSUMPTION]")
    save_chart(fig, "chart_02_revenue_and_growth.png")
    index_entries.append(("chart_02_revenue_and_growth.png", "Total Revenue ($B) and YoY Growth Trajectory (FY2022A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Segment & Sub-Segment (Stacked Area)
    # -------------------------------------------------------------------------
    us_comm = np.array(get_ann(ws_rev, 6)) / 1000.0
    intl_comm = np.array(get_ann(ws_rev, 8)) / 1000.0
    us_gov = np.array(get_ann(ws_rev, 13)) / 1000.0
    intl_gov = np.array(get_ann(ws_rev, 15)) / 1000.0

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.stackplot(
        ANN_LBLS, us_comm, us_gov, intl_gov, intl_comm,
        labels=["U.S. Commercial (AIP Engine)", "U.S. Government (Maven/TITAN)", "International Government (NATO/Allies)", "International Commercial"],
        colors=[NAVY, MED_BLUE, ACCENT_TEAL, PALE_BLUE], alpha=0.92
    )
    ax.axvline(3, color="#222222", ls="--", lw=1.0)
    ax.text(3.08, 24.0, "Forecast [ASSUMPTION] →", fontsize=8.5, color=DARK_NAVY, style="italic")
    totals = us_comm + us_gov + intl_gov + intl_comm
    for i in [0, 3, 4, 6, 8]:
        ax.text(i, totals[i] + 0.65, f"${totals[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
    ax.set_title("Revenue by Operating Sub-Segment — U.S. Commercial Leading Growth (FY2022A–FY2030E)", color=DARK_NAVY, pad=12)
    ax.set_ylabel("Revenue ($ Billions)")
    ax.set_ylim(0, 29.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor=BG_WHITE)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2024/FY2025 10-K Note 13, Q3 2026 10-Q/8-K, internal draft Base Case [ASSUMPTION]")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "[CORE PRIORITY] Revenue by Operating Sub-Segment Stacked Area (FY2022A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar + U.S. Mix %)
    # -------------------------------------------------------------------------
    us_geo = np.array(get_ann(ws_rev, 25)) / 1000.0
    uk_geo = np.array(get_ann(ws_rev, 27)) / 1000.0
    row_geo = np.array(get_ann(ws_rev, 28)) / 1000.0
    us_mix = us_geo / (us_geo + uk_geo + row_geo) * 100.0

    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    x = np.arange(len(ANN_LBLS))
    ax1.bar(x, us_geo, color=NAVY, width=0.58, label="United States", zorder=3)
    ax1.bar(x, uk_geo, bottom=us_geo, color=LIGHT_BLUE, width=0.58, label="United Kingdom (10-K FY22–25; Est. FY26E+)", zorder=3)
    ax1.bar(x, row_geo, bottom=us_geo + uk_geo, color=LIGHT_GREY, width=0.58, label="Rest of World (Excl. U.S. & U.K.)", zorder=3)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Revenue ($ Billions)")
    ax1.set_ylim(0, 30.0)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.grid(True, axis="y", zorder=0)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, us_mix, color=ACCENT_RED, marker="s", lw=2.0, ms=5, label="U.S. Share of Total Revenue (%)", zorder=4)
    for i, m in enumerate(us_mix):
        ax2.text(i, m + 2.2, f"{m:.0f}%", ha="center", fontsize=8.0, fontweight="bold", color=ACCENT_RED)
    ax2.set_ylabel("U.S. Revenue Mix (%)", color=ACCENT_RED)
    ax2.set_ylim(45, 102)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor=BG_WHITE, fontsize=8.3)
    ax1.set_title("Revenue by Geography — Rising U.S. Concentration (FY2022A–FY2030E)", color=DARK_NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2024/FY2025 10-K Note 13, Q3 2026 10-Q Note 12, internal draft model [ASSUMPTION]")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "[CORE PRIORITY] Revenue by Geography Stacked Bar & U.S. Share % (FY2022A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 05: Quarterly Revenue Inflection & US Commercial Crossover
    # -------------------------------------------------------------------------
    q_lbls = ["Q1 24", "Q2 24", "Q3 24", "Q4 24", "Q1 25", "Q2 25", "Q3 25", "Q4 25", "Q1 26", "Q2 26", "Q3 26", "Q4 26E*"]
    q_tot = [634.3, 678.1, 725.5, 827.5, 883.9, 1003.7, 1181.1, 1406.8, 1632.6, 1935.5, 2313.4, 2651.0]
    q_us_c = [150, 159, 179, 214, 255, 306, 397, 507, 595, 764, 984, 1237]
    q_us_g = [257, 278, 320, 343, 373, 426, 486, 570, 687, 809, 953, 990]

    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    x = np.arange(len(q_lbls))
    ax.bar(x, q_tot, color=[PALE_BLUE]*11 + [LIGHT_GREY], width=0.58, alpha=0.65, label="Total Quarterly Revenue ($M)", zorder=2)
    ax.plot(x, q_us_c, color=NAVY, marker="o", lw=2.3, ms=5.5, label="U.S. Commercial ($M)", zorder=4)
    ax.plot(x, q_us_g, color=ACCENT_TEAL, marker="s", lw=2.1, ms=5.2, ls="--", label="U.S. Government ($M)", zorder=4)
    ax.annotate("Q3 26 Crossover:\nUS Comm ($984M) > US Gov ($953M)", xy=(10, 984), xytext=(5.6, 1780),
                arrowprops=dict(arrowstyle="->", color=ACCENT_RED, lw=1.4), fontsize=8.5, fontweight="bold", color=ACCENT_RED,
                bbox=dict(boxstyle="round,pad=0.3", fc="#FFF5F5", ec=ACCENT_RED, lw=0.8))
    for i in [3, 7, 10, 11]:
        ax.text(i, q_tot[i] + 55, f"${q_tot[i]:,.0f}M", ha="center", fontsize=8.0, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(q_lbls, rotation=20)
    ax.set_ylabel("Quarterly Revenue ($ Millions)")
    ax.set_ylim(0, 3050)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor=BG_WHITE)
    ax.set_title("Quarterly Revenue Inflection — U.S. Commercial Overtakes U.S. Government (Q1 2024–Q4 2026E)", color=DARK_NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR Form 10-Q & 8-K Earnings Releases (Q1 2024–Q3 2026); *Q4 2026E at management guidance midpoint ($2,651M)")
    save_chart(fig, "chart_05_quarterly_revenue_inflection.png")
    index_entries.append(("chart_05_quarterly_revenue_inflection.png", "Quarterly Revenue Acceleration & U.S. Commercial Crossover (Q1 2024–Q4 2026E)"))

    # -------------------------------------------------------------------------
    # CHART 06: Bookings Warning Sign — TCV & US Commercial TCV vs RDV
    # -------------------------------------------------------------------------
    bk_q = ["Q4 24", "Q1 25", "Q2 25", "Q3 25", "Q4 25", "Q1 26", "Q2 26", "Q3 26"]
    tot_tcv = [1790, 1500, 2270, 2760, 4262, 2410, 3373, 2918]
    usc_tcv = [803, 810, 843, 1310, 1344, 1176, 2132, 1463]
    usc_rdv = [1790, 2320, 2790, 3630, 4380, 4920, 6238, 6517]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.7))
    x = np.arange(len(bk_q))
    w = 0.36
    ax1.bar(x - w/2, tot_tcv, width=w, color=NAVY, label="Total Closed TCV ($M)", zorder=3)
    ax1.bar(x + w/2, usc_tcv, width=w, color=LIGHT_BLUE, label="U.S. Commercial TCV ($M)", zorder=3)
    ax1.annotate("Q3 26 Bookings Crack:\nTotal TCV +6% YoY\nUS Comm TCV -31% QoQ", xy=(7 + w/2, 1463), xytext=(4.3, 3550),
                 arrowprops=dict(arrowstyle="->", color=ACCENT_RED, lw=1.4), fontsize=8.4, fontweight="bold", color=ACCENT_RED,
                 bbox=dict(boxstyle="round,pad=0.3", fc="#FFF5F5", ec=ACCENT_RED, lw=0.8))
    ax1.set_xticks(x)
    ax1.set_xticklabels(bk_q)
    ax1.set_ylabel("Quarterly Closed TCV ($M)")
    ax1.set_ylim(0, 4900)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, [r/1000 for r in usc_rdv], color=ACCENT_AMBER, marker="D", lw=2.2, ms=5.5, label="U.S. Commercial RDV ($B, RHS)", zorder=4)
    for i, r in enumerate(usc_rdv):
        ax2.text(i, r/1000 + 0.28, f"${r/1000:.2f}B", ha="center", fontsize=7.8, fontweight="bold", color=ACCENT_AMBER)
    ax2.set_ylabel("U.S. Commercial RDV ($ Billions)", color=ACCENT_AMBER)
    ax2.set_ylim(0, 8.2)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor=BG_WHITE)
    ax1.set_title("Leading Indicator Watch: Quarterly TCV Slowdown vs. U.S. Commercial RDV (Q4 2024–Q3 2026)", color=DARK_NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR Q4 2024–Q3 2026 Form 8-K Earnings Releases & Investor Presentations")
    save_chart(fig, "chart_06_tcv_and_rdv_warning.png")
    index_entries.append(("chart_06_tcv_and_rdv_warning.png", "Quarterly Closed TCV Deceleration vs. U.S. Commercial RDV (Q4 2024–Q3 2026)"))

    # -------------------------------------------------------------------------
    # CHART 07: Customer Count Expansion & Top-20 Average Revenue
    # -------------------------------------------------------------------------
    c_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3 26A"]
    cust_cnt = [367, 497, 711, 954, 1090]
    top20 = [49.4, 54.6, 65.0, 94.0, 146.0]

    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    x = np.arange(len(c_lbls))
    bars = ax1.bar(x, cust_cnt, color=NAVY, width=0.50, label="Active LTM Customer Count", zorder=3)
    for b, v in zip(bars, cust_cnt):
        ax1.text(b.get_x() + b.get_width()/2, v + 22, f"{v:,}", ha="center", fontsize=8.8, fontweight="bold", color=DARK_NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(c_lbls)
    ax1.set_ylabel("Total Active Customers (LTM)", color=DARK_NAVY)
    ax1.set_ylim(0, 1300)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, top20, color=ACCENT_TEAL, marker="o", lw=2.4, ms=6.5, label="Top 20 Customers Avg. LTM Revenue ($M, RHS)", zorder=4)
    for i, v in enumerate(top20):
        ax2.text(i, v + 6.5, f"${v:.0f}M", ha="center", fontsize=8.8, fontweight="bold", color=ACCENT_TEAL)
    ax2.set_ylabel("Top 20 Customers Avg. LTM Revenue ($M)", color=ACCENT_TEAL)
    ax2.set_ylim(0, 180)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor=BG_WHITE)
    ax1.set_title("Customer Scale & Enterprise Concentration — Top 20 Average Reaches $146M (~40% of Rev)", color=DARK_NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2024/FY2025 Form 10-K & Q3 2026 Form 10-Q (p. 22)")
    save_chart(fig, "chart_07_customer_count_and_top20.png")
    index_entries.append(("chart_07_customer_count_and_top20.png", "Active Customer Count & Top-20 Average LTM Revenue (FY2022A–LTM Q3 2026A)"))

    # -------------------------------------------------------------------------
    # CHART 08: Net Dollar Retention & Rule of 40 Trajectory
    # -------------------------------------------------------------------------
    k_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "Q1 26A", "Q2 26A", "Q3 26A"]
    ndr = [115, 108, 120, 139, 146, 157, 165]
    r40 = [46, 45, 68, 107, 145, 155, 158]

    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    x = np.arange(len(k_lbls))
    ax.plot(x, ndr, color=NAVY, marker="o", lw=2.4, ms=6.5, label="Net Dollar Retention (NDR, %)")
    ax.plot(x, r40, color=ACCENT_TEAL, marker="s", lw=2.4, ms=6.5, label="Rule of 40 Score (YoY Rev Growth + Adj. Op. Margin, %)")
    ax.axhline(40, color=SLATE, ls="--", lw=1.2, label="Institutional SaaS Rule of 40 Benchmark (40%)")
    ax.axhline(120, color=LIGHT_BLUE, ls=":", lw=1.1, label="Best-in-Class SaaS NDR Benchmark (120%)")
    for i, (n, r) in enumerate(zip(ndr, r40)):
        ax.text(i, n + 4.5, f"{n}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(i, r - 9.5 if abs(n-r) < 18 else r + 4.5, f"{r}%", ha="center", fontsize=8.3, fontweight="bold", color=ACCENT_TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(k_lbls)
    ax.set_ylabel("Score / Rate (%)")
    ax.set_ylim(25, 185)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, fontsize=8.4)
    ax.set_title("Best-in-Class SaaS Unit Economics — NDR Reaches 165% & Rule of 40 Hits 158%", color=DARK_NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR Q4 2024–Q3 2026 Business Updates & 8-K Releases (Non-GAAP Rule of 40 basis)")
    save_chart(fig, "chart_08_ndr_and_rule_of_40.png")
    index_entries.append(("chart_08_ndr_and_rule_of_40.png", "Net Dollar Retention (NDR) & Rule of 40 Trajectory (FY2022A–Q3 2026A)"))

    # -------------------------------------------------------------------------
    # CHART 09: Margin Expansion Trajectory (GAAP vs Non-GAAP)
    # -------------------------------------------------------------------------
    gm = [v*100 for v in get_ann(ws_is, 10)]
    ebit_m = [v*100 for v in get_ann(ws_is, 16)]
    adj_m = [v*100 for v in get_ann(ws_is, 39)]
    fcf_m = [v*100 for v in get_ann(ws_cf, 32)]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(ANN_LBLS))
    ax.plot(x, gm, color=DARK_NAVY, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
    ax.plot(x, adj_m, color=ACCENT_TEAL, marker="^", lw=2.2, ls="--", label="Non-GAAP Adjusted Operating Margin (%)")
    ax.plot(x, ebit_m, color=MED_BLUE, marker="s", lw=2.4, label="GAAP Operating Margin (EBIT, SBC Expensed)")
    ax.plot(x, fcf_m, color=ACCENT_AMBER, marker="d", lw=2.0, ls="-.", label="GAAP Free Cash Flow Margin (%)")
    ax.axhline(0, color="#666666", lw=0.8)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for i in [0, 3, 4, 8]:
        ax.text(i, gm[i] + 2.5, f"{gm[i]:.1f}%", ha="center", fontsize=8.0, color=DARK_NAVY, fontweight="bold")
        ax.text(i, ebit_m[i] - 5.5 if i != 0 else ebit_m[i] - 6.5, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.0, color=MED_BLUE, fontweight="bold")
        ax.text(i, adj_m[i] + 2.5, f"{adj_m[i]:.1f}%", ha="center", fontsize=8.0, color=ACCENT_TEAL, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylabel("Margin (% of Revenue)")
    ax.set_ylim(-18, 96)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.grid(True, axis="y")
    ax.legend(loc="lower right", frameon=True, facecolor=BG_WHITE, ncol=2)
    ax.set_title("Profitability Inflection — GAAP vs. Non-GAAP Margin Expansion (FY2022A–FY2030E)", color=DARK_NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2024/FY2025 10-K, Q3 2026 10-Q/8-K, internal draft Base Case [ASSUMPTION]")
    save_chart(fig, "chart_09_margin_expansion.png")
    index_entries.append(("chart_09_margin_expansion.png", "GAAP Gross, GAAP Operating, Non-GAAP Adjusted Operating & FCF Margins (FY2022A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 10: Operating Expense Leverage (% of Revenue)
    # -------------------------------------------------------------------------
    sm_p = [ws_is.cell(11, c).value / ws_is.cell(6, c).value * 100 for c in ANN_COLS]
    rd_p = [ws_is.cell(12, c).value / ws_is.cell(6, c).value * 100 for c in ANN_COLS]
    ga_p = [ws_is.cell(13, c).value / ws_is.cell(6, c).value * 100 for c in ANN_COLS]

    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    x = np.arange(len(ANN_LBLS))
    ax.bar(x, sm_p, color=NAVY, width=0.56, label="Sales & Marketing (% Rev)", zorder=3)
    ax.bar(x, rd_p, bottom=sm_p, color=MED_BLUE, width=0.56, label="Research & Development (% Rev)", zorder=3)
    ax.bar(x, ga_p, bottom=np.array(sm_p)+np.array(rd_p), color=PALE_BLUE, width=0.56, label="General & Administrative (% Rev)", zorder=3)
    tot_opex = np.array(sm_p) + np.array(rd_p) + np.array(ga_p)
    for i, t in enumerate(tot_opex):
        ax.text(i, t + 1.8, f"{t:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=DARK_NAVY)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylabel("GAAP Operating Expenses (% of Revenue)")
    ax.set_ylim(0, 98)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.grid(True, axis="y")
    ax.legend(loc="upper right", frameon=True, facecolor=BG_WHITE)
    ax.set_title("Massive GAAP Operating Leverage — OpEx Compresses From 87.0% to 30.5% of Revenue", color=DARK_NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2024/FY2025 10-K, internal draft Base Case [ASSUMPTION]; SBC included in functional GAAP lines")
    save_chart(fig, "chart_10_opex_operating_leverage.png")
    index_entries.append(("chart_10_opex_operating_leverage.png", "GAAP Operating Expense Leverage by Line Item (% of Revenue, FY2022A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP vs Non-GAAP EBIT & Stock-Based Compensation Discipline
    # -------------------------------------------------------------------------
    ebit_v = [v/1000 for v in get_ann(ws_is, 15)]
    adj_v = [v/1000 for v in get_ann(ws_is, 38)]
    sbc_v = [v/1000 for v in get_ann(ws_is, 35)]
    sbc_p = [v*100 for v in get_ann(ws_is, 36)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(ANN_LBLS))
    w = 0.27
    ax1.bar(x - w, adj_v, width=w, color=PALE_BLUE, label="Non-GAAP Adj. Operating Income ($B)", zorder=3)
    ax1.bar(x, ebit_v, width=w, color=NAVY, label="GAAP Operating Income ($B, SBC Expensed)", zorder=3)
    ax1.bar(x + w, sbc_v, width=w, color=ACCENT_RED, label="Stock-Based Compensation ($B)", zorder=3)
    ax1.axhline(0, color="#666666", lw=0.8)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("USD Billions ($B)")
    ax1.set_ylim(-1.0, 18.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, sbc_p, color=ACCENT_AMBER, marker="o", lw=2.0, ms=5.5, label="SBC % of Revenue (RHS)", zorder=4)
    for i, sp in enumerate(sbc_p):
        ax2.text(i, sp + 1.2, f"{sp:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=ACCENT_AMBER)
    ax2.set_ylabel("SBC % of Revenue", color=ACCENT_AMBER)
    ax2.set_ylim(0, 36)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor=BG_WHITE, fontsize=8.3)
    ax1.set_title("GAAP vs. Non-GAAP Operating Income & Stock-Based Compensation Burden (FY2022A–FY2030E)", color=DARK_NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2024/FY2025 10-K, Q3 2026 10-Q/8-K, internal draft Base Case [ASSUMPTION]; SBC strictly expensed in DCF")
    save_chart(fig, "chart_11_gaap_vs_nongaap_sbc.png")
    index_entries.append(("chart_11_gaap_vs_nongaap_sbc.png", "GAAP vs. Non-GAAP Operating Income & Stock-Based Compensation ($B and % Rev)"))

    # -------------------------------------------------------------------------
    # CHART 12: NOL Exhaustion Cash Tax Rate Cliff & GAAP Diluted EPS
    # -------------------------------------------------------------------------
    eps_v = get_ann(ws_is, 30)[1:]  # FY23A..FY30E
    etr_v = [v*100 for v in get_ann(ws_is, 22)[1:]]
    lbls8 = ANN_LBLS[1:]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    x = np.arange(len(lbls8))
    bars = ax1.bar(x, eps_v, color=[NAVY]*3 + [MED_BLUE]*5, width=0.52, label="GAAP Diluted EPS ($)", zorder=3)
    for b, e in zip(bars, eps_v):
        ax1.text(b.get_x() + b.get_width()/2, e + 0.12, f"${e:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(lbls8)
    ax1.set_ylabel("GAAP Diluted EPS ($/share)", color=DARK_NAVY)
    ax1.set_ylim(0, 5.1)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, etr_v, color=ACCENT_RED, marker="s", lw=2.3, ms=6, label="Effective / Cash Tax Rate (%, RHS)", zorder=4)
    for i, t in enumerate(etr_v):
        ax2.text(i, t + 1.1, f"{t:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=ACCENT_RED)
    ax2.annotate("$9.0B U.S. Federal NOLs Exhausted:\nTax Rate Normalizes 1.6% → 24.0%", xy=(4, 22.0), xytext=(1.3, 25.5),
                 arrowprops=dict(arrowstyle="->", color=ACCENT_RED, lw=1.3), fontsize=8.3, fontweight="bold", color=ACCENT_RED,
                 bbox=dict(boxstyle="round,pad=0.3", fc="#FFF5F5", ec=ACCENT_RED, lw=0.8))
    ax2.set_ylabel("Effective Cash Tax Rate (%)", color=ACCENT_RED)
    ax2.set_ylim(0, 31)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor=BG_WHITE)
    ax1.set_title("Approaching NOL Tax Cliff (1.6% → 24.0%) & GAAP Diluted EPS Trajectory (FY2023A–FY2030E)", color=DARK_NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2025 10-K Note 11 ($9.0B US federal NOLs), Q3 2026 10-Q, internal draft Base Case [ASSUMPTION]")
    save_chart(fig, "chart_12_cash_tax_nol_cliff.png")
    index_entries.append(("chart_12_cash_tax_nol_cliff.png", "NOL Exhaustion Cash Tax Rate Cliff & GAAP Diluted EPS Trajectory (FY2023A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 13: GAAP FCF vs DCF UFCF & Balance Sheet Cash Fortress
    # -------------------------------------------------------------------------
    gfcf = [v/1000 for v in get_ann(ws_cf, 31)]
    cash_bal = [v/1000 for v in get_ann(ws_bs, 38)]
    dcf_ufcf = [None]*4 + [float(ws_dcf.cell(32, c).value)/1000 for c in range(3, 8)]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(ANN_LBLS))
    w = 0.35
    ax1.bar(x - w/2, gfcf, width=w, color=NAVY, label="GAAP Free Cash Flow (CFO - CapEx, $B)", zorder=3)
    ax1.bar(x[4:] + w/2, dcf_ufcf[4:], width=w, color=ACCENT_TEAL, label="DCF Unlevered FCF (SBC Expensed, Ex-Interest, $B)", zorder=3)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Annual Free Cash Flow ($ Billions)")
    ax1.set_ylim(0, 16.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, cash_bal, color=ACCENT_AMBER, marker="D", lw=2.2, ms=5.5, label="Balance Sheet Cash & Treasuries ($B, RHS)", zorder=4)
    for i in [0, 3, 4, 8]:
        ax2.text(i, cash_bal[i] + 2.2, f"${cash_bal[i]:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=ACCENT_AMBER)
    ax2.set_ylabel("Cash & Marketable Securities ($ Billions)", color=ACCENT_AMBER)
    ax2.set_ylim(0, 65)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor=BG_WHITE, fontsize=8.3)
    ax1.set_title("Cash Flow Generation (GAAP FCF vs. Economic DCF UFCF) & Net Cash Fortress ($B)", color=DARK_NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION]; buyback terminated Jan 2026")
    save_chart(fig, "chart_13_fcf_and_cash_fortress.png")
    index_entries.append(("chart_13_fcf_and_cash_fortress.png", "GAAP FCF vs. DCF Unlevered FCF & Balance Sheet Cash Accumulation (FY2022A–FY2030E)"))

    # -------------------------------------------------------------------------
    # CHART 14: TSM Diluted Shares Bridge & Class F Governance Disparity
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    cats = ["Basic\n(Oct 26)", "RSUs &\nP-RSUs", "Options\n(TSM)", "SARs\n(TSM)", "Total\nDiluted"]
    vals_sh = [2409.5, 35.6, 138.2, 4.0, 2587.3]
    bots = [0, 2409.5, 2445.1, 2583.3, 0]
    cols_sh = [NAVY, MED_BLUE, LIGHT_BLUE, ACCENT_TEAL, DARK_NAVY]
    bars1 = ax1.bar(cats, vals_sh, bottom=bots, color=cols_sh, width=0.58, zorder=3)
    ax1.set_ylim(2100, 2670)
    ax1.set_ylabel("Shares (Millions)")
    ax1.set_title("A. TSM Diluted Share Bridge (@ $172.17)", color=DARK_NAVY, fontsize=10.5, fontweight="bold")
    ax1.grid(True, axis="y")
    for b, v, bt in zip(bars1, vals_sh, bots):
        lbl = f"{v:,.1f}M" if bt == 0 else f"+{v:.1f}M"
        ax1.text(b.get_x() + b.get_width()/2, bt + v + 12, lbl, ha="center", fontsize=8.0, fontweight="bold", color=DARK_NAVY)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    groups = ["Founders\n(Thiel/Karp/Cohen)", "Public & Institutional\n(Class A + Other)"]
    econ_pct = [9.5, 90.5]
    vote_pct = [50.0, 50.0]
    xg = np.arange(len(groups))
    w = 0.34
    b_ec = ax2.bar(xg - w/2, econ_pct, width=w, color=LIGHT_BLUE, label="Economic Ownership (%)", zorder=3)
    b_vt = ax2.bar(xg + w/2, vote_pct, width=w, color=ACCENT_RED, label="Voting Power (%)", zorder=3)
    for b, v in zip(b_ec, econ_pct):
        ax2.text(b.get_x() + b.get_width()/2, v + 2.0, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
    for b, v in zip(b_vt, vote_pct):
        lbl = "49.999999%" if v == 50.0 and b == b_vt[0] else "50.0%"
        ax2.text(b.get_x() + b.get_width()/2, v + 2.0, lbl, ha="center", fontsize=8.0, fontweight="bold", color=ACCENT_RED)
    ax2.set_xticks(xg)
    ax2.set_xticklabels(groups)
    ax2.set_ylim(0, 108)
    ax2.set_ylabel("Percentage (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("B. Class F Super-Voting Governance Wedge", color=DARK_NAVY, fontsize=10.5, fontweight="bold")
    ax2.grid(True, axis="y")
    ax2.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, fontsize=8.2)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "PLTR Q3 2026 Form 10-Q (Cover & Note 9) and 2026 DEF 14A Proxy Statement (p. 55)")
    save_chart(fig, "chart_14_dilution_and_voting_control.png")
    index_entries.append(("chart_14_dilution_and_voting_control.png", "TSM Diluted Share Count Bridge & Class F Founder Super-Voting Disparity"))

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Scenario Comparison
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_rev30 = [18.16, 26.02, 39.81]
    sc_ebitda30 = [7.83, 13.92, 23.45]
    xs = np.arange(3)
    w = 0.35
    ax1.bar(xs - w/2, sc_rev30, width=w, color=NAVY, label="FY30E Revenue ($B)", zorder=3)
    ax1.bar(xs + w/2, sc_ebitda30, width=w, color=ACCENT_TEAL, label="FY30E GAAP EBITDA ($B)", zorder=3)
    for i, (r, e) in enumerate(zip(sc_rev30, sc_ebitda30)):
        ax1.text(i - w/2, r + 0.8, f"${r:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax1.text(i + w/2, e + 0.8, f"${e:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=ACCENT_TEAL)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_names)
    ax1.set_ylim(0, 46)
    ax1.set_ylabel("USD Billions ($B)")
    ax1.set_title("A. FY2030E Scale & Profitability", color=DARK_NAVY, fontsize=10.5, fontweight="bold")
    ax1.grid(True, axis="y")
    ax1.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, fontsize=8.2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    sc_blended = [59.63, 88.49, 133.72]
    sc_exitdcf = [47.93, 98.89, 192.38]
    ax2.bar(xs - w/2, sc_blended, width=w, color=MED_BLUE, label="Blended Valuation ($/sh)", zorder=3)
    ax2.bar(xs + w/2, sc_exitdcf, width=w, color=PALE_BLUE, label="DCF Exit Multiple ($/sh)", zorder=3)
    ax2.axhline(cur_px, color=ACCENT_RED, ls="--", lw=1.6, label=f"Current Price (${cur_px:.2f})", zorder=4)
    for i, (b, d) in enumerate(zip(sc_blended, sc_exitdcf)):
        ax2.text(i - w/2, b + 3.5, f"${b:.0f}", ha="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
        ax2.text(i + w/2, d + 3.5, f"${d:.0f}", ha="center", fontsize=8.2, fontweight="bold", color=SLATE)
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sc_names)
    ax2.set_ylim(0, 220)
    ax2.set_ylabel("Implied Share Price ($)")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("B. Scenario Implied Share Prices vs. $172.17", color=DARK_NAVY, fontsize=10.5, fontweight="bold")
    ax2.grid(True, axis="y")
    ax2.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, fontsize=8.0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "PLTR_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]")
    save_chart(fig, "chart_15_scenario_comparison.png")
    index_entries.append(("chart_15_scenario_comparison.png", "Bear / Base / Bull Scenario FY2030E Financials & Implied Share Prices"))

    # -------------------------------------------------------------------------
    # CHART 16: Peer Benchmarking — EV / NTM Revenue Multiples
    # -------------------------------------------------------------------------
    peers_list = []
    for r in range(6, 15):
        peers_list.append((ws_comp.cell(r, 2).value, float(ws_comp.cell(r, 13).value), float(ws_comp.cell(r, 9).value)*100, float(ws_comp.cell(r, 12).value)*100))
    pltr_ev_ntm = float(ws_comp.cell(22, 13).value)
    pltr_gr = float(ws_comp.cell(22, 9).value) * 100
    pltr_fcfm = float(ws_comp.cell(22, 12).value) * 100
    all_c = peers_list + [("PLTR", pltr_ev_ntm, pltr_gr, pltr_fcfm)]
    all_c.sort(key=lambda t: t[1], reverse=True)

    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    tks = [t[0] for t in all_c]
    mults = [t[1] for t in all_c]
    bar_cols = [ACCENT_RED if t == "PLTR" else NAVY for t in tks]
    bars = ax.bar(tks, mults, color=bar_cols, width=0.58, zorder=3)
    p_med = float(ws_comp.cell(18, 13).value)
    p_75 = float(ws_comp.cell(17, 13).value)
    ax.axhline(p_med, color=SLATE, ls="--", lw=1.3, label=f"Peer Median ({p_med:.1f}x)", zorder=4)
    ax.axhline(p_75, color=ACCENT_AMBER, ls=":", lw=1.4, label=f"Peer 75th Percentile ({p_75:.1f}x)", zorder=4)
    ax.axhline(22.0, color=ACCENT_TEAL, ls="-.", lw=1.3, label="Target Applied Multiple (22.0x)", zorder=4)
    for b, m, tk in zip(bars, mults, tks):
        ax.text(b.get_x() + b.get_width()/2, m + 0.7, f"{m:.1f}x", ha="center", fontsize=8.5, fontweight="bold",
                color=ACCENT_RED if tk == "PLTR" else DARK_NAVY)
    ax.set_ylabel("EV / NTM Revenue (x)")
    ax.set_ylim(0, 40)
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
    ax.grid(True, axis="y")
    ax.legend(loc="upper right", frameon=True, facecolor=BG_WHITE)
    ax.set_title("Trading Comparables — PLTR (34.4x) Trades at 3.4x Peer Median EV / NTM Revenue", color=DARK_NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Yahoo Finance market & consensus FY+1 estimates as of 2026-11-27; PLTR linked to Base Case FY27E Rev")
    save_chart(fig, "chart_16_comps_ev_ntm_rev.png")
    index_entries.append(("chart_16_comps_ev_ntm_rev.png", "Enterprise Software & AI Peer Group EV / NTM Revenue Comparison"))

    # -------------------------------------------------------------------------
    # CHART 17: Growth + FCF Margin (Rule of 40) vs EV / NTM Revenue Scatter
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    # Exclude ORCL (-63.9% FCF margin due to massive AI DC CapEx) from regression fit so line isn't skewed, still plot peers cleanly
    px_x = [t[2] + t[3] for t in peers_list if t[0] != "ORCL"]
    px_y = [t[1] for t in peers_list if t[0] != "ORCL"]
    px_lbl = [t[0] for t in peers_list if t[0] != "ORCL"]
    ax.scatter(px_x, px_y, color=NAVY, s=75, zorder=4, label="Enterprise AI & Software Peers")
    for x0, y0, l0 in zip(px_x, px_y, px_lbl):
        ax.annotate(l0, (x0, y0), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK_NAVY)

    # Fit peer trendline
    m_slope, b_int = np.polyfit(px_x, px_y, 1)
    # Also plot PLTR at FY27E Rule of 40 (48.0% FY27E rev growth + 57.7% FY27E GAAP FCF margin = 105.7%!)
    pltr_r40_fy27 = 48.0 + 57.7
    x_line = np.linspace(15, 115, 100)
    ax.plot(x_line, m_slope * x_line + b_int, color=SLATE, ls="--", lw=1.3, label="Peer Group Linear Fit (Excl. ORCL)")
    ax.scatter([pltr_r40_fy27], [pltr_ev_ntm], color=ACCENT_RED, s=130, marker="*", zorder=5, label=f"PLTR Current (34.4x @ {pltr_r40_fy27:.0f}% FY27E R40)")
    ax.scatter([pltr_r40_fy27], [22.0], color=ACCENT_TEAL, s=90, marker="D", zorder=5, label="PLTR Target Multiple (22.0x)")
    ax.annotate("PLTR Current\n(34.4x)", (pltr_r40_fy27, pltr_ev_ntm), xytext=(-68, -6), textcoords="offset points", fontsize=8.5, fontweight="bold", color=ACCENT_RED)
    ax.annotate("PLTR Target\n(22.0x)", (pltr_r40_fy27, 22.0), xytext=(-66, -6), textcoords="offset points", fontsize=8.3, fontweight="bold", color=ACCENT_TEAL)
    ax.set_xlabel("Rule of 40 Metric (YoY Revenue Growth % + LTM/FY27E FCF Margin %)")
    ax.set_ylabel("EV / NTM Revenue (x)")
    ax.set_xlim(15, 120)
    ax.set_ylim(0, 40)
    ax.grid(True)
    ax.legend(loc="upper left", frameon=True, facecolor=BG_WHITE, fontsize=8.3)
    ax.set_title("Valuation vs. Efficiency — EV / NTM Revenue vs. Rule of 40 Score", color=DARK_NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Yahoo Finance (2026-11-27 close); PLTR plotted at FY27E forward Rule of 40 (48% rev growth + 58% GAAP FCF margin)")
    save_chart(fig, "chart_17_comps_rule40_scatter.png")
    index_entries.append(("chart_17_comps_rule40_scatter.png", "EV / NTM Revenue vs. Rule of 40 Regression Scatter (PLTR vs. Software Peers)"))

    # -------------------------------------------------------------------------
    # CHART 18 (chart_27): DCF Enterprise-to-Equity Value Waterfall (Exit Multiple Base)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["G42"].value) / 1000.0   # 24.14B
    pv_tv = float(ws_dcf["G44"].value) / 1000.0     # 221.28B
    ev_em = float(ws_dcf["G45"].value) / 1000.0     # 245.42B
    net_cash = (float(ws_dcf["C50"].value) + float(ws_dcf["C49"].value)) / 1000.0  # +10.44B
    eq_em = float(ws_dcf["G51"].value) / 1000.0     # 255.87B
    mkt_cap_b = float(ws_dcf["C12"].value) / 1000.0 # 445.46B

    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    w_lbls = ["PV Explicit\nUFCFs (FY26-30E)", "PV Terminal\nValue (28x, t=5)", "Implied EV\n(Exit Mult.)", "Net Cash\nLess NCI", "Implied Equity\nValue ($98.89)", "Current Diluted\nMkt Cap ($172.17)"]
    w_vals = [pv_ufcf, pv_tv, ev_em, net_cash, eq_em, mkt_cap_b]
    w_bots = [0, pv_ufcf, 0, ev_em, 0, 0]
    w_cols = [MED_BLUE, LIGHT_BLUE, NAVY, ACCENT_TEAL, DARK_NAVY, ACCENT_RED]
    bars = ax.bar(w_lbls, w_vals, bottom=w_bots, color=w_cols, width=0.55, zorder=3)
    for b, v, bt in zip(bars, w_vals, w_bots):
        lbl = f"+${v:.1f}B" if bt > 0 else f"${v:.1f}B"
        ax.text(b.get_x() + b.get_width()/2, bt + v + 8, lbl, ha="center", fontsize=8.5, fontweight="bold",
                color=ACCENT_RED if v == mkt_cap_b else DARK_NAVY)
    ax.set_ylabel("USD Billions ($B)")
    ax.set_ylim(0, 505)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.grid(True, axis="y")
    ax.set_title("Base Case DCF Exit-Multiple Bridge ($255.9B Equity Value) vs. Market Cap ($445.5B)", color=DARK_NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR_Financial_Model_2026-11-30.xlsx (DCF Tab, WACC 11.99%, 28.0x FY30E GAAP EBITDA, EOY t=5.0)")
    save_chart(fig, "chart_27_dcf_ev_bridge.png")
    index_entries.append(("chart_27_dcf_ev_bridge.png", "DCF Enterprise-to-Equity Value Waterfall Bridge vs. Current Market Cap"))

    # -------------------------------------------------------------------------
    # CHART 19 (CORE PRIORITY chart_28): 2-Way DCF Sensitivity Heatmaps (PGR & Exit Mult)
    # -------------------------------------------------------------------------
    wacc_axis = [f"{float(ws_dcf.cell(r, 1).value)*100:.2f}%" for r in range(58, 63)]
    g_axis = [f"{float(ws_dcf.cell(57, c).value)*100:.2f}%" for c in range(2, 7)]
    m_axis = [f"{float(ws_dcf.cell(66, c).value):.1f}x" for c in range(2, 7)]
    mat_pgr = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(58, 63)])
    mat_em = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(67, 72)])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    sns.heatmap(mat_pgr, annot=True, fmt=".2f", cmap="Blues", xticklabels=g_axis, yticklabels=wacc_axis,
                cbar=False, linewidths=0.8, linecolor="white", annot_kws={"size": 9.0, "weight": "bold"}, ax=ax1)
    ax1.set_title("A. DCF Perpetuity Growth ($/sh)\nWACC vs. Terminal Growth (g)", color=DARK_NAVY, fontsize=10.5, fontweight="bold", pad=8)
    ax1.set_xlabel("Terminal Growth Rate (g)")
    ax1.set_ylabel("WACC (%)")
    # Highlight center cell (2,2)
    ax1.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=ACCENT_RED, lw=2.5))

    sns.heatmap(mat_em, annot=True, fmt=".2f", cmap="Blues", xticklabels=m_axis, yticklabels=wacc_axis,
                cbar=False, linewidths=0.8, linecolor="white", annot_kws={"size": 9.0, "weight": "bold"}, ax=ax2)
    ax2.set_title("B. DCF Exit Multiple ($/sh)\nWACC vs. FY30E GAAP EBITDA Multiple", color=DARK_NAVY, fontsize=10.5, fontweight="bold", pad=8)
    ax2.set_xlabel("Exit EV / FY30E GAAP EBITDA")
    ax2.set_ylabel("")
    ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=ACCENT_RED, lw=2.5))

    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "PLTR_Financial_Model_2026-11-30.xlsx (DCF Tab live SUMPRODUCT sensitivity tables; red box = Base Case)")
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "[CORE PRIORITY] 2-Way DCF Sensitivity Heatmaps (WACC x Terminal g & WACC x Exit Multiple)"))

    # -------------------------------------------------------------------------
    # CHART 20 (CORE PRIORITY chart_32): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [
        ("DCF — Perpetuity Growth\n(WACC 11.99%, g 3.0%, 25% Wt)", float(ws_val["B16"].value), float(ws_val["C16"].value), float(ws_val["D16"].value), NAVY),
        ("DCF — Exit Multiple\n(25x–31x FY30E EBITDA, 35% Wt)", float(ws_val["B17"].value), float(ws_val["C17"].value), float(ws_val["D17"].value), MED_BLUE),
        ("Trading Comps — EV/NTM Rev\n(18x–26x FY27E Rev, 25% Wt)", float(ws_val["B18"].value), float(ws_val["C18"].value), float(ws_val["D18"].value), ACCENT_TEAL),
        ("Trading Comps — EV/NTM EBITDA\n(34x–50x FY27E EBITDA, 15% Wt)", float(ws_val["B19"].value), float(ws_val["C19"].value), float(ws_val["D19"].value), LIGHT_BLUE),
        ("Blended 12M Target Range\n(100% Weighted Base = $88.49)", float(ws_val["B21"].value), float(ws_val["C21"].value), float(ws_val["D21"].value), DARK_NAVY),
        ("52-Week Trading Range\n(Market Reference, 0% Wt)", float(ws_val["B20"].value), float(ws_val["C20"].value), float(ws_val["D20"].value), LIGHT_GREY),
    ]
    ff_rows = ff_rows[::-1]  # bottom-to-top so DCF PGR is at top

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y_pos = np.arange(len(ff_rows))
    for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, edgecolor=DARK_NAVY, linewidth=0.8, alpha=0.9, zorder=3)
        ax.scatter([mid], [i], color="white", edgecolor=DARK_NAVY, s=42, zorder=5)
        ax.text(lo - 3.0, i, f"${lo:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
        ax.text(hi + 3.0, i, f"${hi:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)

    ax.axvline(cur_px, color=ACCENT_RED, ls="--", lw=2.0, zorder=6, label=f"Current Share Price: ${cur_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color=ACCENT_AMBER, ls="-", lw=2.2, zorder=6, label=f"12M Price Target: ${tgt_px:.2f} (-48.9%, SELL)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.8)
    ax.set_xlabel("Implied Share Price (USD)")
    ax.set_xlim(15, 238)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="x", zorder=0)
    ax.legend(loc="lower right", frameon=True, facecolor=BG_WHITE, fontsize=8.8)
    ax.set_title("Palantir Technologies (PLTR) — Valuation Football Field ($/Share)", color=DARK_NAVY, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "PLTR_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab); Yahoo Finance 52-week range ($106.37–$212.94)")
    save_chart(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "[CORE PRIORITY] Valuation Football Field Summary ($/Share)"))

    # Write chart_index.txt
    idx_lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "PALANTIR TECHNOLOGIES INC. (NASDAQ: PLTR) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Charts Generated: {len(index_entries)}",
        "=" * 88,
        "",
    ]
    for i, (fname, desc) in enumerate(index_entries, start=1):
        idx_lines.append(f"Figure {i:2d} | {fname:46s} | {desc}")
    idx_lines += [
        "",
        "Omitted / Not Disclosed in Primary Filings (Zero Fabrication Policy):",
        "- Cohort-level customer retention curves by vintage year (PLTR discloses aggregate NDR only).",
        "- Precedent M&A Transaction scatter (0% valuation weight; Class F shares block hostile takeovers).",
        "- Debt maturity schedule (PLTR carries $0 financial debt; $500M revolving credit facility undrawn).",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"Generated {len(index_entries)} charts at 300 DPI and chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
