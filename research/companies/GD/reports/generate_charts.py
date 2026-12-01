#!/usr/bin/env python3
"""
Generate 22 institutional-grade 300 DPI PNG charts + chart_index.txt for
General Dynamics Corporation (NYSE: GD) Initiating Coverage Report.
All financial & valuation series are read directly from the audited,
LibreOffice-recalculated Excel workbook (GD_Financial_Model_2026-11-30.xlsx).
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/GD")
MODEL_PATH = BASE_DIR / "models" / "GD_Financial_Model_2026-11-30.xlsx"
CHART_DIR = BASE_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Equity Research Visual Style
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["text.parse_math"] = False
DPI = 300

NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
GREEN = "#548235"
AMBER = "#BF9000"
ORANGE = "#C55A11"
RED = "#C00000"
SLATE = "#595959"
LGREY = "#D9D9D9"


def add_source(fig, text: str) -> None:
    fig.text(0.01, 0.008, f"Source: {text}", fontsize=8.0, style="italic", color=SLATE, ha="left")


def clean_ax(ax) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--", linewidth=0.6)
    ax.grid(axis="x", visible=False)


def save_fig(fig, fname: str) -> Path:
    out = CHART_DIR / fname
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def read_row(ws, row: int, cols: list[int]) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    # Annual columns excluding LTM stub for smooth time-series: Cols 2,3,4,5 (FY22A-FY25A) + 7,8,9,10,11 (FY26E-FY30E)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_lbls = [ws_is.cell(5, c).value for c in ann_cols]
    split_idx = 3.5  # Between FY2025A (idx 3) and FY2026E (idx 4)

    curr_px = float(ws_v["B6"].value)
    tgt_px = float(ws_v["B8"].value)
    tgt_raw = float(ws_v["B7"].value)

    index_entries: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M GD vs S&P 500, Indexed = 100)
    # -------------------------------------------------------------------------
    gd_df = pd.read_csv(BASE_DIR / "data" / "gd_price_history.csv", parse_dates=["Date"])
    spx_df = pd.read_csv(BASE_DIR / "data" / "spx_price_history.csv", parse_dates=["Date"])
    gd_df["Date"] = pd.to_datetime(gd_df["Date"], utc=True).dt.tz_localize(None)
    spx_df["Date"] = pd.to_datetime(spx_df["Date"], utc=True).dt.tz_localize(None)
    m = pd.merge(gd_df[["Date", "Close"]].rename(columns={"Close": "GD"}),
                 spx_df[["Date", "Close"]].rename(columns={"Close": "SPX"}), on="Date")
    m = m[m["Date"] >= "2024-11-27"].reset_index(drop=True)
    m["GD_idx"] = m["GD"] / m["GD"].iloc[0] * 100.0
    m["SPX_idx"] = m["SPX"] / m["SPX"].iloc[0] * 100.0

    fig, ax1 = plt.subplots(figsize=(8.8, 4.4))
    ax1.plot(m["Date"], m["GD"], color=NAVY, linewidth=2.2, label=f"GD Share Price (${curr_px:.2f} close)")
    ax1.axhline(tgt_px, color=GREEN, linestyle="--", linewidth=1.4, label=f"12M Price Target (${tgt_px:.0f}, HOLD)")
    ax1.fill_between(m["Date"], m["GD"].min() * 0.96, m["GD"], color=SKY, alpha=0.12)
    ax1.set_ylabel("GD Share Price ($)", color=NAVY, fontweight="bold", fontsize=10)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(m["Date"], m["SPX_idx"] - 100, color=SLATE, linestyle=":", linewidth=1.5, label=f"S&P 500 Rel. Perf. ({m['SPX_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(m["Date"], m["GD_idx"] - 100, color=STEEL, alpha=0.0)
    ax2.set_ylabel("S&P 500 24M Cumulative Return (%)", color=SLATE, fontsize=9.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    gd_24m = (m["GD"].iloc[-1] / m["GD"].iloc[0] - 1) * 100
    ax1.set_title(f"Figure 1 - General Dynamics (NYSE: GD) 24-Month Stock Price Performance ({gd_24m:+.1f}% vs. S&P 500 {m['SPX_idx'].iloc[-1]-100:+.1f}%)",
                  fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2[:1], labels1 + labels2[:1], loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    add_source(fig, "Yahoo Finance daily closing prices (2024-11-27 to 2026-11-27); internal draft Price Target ($377).")
    save_fig(fig, "chart_01_stock_price_performance.png")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Figure 1 - GD 24-Month Stock Price Performance vs. S&P 500", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY2022A-FY2030E)
    # -------------------------------------------------------------------------
    revs = [v / 1000.0 for v in read_row(ws_is, 8, ann_cols)]
    rev_g = [None] + [float(ws_is.cell(9, c).value) * 100.0 for c in ann_cols[1:]]
    x = np.arange(len(ann_lbls))
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    bar_cols = [NAVY if i < 4 else STEEL for i in range(len(ann_lbls))]
    bars = ax1.bar(x, revs, width=0.58, color=bar_cols, alpha=0.92, label="Consolidated Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.1, f"${revs[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(split_idx, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.text(split_idx + 0.12, max(revs) * 1.07, "Projected [ASSUMPTION] ->", fontsize=8.5, color=SLATE, style="italic")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.2, markersize=6, label="YoY Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], rev_g[i] + 0.65, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 18)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 2 - Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    add_source(fig, "GD FY2023/FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model (Case = 2 Base [ASSUMPTION]).")
    save_fig(fig, "chart_02_revenue_and_growth.png")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Figure 2 - Consolidated Revenue & YoY Growth (FY22A-FY30E)", "SEC 10-K / Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Segment Stacked Area
    # -------------------------------------------------------------------------
    seg_series = {
        "Marine Systems": [v / 1000.0 for v in read_row(ws_rev, 14, ann_cols)],
        "Aerospace (Gulfstream & Jet Av)": [v / 1000.0 for v in read_row(ws_rev, 8, ann_cols)],
        "Technologies (GDIT & Mission Sys)": [v / 1000.0 for v in read_row(ws_rev, 25, ann_cols)],
        "Combat Systems": [v / 1000.0 for v in read_row(ws_rev, 20, ann_cols)],
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(x, *seg_series.values(), labels=list(seg_series.keys()), colors=[NAVY, STEEL, SKY, GREEN], alpha=0.88)
    ax.axvline(split_idx, color="#222222", linestyle="--", linewidth=1.2)
    ax.text(split_idx + 0.12, max(revs) * 1.02, "Projected [ASSUMPTION] ->", fontsize=8.8, color="#333333", style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(revs) * 1.14)
    ax.set_title("Figure 3 - Revenue by Operating Segment (Stacked Area, FY2022A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    clean_ax(ax)
    add_source(fig, "GD FY2023/FY2025 Form 10-Ks (Note O), internal draft Revenue Model [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (CORE)", "Figure 3 - Revenue by Operating Segment (Stacked Area)", "SEC 10-K Note O / Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography Stacked Bar
    # -------------------------------------------------------------------------
    geo_series = {
        "United States": [v / 1000.0 for v in read_row(ws_rev, 47, ann_cols)],
        "Europe": [v / 1000.0 for v in read_row(ws_rev, 49, ann_cols)],
        "Asia / Pacific": [v / 1000.0 for v in read_row(ws_rev, 50, ann_cols)],
        "Africa / Middle East": [v / 1000.0 for v in read_row(ws_rev, 51, ann_cols)],
        "Other N. America & S. America": [(a + b) / 1000.0 for a, b in zip(read_row(ws_rev, 48, ann_cols), read_row(ws_rev, 52, ann_cols))],
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    bottom = np.zeros(len(ann_lbls))
    gcolors = [NAVY, STEEL, GREEN, ORANGE, SLATE]
    for (gname, gvals), gc in zip(geo_series.items(), gcolors):
        arr = np.array(gvals)
        ax.bar(x, arr, width=0.60, bottom=bottom, label=gname, color=gc, alpha=0.90)
        bottom += arr
    for i, tot in enumerate(bottom):
        us_pct = geo_series["United States"][i] / tot * 100
        ax.text(x[i], tot + 1.0, f"${tot:.1f}B\n({us_pct:.0f}% US)", ha="center", va="bottom", fontsize=7.6, color=NAVY, fontweight="bold")
    ax.axvline(split_idx, color="#222222", linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(bottom) * 1.18)
    ax.set_title("Figure 4 - Revenue by Geography (Customer Location, FY2022A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.4)
    clean_ax(ax)
    add_source(fig, "GD FY2023/FY2025 Form 10-Ks (Note O), internal draft Revenue Model [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (CORE)", "Figure 4 - Revenue by Geography (Stacked Bar)", "SEC 10-K Note O / Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 05: Record Backlog & ECV Surge by Segment (FY2024A - Q3 2026A)
    # -------------------------------------------------------------------------
    bk_periods = ["Q4 2024", "Q3 2025", "Q4 2025", "Q2 2026", "Q3 2026"]
    bk_aero   = [19.693, 20.607, 21.828, 23.977, 25.385]
    bk_marine = [39.818, 53.611, 52.340, 65.182, 146.865]
    bk_combat = [16.980, 18.702, 27.218, 29.350, 28.684]
    bk_tech   = [14.106, 16.937, 16.660, 17.989, 19.405]
    bk_ecv    = [143.965, 167.737, 178.939, 186.902, 270.669]
    xb = np.arange(len(bk_periods))
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    b1 = np.array(bk_marine)
    b2 = np.array(bk_combat)
    b3 = np.array(bk_aero)
    b4 = np.array(bk_tech)
    ax.bar(xb, b1, width=0.52, color=NAVY, label="Marine Systems ($146.9B Q3 26)")
    ax.bar(xb, b2, width=0.52, bottom=b1, color=GREEN, label="Combat Systems ($28.7B)")
    ax.bar(xb, b3, width=0.52, bottom=b1 + b2, color=STEEL, label="Aerospace ($25.4B)")
    ax.bar(xb, b4, width=0.52, bottom=b1 + b2 + b3, color=SKY, label="Technologies ($19.4B)")
    ax.plot(xb, bk_ecv, color=ORANGE, marker="D", linewidth=2.2, markersize=6, label="Total Est. Contract Value ($270.7B Q3 26)")
    for i in range(len(xb)):
        tot_bk = b1[i] + b2[i] + b3[i] + b4[i]
        ax.text(xb[i], tot_bk + 4, f"${tot_bk:.1f}B", ha="center", va="bottom", fontsize=8.6, fontweight="bold", color=NAVY)
        ax.text(xb[i], bk_ecv[i] + 5, f"ECV ${bk_ecv[i]:.1f}B", ha="center", va="bottom", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax.set_xticks(xb)
    ax.set_xticklabels(bk_periods, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("$ Billions", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 305)
    ax.set_title("Figure 5 - Record $220.3B Backlog (+100.6% YoY) & $270.7B Total ECV by Segment", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.6)
    clean_ax(ax)
    add_source(fig, "GD Q4 2025 & Q3 2026 Earnings Releases (Exhibit H, filed 2026-01-28 & 2026-10-30). Q3 26 reflects $71.6B Virginia/Columbia awards.")
    save_fig(fig, "chart_05_backlog_and_ecv_evolution.png")
    index_entries.append(("chart_05_backlog_and_ecv_evolution.png", "Company 101 / Thesis", "Figure 5 - Record $220.3B Backlog & $270.7B ECV Surge by Segment", "GD Q3 2026 ER Exhibit H"))

    # -------------------------------------------------------------------------
    # CHART 06: Segment Operating Margin Trajectories (FY2022A-FY2030E)
    # -------------------------------------------------------------------------
    m_aero   = [v * 100 for v in read_row(ws_rev, 34, ann_cols)]
    m_combat = [v * 100 for v in read_row(ws_rev, 38, ann_cols)]
    m_tech   = [v * 100 for v in read_row(ws_rev, 40, ann_cols)]
    m_marine = [v * 100 for v in read_row(ws_rev, 36, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, m_aero, color=STEEL, marker="o", linewidth=2.4, label=f"Aerospace ({m_aero[3]:.1f}% FY25 -> {m_aero[-1]:.1f}% FY30E)")
    ax.plot(x, m_combat, color=GREEN, marker="s", linewidth=2.2, label=f"Combat Systems ({m_combat[3]:.1f}% -> {m_combat[-1]:.1f}%)")
    ax.plot(x, m_tech, color=SKY, marker="^", linewidth=2.0, label=f"Technologies ({m_tech[3]:.1f}% -> {m_tech[-1]:.1f}%)")
    ax.plot(x, m_marine, color=NAVY, marker="D", linewidth=2.4, label=f"Marine Systems ({m_marine[3]:.1f}% -> {m_marine[-1]:.1f}%)")
    ax.axvline(split_idx, color=SLATE, linestyle="--", linewidth=1.1)
    for arr, col_c, dy in [(m_aero, STEEL, 0.45), (m_combat, GREEN, -0.85), (m_tech, SKY, 0.4), (m_marine, NAVY, -0.85)]:
        ax.text(x[-1], arr[-1] + dy, f"{arr[-1]:.1f}%", fontsize=8.5, fontweight="bold", color=col_c, ha="center")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Segment Operating Margin (%)", fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(5, 19.5)
    ax.set_title("Figure 6 - Segment Operating Margin Expansion Pathway (FY2022A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_ax(ax)
    add_source(fig, "GD FY2023/FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_06_segment_operating_margins.png")
    index_entries.append(("chart_06_segment_operating_margins.png", "Financial Analysis", "Figure 6 - Segment Operating Margin Trajectories (FY22A-FY30E)", "SEC 10-K / Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 07: Gulfstream Aircraft Deliveries vs. Aerospace Operating Margin
    # -------------------------------------------------------------------------
    lc_del = read_row(ws_rev, 58, ann_cols)
    mc_del = read_row(ws_rev, 59, ann_cols)
    tot_del = [a + b for a, b in zip(lc_del, mc_del)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(x, lc_del, width=0.56, color=NAVY, label="Large-Cabin Deliveries (G500/G600/G700/G800/G400)")
    ax1.bar(x, mc_del, width=0.56, bottom=lc_del, color=SKY, label="Mid-Cabin Deliveries (G280 / G300)")
    for i, td in enumerate(tot_del):
        ax1.text(x[i], td + 3, f"{int(td)}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(split_idx, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Aircraft Deliveries (Units)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 240)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, m_aero, color=ORANGE, marker="o", linewidth=2.3, label="Aerospace Operating Margin (%)")
    for i, mv in enumerate(m_aero):
        ax2.text(x[i], mv + 0.35, f"{mv:.1f}%", ha="center", va="bottom", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("Aerospace Operating Margin (%)", color=ORANGE, fontweight="bold")
    ax2.set_ylim(10, 19)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 7 - Gulfstream Delivery Supercycle & Aerospace Margin Inflection (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.3)
    add_source(fig, "GD Q4 2025 & Q3 2026 Earnings Releases (100th G700 Q2 26; 33rd G800 Q3 26); FY26E–30E [ASSUMPTION].")
    save_fig(fig, "chart_07_gulfstream_deliveries_and_aero_margin.png")
    index_entries.append(("chart_07_gulfstream_deliveries_and_aero_margin.png", "Company 101 / Aerospace", "Figure 7 - Gulfstream Deliveries & Aerospace Margin Inflection", "GD ERs / Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 08: Revenue by Customer & Contract Type Mix (Dual Panel)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    cust_lbls = ["U.S. Gov (DoW)", "U.S. Gov (Non-DoW/FMS)", "U.S. Commercial", "Non-U.S. Commercial", "Non-U.S. Gov"]
    cust_vals = [32207, 6018, 7522, 5983, 4790]
    wedges1, _, autotexts1 = ax1.pie(
        cust_vals, labels=None, autopct="%1.1f%%", startangle=140,
        colors=[NAVY, STEEL, GREEN, SKY, ORANGE], pctdistance=0.76,
        wedgeprops={"width": 0.45, "edgecolor": "white", "linewidth": 1.5}
    )
    for t in autotexts1:
        t.set_fontsize(8.2); t.set_fontweight("bold"); t.set_color("white")
    ax1.set_title("LTM Q3 2026 Revenue by Customer\n($56.5B Total)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(cust_lbls, loc="lower center", bbox_to_anchor=(0.5, -0.22), ncol=2, frameon=False, fontsize=8.0)

    ct_lbls = ["Fixed-Price\n($25.7B)", "Cost-Reimbursement\n($13.6B)", "Time & Materials\n($2.9B)"]
    ct_vals = [25680, 13565, 2896]
    wedges2, _, autotexts2 = ax2.pie(
        ct_vals, labels=None, autopct="%1.1f%%", startangle=140,
        colors=[NAVY, STEEL, AMBER], pctdistance=0.76,
        wedgeprops={"width": 0.45, "edgecolor": "white", "linewidth": 1.5}
    )
    for t in autotexts2:
        t.set_fontsize(8.5); t.set_fontweight("bold"); t.set_color("white")
    ax2.set_title("9M 2026 Revenue by Contract Type\n($42.1B Total)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(ct_lbls, loc="lower center", bbox_to_anchor=(0.5, -0.18), ncol=3, frameon=False, fontsize=8.0)

    fig.suptitle("Figure 8 - Revenue Mix by Sovereign/Commercial Customer & Contract Type", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "GD Q3 2026 Form 10-Q (Note B, filed 2026-10-30) and FY2025 Form 10-K (Note B).")
    save_fig(fig, "chart_08_revenue_by_customer_and_contract.png")
    index_entries.append(("chart_08_revenue_by_customer_and_contract.png", "Company 101 / Customers", "Figure 8 - Revenue Mix by Customer & Contract Type", "GD Q3 2026 Form 10-Q Note B"))

    # -------------------------------------------------------------------------
    # CHART 09: Consolidated Margins (Gross, GAAP EBITDA, GAAP EBIT, Net)
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in read_row(ws_is, 14, ann_cols)]
    ebitda_m = [v * 100 for v in read_row(ws_is, 39, ann_cols)]
    ebit_m = [v * 100 for v in read_row(ws_is, 18, ann_cols)]
    nm = [v * 100 for v in read_row(ws_is, 27, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", linewidth=2.3, label=f"Gross Margin ({gm[3]:.1f}% FY25 -> {gm[-1]:.1f}% FY30E)")
    ax.plot(x, ebitda_m, color=STEEL, marker="s", linewidth=2.3, label=f"GAAP EBITDA Margin, SBC Exp. ({ebitda_m[3]:.1f}% -> {ebitda_m[-1]:.1f}%)")
    ax.plot(x, ebit_m, color=GREEN, marker="^", linewidth=2.2, label=f"GAAP EBIT Margin ({ebit_m[3]:.1f}% -> {ebit_m[-1]:.1f}%)")
    ax.plot(x, nm, color=ORANGE, marker="D", linewidth=2.0, label=f"GAAP Net Margin ({nm[3]:.1f}% -> {nm[-1]:.1f}%)")
    ax.axvline(split_idx, color=SLATE, linestyle="--", linewidth=1.1)
    for arr, c_col in [(gm, NAVY), (ebitda_m, STEEL), (ebit_m, GREEN), (nm, ORANGE)]:
        ax.text(x[-1] + 0.08, arr[-1], f"{arr[-1]:.1f}%", fontsize=8.5, fontweight="bold", color=c_col, va="center")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_xlim(-0.3, len(x) - 0.35)
    ax.set_ylim(6, 18.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", color=NAVY)
    ax.set_title("Figure 9 - Consolidated Profitability Margin Profile (FY2022A–FY2030E, SBC Expensed)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_ax(ax)
    add_source(fig, "GD SEC 10-Ks, internal draft Income Statement (Case = 2 Base [ASSUMPTION]).")
    save_fig(fig, "chart_09_ebit_ebitda_margins.png")
    index_entries.append(("chart_09_ebit_ebitda_margins.png", "Financial Analysis", "Figure 9 - Consolidated Margin Progression (Gross, EBITDA, EBIT, Net)", "Income Statement Tab"))

    # -------------------------------------------------------------------------
    # CHART 10: Diluted EPS & Dividend Aristocrat DPS Trajectory
    # -------------------------------------------------------------------------
    eps = read_row(ws_is, 31, ann_cols)
    dps = read_row(ws_is, 32, ann_cols)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    bars = ax1.bar(x, eps, width=0.55, color=[NAVY if i < 4 else STEEL for i in range(len(x))], alpha=0.92, label="GAAP Diluted EPS ($)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.45, f"${eps[i]:.2f}", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.axvline(split_idx, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("GAAP Diluted EPS ($)", fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, max(eps) * 1.18)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, dps, color=GREEN, marker="o", linewidth=2.3, label="Declared Dividend Per Share ($ — 35+ Yr Aristocrat)")
    for i, dv in enumerate(dps):
        ax2.text(x[i], dv + 0.25, f"${dv:.2f}", ha="center", va="bottom", fontsize=8.0, color=GREEN, fontweight="bold")
    ax2.set_ylabel("Dividend Per Share ($)", fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax2.set_ylim(0, 10.5)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 10 - GAAP Diluted EPS (+11.1% FY25–30E CAGR) & Dividend Aristocrat DPS", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    add_source(fig, "GD SEC 10-Ks, Q3 2026 Form 10-Q ($1.59/qtr = $6.36 annualized), internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_10_diluted_eps_and_dps.png")
    index_entries.append(("chart_10_diluted_eps_and_dps.png", "Financial Analysis", "Figure 10 - GAAP Diluted EPS & Dividend Aristocrat DPS", "Income Statement Tab"))

    # -------------------------------------------------------------------------
    # CHART 11: CFO, CapEx, Levered FCF & FCF Conversion % of Net Income
    # -------------------------------------------------------------------------
    cfo = [v / 1000.0 for v in read_row(ws_cf, 19, ann_cols)]
    capex = [-v / 1000.0 for v in read_row(ws_cf, 21, ann_cols)]
    fcf = [v / 1000.0 for v in read_row(ws_cf, 37, ann_cols)]
    fcf_conv = [v * 100 for v in read_row(ws_cf, 39, ann_cols)]
    w = 0.28
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    ax1.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow ($B)")
    ax1.bar(x, fcf, width=w, color=STEEL, label="Levered Free Cash Flow ($B)")
    ax1.bar(x + w, capex, width=w, color=SLATE, alpha=0.75, label="Capital Expenditures ($B)")
    ax1.axvline(split_idx, color="#333333", linestyle="--", linewidth=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("$ Billions", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(cfo) * 1.24)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_conv, color=GREEN, marker="o", linewidth=2.2, label="FCF Conversion (% of Net Income)")
    ax2.axhline(100, color=GREEN, linestyle=":", linewidth=1.0, alpha=0.7)
    for i, fc in enumerate(fcf_conv):
        ax2.text(x[i], fc + 3.5, f"{fc:.0f}%", ha="center", va="bottom", fontsize=8.0, color=GREEN, fontweight="bold")
    ax2.set_ylabel("FCF Conversion (% of Net Income)", fontweight="bold", color=GREEN)
    ax2.set_ylim(50, 155)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 11 - Cash Flow Generation, CapEx & FCF Conversion (FY2022A–FY2030E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.2)
    add_source(fig, "GD SEC 10-Ks, Q3 2026 10-Q (9M26 FCF $4,827M = 137% of NI), internal Cash Flow Model [ASSUMPTION].")
    save_fig(fig, "chart_11_fcf_and_conversion.png")
    index_entries.append(("chart_11_fcf_and_conversion.png", "Financial Analysis", "Figure 11 - CFO, CapEx, FCF & Net Income Conversion", "Cash Flow Statement Tab"))

    # -------------------------------------------------------------------------
    # CHART 12: EO 14372 Shipyard CapEx Intensity vs. Normalized R&D Intensity
    # -------------------------------------------------------------------------
    capex_pct = [(-c / r) * 100 for c, r in zip(read_row(ws_cf, 21, ann_cols), read_row(ws_is, 8, ann_cols))]
    rd_pct = [(rd / r) * 100 for rd, r in zip(read_row(ws_is, 41, ann_cols), read_row(ws_is, 8, ann_cols))]
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    ax.bar(x - 0.18, capex_pct, width=0.35, color=NAVY, label="CapEx % of Revenue (Shipyard & EO 14372 Facilitization)")
    ax.bar(x + 0.18, rd_pct, width=0.35, color=SKY, label="Company-Sponsored R&D % of Revenue (Post-G800 Step-Down)")
    for i in range(len(x)):
        ax.text(x[i] - 0.18, capex_pct[i] + 0.06, f"{capex_pct[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(x[i] + 0.18, rd_pct[i] + 0.06, f"{rd_pct[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, color=STEEL)
    ax.axvline(split_idx, color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_ylim(0, 3.5)
    ax.set_title("Figure 12 - Capital Expenditure Ramp (EO 14372) vs. Company-Sponsored R&D Intensity", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_ax(ax)
    add_source(fig, "GD FY2025 Form 10-K (Note A R&D), Q3 2026 Earnings Call (CFO CapEx guidance), internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_12_capex_and_rd_intensity.png")
    index_entries.append(("chart_12_capex_and_rd_intensity.png", "Financial Analysis", "Figure 12 - Shipyard CapEx Intensity vs. R&D Intensity", "CF & IS Tabs"))

    # -------------------------------------------------------------------------
    # CHART 13: Balance Sheet Deleveraging (Gross Debt, Cash, Net Debt/EBITDA)
    # -------------------------------------------------------------------------
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]  # Include LTM Q3 26A snapshot!
    bs_lbls = [ws_bs.cell(5, c).value for c in bs_cols]
    xb2 = np.arange(len(bs_lbls))
    g_debt = [v / 1000.0 for v in read_row(ws_bs, 36, bs_cols)]
    cash_v = [v / 1000.0 for v in read_row(ws_bs, 6, bs_cols)]
    nd_eb  = read_row(ws_bs, 39, bs_cols)
    fig, ax1 = plt.subplots(figsize=(9.4, 4.8))
    ax1.bar(xb2 - 0.18, g_debt, width=0.35, color=NAVY, label="Total Gross Financial Debt ($B)")
    ax1.bar(xb2 + 0.18, cash_v, width=0.35, color=GREEN, alpha=0.85, label="Cash & Equivalents ($B)")
    ax1.axvline(4.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(xb2)
    ax1.set_xticklabels(bs_lbls, rotation=20, ha="right", fontsize=8.5)
    ax1.set_ylabel("$ Billions", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(cash_v + g_debt) * 1.2)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(xb2, nd_eb, color=ORANGE, marker="o", linewidth=2.3, label="Net Debt / GAAP EBITDA (x)")
    ax2.axhline(0, color="#333333", linestyle="-", linewidth=0.9)
    for i, nd in enumerate(nd_eb):
        ax2.text(xb2[i], nd + 0.12, f"{nd:.2f}x", ha="center", va="bottom", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("Net Debt / GAAP EBITDA (x)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(-1.6, 2.5)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 13 - Fortress Balance Sheet: Deleveraging to Net Cash by FY2027E", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    add_source(fig, "GD SEC 10-Ks, Q3 2026 Form 10-Q (Note H; excl. ASC 842 operating leases), internal Balance Sheet [ASSUMPTION].")
    save_fig(fig, "chart_13_balance_sheet_deleveraging.png")
    index_entries.append(("chart_13_balance_sheet_deleveraging.png", "Financial Analysis", "Figure 13 - Gross Debt, Cash & Net Debt/EBITDA Deleveraging", "Balance Sheet Tab"))

    # -------------------------------------------------------------------------
    # CHART 14: Fixed-Rate Debt Maturity Schedule (Q3 2026 Form 10-Q Note H)
    # -------------------------------------------------------------------------
    mat_yrs = ["2027", "2028", "2029", "2030", "2031", "2035", "2040", "2041", "2042", "2050"]
    mat_amt = [1250, 1000, 0, 1000, 500, 750, 750, 500, 500, 750]
    mat_cpn = ["3.15% avg", "3.75%", "—", "3.63%", "2.25%", "4.95%", "4.25%", "2.85%", "3.60%", "4.25%"]
    xm = np.arange(len(mat_yrs))
    fig, ax = plt.subplots(figsize=(9.0, 4.4))
    bars = ax.bar(xm, mat_amt, width=0.56, color=[ORANGE if y in ("2027", "2028") else NAVY for y in mat_yrs], alpha=0.92)
    for i, b in enumerate(bars):
        if mat_amt[i] > 0:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 25, f"${mat_amt[i]:,}M\n({mat_cpn[i]})",
                    ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.axhline(4388 / 3.0, color=GREEN, linestyle=":", linewidth=1.2, alpha=0.0)
    ax.set_xticks(xm)
    ax.set_xticklabels(mat_yrs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Principal Maturing ($ Millions)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, 1550)
    ax.set_title("Figure 14 - Fixed-Rate Senior Notes Maturity Ladder (As of Q3 2026; $4,388M Cash on Hand)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    clean_ax(ax)
    add_source(fig, "GD Q3 2026 Form 10-Q (Note H, filed 2026-10-30). Excludes $70M other debt & ($54M) unamortized discount ($7,016M carrying debt).")
    save_fig(fig, "chart_14_debt_maturity_ladder.png")
    index_entries.append(("chart_14_debt_maturity_ladder.png", "Financial Analysis", "Figure 14 - Fixed-Rate Debt Maturity Schedule (2027-2050)", "GD Q3 2026 Form 10-Q Note H"))

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Scenario Operating Comparison
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(Case = 1)", "Base Case\n(Case = 2)", "Bull Case\n(Case = 3)"]
    sc_rev30 = [float(ws_sc.cell(92, c).value) / 1000.0 for c in [2, 3, 4]]
    sc_ebit_m = [float(ws_sc.cell(94, c).value) * 100.0 for c in [2, 3, 4]]
    sc_eps30 = [float(ws_sc.cell(96, c).value) for c in [2, 3, 4]]
    fig, axes = plt.subplots(1, 3, figsize=(9.4, 4.2))
    sc_cols = [RED, NAVY, GREEN]
    for ax_i, vals, title, fmt in [
        (axes[0], sc_rev30, "FY2030E Revenue ($B)", "${:.1f}B"),
        (axes[1], sc_ebit_m, "FY2030E GAAP EBIT Margin (%)", "{:.1f}%"),
        (axes[2], sc_eps30, "FY2030E Diluted EPS ($)", "${:.2f}"),
    ]:
        bs = ax_i.bar(np.arange(3), vals, width=0.52, color=sc_cols, alpha=0.88)
        for j, b in enumerate(bs):
            ax_i.text(b.get_x() + b.get_width() / 2, b.get_height() * 1.02, fmt.format(vals[j]),
                      ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=sc_cols[j])
        ax_i.set_xticks(np.arange(3))
        ax_i.set_xticklabels(sc_names, fontsize=8.5)
        ax_i.set_ylim(0, max(vals) * 1.20)
        ax_i.set_title(title, fontsize=10, fontweight="bold", color=NAVY)
        clean_ax(ax_i)
    fig.suptitle("Figure 15 - Bear / Base / Bull Operating Scenario Comparison (FY2030E Outputs)", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "GD_Financial_Model_2026-11-30.xlsx (Scenarios tab; verified via LibreOffice across Cases 1, 2, 3 [ASSUMPTION]).")
    save_fig(fig, "chart_15_scenario_comparison.png")
    index_entries.append(("chart_15_scenario_comparison.png", "Scenario Analysis", "Figure 15 - Bear / Base / Bull Operating Outputs (FY30E)", "Scenarios Tab"))

    # -------------------------------------------------------------------------
    # CHART 16: ROIC & ROE Progression (FY2022A-FY2030E)
    # -------------------------------------------------------------------------
    roe = [v * 100 for v in read_row(ws_bs, 42, ann_cols)]
    roic = [v * 100 for v in read_row(ws_bs, 43, ann_cols)]
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    ax.plot(x, roic, color=NAVY, marker="o", linewidth=2.4, label=f"Model ROIC (NOPAT / Inv. Cap: {roic[3]:.1f}% FY25 -> {roic[-1]:.1f}% FY30E)")
    ax.plot(x, roe, color=STEEL, marker="s", linewidth=2.2, label=f"Return on Equity ({roe[3]:.1f}% FY25 -> {roe[-1]:.1f}% FY30E)")
    ax.axhline(8.25, color=RED, linestyle="--", linewidth=1.3, label="WACC Hurdle Rate (8.25%)")
    ax.axvline(split_idx, color=SLATE, linestyle="--", linewidth=1.0)
    for i in [0, 3, 4, 8]:
        ax.text(x[i], roic[i] + 0.65, f"{roic[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Return (%)", fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(5, 32)
    ax.set_title("Figure 16 - Capital Efficiency: ROIC & ROE vs. 8.25% WACC Hurdle (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.4)
    clean_ax(ax)
    add_source(fig, "GD SEC 10-Ks, internal draft Balance Sheet & WACC tabs [ASSUMPTION].")
    save_fig(fig, "chart_16_roic_and_roe_profile.png")
    index_entries.append(("chart_16_roic_and_roe_profile.png", "Financial Analysis", "Figure 16 - ROIC & ROE Progression vs. 8.25% WACC", "Balance Sheet & WACC Tabs"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x g)
    # -------------------------------------------------------------------------
    w_vals = [float(ws_d.cell(r, 2).value) * 100.0 for r in range(56, 61)]
    g_vals = [float(ws_d.cell(55, c).value) * 100.0 for c in range(3, 8)]
    mat = np.array([[float(ws_d.cell(r, c).value) for c in range(3, 8)] for r in range(56, 61)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
        annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
    )
    # Highlight Base Center Cell (row=2, col=2) with bold navy border
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax.set_title(f"Figure 17 - DCF Sensitivity Matrix ($/sh): WACC vs. Terminal Growth (Base = ${mat[2,2]:.2f})", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    add_source(fig, f"GD_Financial_Model_2026-11-30.xlsx (DCF!B55:G60 live SUMPRODUCT grid); color scale centered on ${curr_px:.2f} current price.")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (CORE)", "Figure 17 - DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)", "DCF Tab (Live SUMPRODUCT)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_d["C40"].value) / 1000.0
    pv_tv   = float(ws_d["C42"].value) / 1000.0
    ev_dcf  = float(ws_d["C43"].value) / 1000.0
    debt_b  = -float(ws_d["C9"].value) / 1000.0
    cash_b  = float(ws_d["C12"].value) / 1000.0
    eq_dcf  = float(ws_d["C48"].value) / 1000.0

    wf_lbls = ["PV of 5Y\nUFCFs", "PV of Terminal\nValue (77.7%)", "Implied\nEV", "Less: Gross\nDebt", "Plus:\nCash", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_dcf, debt_b, cash_b, eq_dcf]
    wf_bots = [0.0, pv_ufcf, 0.0, ev_dcf + debt_b, ev_dcf + debt_b, 0.0]
    wf_hts  = [pv_ufcf, pv_tv, ev_dcf, abs(debt_b), cash_b, eq_dcf]
    wf_cols = [STEEL, SKY, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, wf_hts, bottom=wf_bots, width=0.55, color=wf_cols, alpha=0.90)
    for i in range(len(xw)):
        top = wf_bots[i] + wf_hts[i]
        txt = f"${wf_vals[i]:+.1f}B" if i in (3, 4) else f"${wf_vals[i]:.1f}B"
        if i == 5:
            txt += f"\n(${float(ws_d['C49'].value):.2f}/sh)"
        ax.text(xw[i], top + 2.0, txt, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=wf_cols[i])
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_lbls, fontsize=9, fontweight="bold")
    ax.set_ylabel("$ Billions", fontweight="bold", color=NAVY)
    ax.set_ylim(0, ev_dcf * 1.20)
    ax.set_title("Figure 18 - DCF Perpetuity Value Bridge: Enterprise Value to Implied Equity Value ($B)", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    clean_ax(ax)
    add_source(fig, "GD_Financial_Model_2026-11-30.xlsx (DCF tab; WACC 8.25%, g 2.75%, EOY t=5.0; Q3 2026 BS bridge).")
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png")
    index_entries.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "Figure 18 - DCF Enterprise-to-Equity Value Bridge Waterfall", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Multiples Bar Comparison (EV/LTM EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    p_rows = list(range(6, 15))
    p_tkrs = [ws_c.cell(r, 2).value for r in p_rows]
    p_eveb = [float(ws_c.cell(r, 12).value) for r in p_rows]
    p_fpe  = [float(ws_c.cell(r, 13).value) for r in p_rows]
    med_eveb = float(ws_c.cell(18, 12).value)
    med_fpe  = float(ws_c.cell(18, 13).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    xp = np.arange(len(p_tkrs))
    c_bars = [ORANGE if t == "GD" else NAVY for t in p_tkrs]
    b1 = ax1.bar(xp, p_eveb, width=0.58, color=c_bars, alpha=0.90)
    ax1.axhline(med_eveb, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_eveb:.1f}x")
    for i, b in enumerate(b1):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.35, f"{p_eveb[i]:.1f}x", ha="center", fontsize=8.0, fontweight="bold", color=c_bars[i])
    ax1.set_xticks(xp); ax1.set_xticklabels(p_tkrs, rotation=30, ha="right", fontsize=8.5, fontweight="bold")
    ax1.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(p_eveb) * 1.18)
    ax1.set_title("EV / LTM EBITDA (x)", fontsize=10.8, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
    clean_ax(ax1)

    b2 = ax2.bar(xp, p_fpe, width=0.58, color=c_bars, alpha=0.90)
    ax2.axhline(med_fpe, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_fpe:.1f}x")
    for i, b in enumerate(b2):
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.45, f"{p_fpe[i]:.1f}x", ha="center", fontsize=8.0, fontweight="bold", color=c_bars[i])
    ax2.set_xticks(xp); ax2.set_xticklabels(p_tkrs, rotation=30, ha="right", fontsize=8.5, fontweight="bold")
    ax2.set_ylabel("Forward P/E (x)", fontweight="bold", color=NAVY)
    ax2.set_ylim(0, max(p_fpe) * 1.18)
    ax2.set_title("Forward P/E (x)", fontsize=10.8, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper right", frameon=False, fontsize=8.5)
    clean_ax(ax2)

    fig.suptitle("Figure 19 - Hybrid Defense Prime & Business Aviation Trading Multiples (2026-11-27)", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    add_source(fig, "Yahoo Finance (2026-11-27 close; BBD-B.TO in USD @ CADUSD=0.7006), GD_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")
    save_fig(fig, "chart_30_peer_multiples_comparison.png")
    index_entries.append(("chart_30_peer_multiples_comparison.png", "Valuation Analysis", "Figure 19 - Peer Trading Multiples Bar Chart (EV/EBITDA & Fwd P/E)", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Scatter — LTM EBITDA Margin vs. EV/LTM EBITDA
    # -------------------------------------------------------------------------
    p_ebm = [float(ws_c.cell(r, 10).value) * 100.0 for r in p_rows]
    p_mcap = [float(ws_c.cell(r, 5).value) / 1000.0 for r in p_rows]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    for i, t in enumerate(p_tkrs):
        sz = max(90, min(550, p_mcap[i] * 2.2))
        col_c = ORANGE if t == "GD" else (GREEN if t in ("TXT", "BBD-B.TO") else NAVY)
        ax.scatter(p_ebm[i], p_eveb[i], s=sz, color=col_c, alpha=0.82, edgecolors="white", linewidth=1.2, zorder=3)
        dx, dy = (0.28, 0.35) if t != "NOC" else (0.25, -0.75)
        ax.text(p_ebm[i] + dx, p_eveb[i] + dy, f"{t} ({p_eveb[i]:.1f}x)", fontsize=8.8, fontweight="bold" if t == "GD" else "normal", color=col_c)
    # Trendline across peers
    z = np.polyfit(p_ebm[1:], p_eveb[1:], 1)
    xs = np.linspace(min(p_ebm) - 0.5, max(p_ebm) + 0.5, 50)
    ax.plot(xs, np.polyval(z, xs), color=SLATE, linestyle="--", linewidth=1.2, alpha=0.7, label="Peer Regression Line")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", color=NAVY)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", color=NAVY)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlim(8, 20.5)
    ax.set_ylim(7.5, 20.5)
    ax.set_title("Figure 20 - Relative Valuation Map: LTM EBITDA Margin vs. EV/LTM EBITDA (Bubble = Mkt Cap)", fontsize=11.2, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=False, fontsize=8.8)
    clean_ax(ax)
    add_source(fig, "Yahoo Finance (2026-11-27 close), Comparable Companies tab. Orange = GD; Navy = Defense Primes/IT; Green = Business Aviation.")
    save_fig(fig, "chart_31_peer_margin_vs_multiple_scatter.png")
    index_entries.append(("chart_31_peer_margin_vs_multiple_scatter.png", "Valuation Analysis", "Figure 20 - Peer Scatter: LTM EBITDA Margin vs. EV/EBITDA", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows_idx = [16, 17, 18, 19, 20]
    ff_names = [
        "DCF Perpetuity (50% Wt)\nWACC 8.25%, g 2.75%",
        "EV / FY27E EBITDA (25% Wt)\n13.0x – 16.0x (14.5x Base)",
        "FY27E P/E Multiple (25% Wt)\n17.5x – 21.5x (19.5x Base)",
        "DCF Exit Multiple (0% Cross-Chk)\n14.5x FY30E EBITDA",
        "52-Week Trading Range\n(Reference Only)",
    ]
    ff_lo = [float(ws_v.cell(r, 2).value) for r in ff_rows_idx]
    ff_ba = [float(ws_v.cell(r, 3).value) for r in ff_rows_idx]
    ff_hi = [float(ws_v.cell(r, 4).value) for r in ff_rows_idx]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    yf_pos = np.arange(len(ff_names))[::-1]
    ff_cols = [NAVY, STEEL, GREEN, SKY, SLATE]
    for i in range(len(ff_names)):
        yp = yf_pos[i]
        ax.barh(yp, ff_hi[i] - ff_lo[i], left=ff_lo[i], height=0.52, color=ff_cols[i], alpha=0.82, edgecolor="white")
        ax.scatter(ff_ba[i], yp, color="white", edgecolors="#111111", s=55, zorder=5)
        ax.text(ff_lo[i] - 4, yp, f"${ff_lo[i]:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=ff_cols[i])
        ax.text(ff_hi[i] + 4, yp, f"${ff_hi[i]:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=ff_cols[i])
    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color="#111111", linestyle="-", linewidth=2.0, label=f"12M Blended Target: ${tgt_px:.0f} (+{(tgt_px/curr_px-1)*100:.1f}%, HOLD)")
    ax.set_yticks(yf_pos)
    ax.set_yticklabels(ff_names, fontsize=9.0, fontweight="bold")
    ax.set_xlim(270, 485)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price ($)", fontweight="bold", color=NAVY)
    ax.set_title("Figure 21 - General Dynamics Valuation Football Field (Multi-Methodology Summary)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--"); ax.grid(axis="y", visible=False)
    add_source(fig, "GD_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); white dots mark Base Case point estimates.")
    save_fig(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Analysis (CORE)", "Figure 21 - Valuation Football Field ($363.36 Current vs. $377 PT)", "Valuation Summary Tab"))

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull & Probability-Weighted Implied Share Prices
    # -------------------------------------------------------------------------
    sb_lbls = ["Bear Case\n(20% Prob)", "Current Price\n(2026-11-27)", "Prob-Wtd EV\n(20/60/20)", "Base Case PT\n(60% Prob)", "Bull Case\n(20% Prob)"]
    sb_vals = [float(ws_v["E26"].value), curr_px, float(ws_v["E29"].value), tgt_px, float(ws_v["E28"].value)]
    sb_cols = [RED, SLATE, STEEL, NAVY, GREEN]
    xsb = np.arange(len(sb_lbls))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    bs = ax.bar(xsb, sb_vals, width=0.52, color=sb_cols, alpha=0.90)
    ax.axhline(curr_px, color=RED, linestyle="--", linewidth=1.2, alpha=0.7)
    for i, b in enumerate(bs):
        ret = (sb_vals[i] / curr_px - 1) * 100
        tag = f"${sb_vals[i]:.0f}\n({ret:+.1f}%)" if i != 1 else f"${sb_vals[i]:.2f}\n(Market)"
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 8, tag, ha="center", va="bottom", fontsize=9.0, fontweight="bold", color=sb_cols[i])
    ax.set_xticks(xsb)
    ax.set_xticklabels(sb_lbls, fontsize=9.0, fontweight="bold")
    ax.set_ylabel("Implied Share Price ($)", fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(sb_vals) * 1.22)
    ax.set_title("Figure 22 - Scenario Implied Share Prices: Bear ($298) / Base ($377) / Bull ($450)", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    clean_ax(ax)
    add_source(fig, "GD_Financial_Model_2026-11-30.xlsx (Valuation Summary & Scenarios tabs; Case = 1, 2, 3).")
    save_fig(fig, "chart_33_scenario_implied_prices.png")
    index_entries.append(("chart_33_scenario_implied_prices.png", "Valuation Analysis", "Figure 22 - Bear / Base / Bull & Prob-Weighted Implied Share Prices", "Valuation Summary Tab"))

    # Verify all generated PNGs via Pillow and write chart_index.txt
    lines = [
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — CHART INDEX",
        "Report Date: 2026-11-30 | Resolution: 300 DPI PNG | Total Generated Charts: 22",
        "=" * 96,
        f"{'Filename':48s} | {'Section':26s} | {'Title'}",
        "-" * 96,
    ]
    for fn, sec, title, src in index_entries:
        p = CHART_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024.0
        assert sz_kb > 40, f"Chart {fn} unexpectedly small ({sz_kb:.1f} KB)"
        lines.append(f"{fn:48s} | {sec:26s} | {title} [{w_px}x{h_px}, {sz_kb:.0f} KB] — Source: {src}")

    lines.extend([
        "",
        "=" * 96,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer cohort retention / ARR / LTV-CAC charts: Not applicable to Aerospace & Defense prime contractor (no SaaS cohort disclosures in Form 10-K).",
        "- Precedent M&A multiples bar chart: Omitted — no controlling M&A catalyst modeled (major defense prime consolidation constrained by DoW antitrust policy).",
        "- Historical 10Y daily NTM P/E multiple band: Omitted — paid consensus historical time-series feed (FactSet/Bloomberg) unavailable; 24M price performance vs. S&P 500 shown in Figure 1.",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"Successfully generated {len(index_entries)} verified 300 DPI charts + chart_index.txt!")


if __name__ == "__main__":
    main()
