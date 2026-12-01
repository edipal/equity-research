#!/usr/bin/env python3
"""
Task 4: Generate 22 Institutional 300 DPI PNG Charts + chart_index.txt for TotalEnergies SE (NYSE: TTE)
Reads cached values directly from recalc'd TTE_Financial_Model_2026-11-30.xlsx (data_only=True) and live market CSVs.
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/TTE")
DATA_DIR = BASE_DIR / "data"
MODEL_PATH = BASE_DIR / "models" / "TTE_Financial_Model_2026-11-30.xlsx"
OUT_DIR = BASE_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Unified institutional palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2A9D8F"
GREEN = "#4E9A06"
ORANGE = "#D97706"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"
DARK = "#222222"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300


def finish_chart(fig, fname: str, source: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.8, style="italic", color="#555555")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.032, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_sc  = wb["Scenarios"]
    ws_w   = wb["WACC"]
    ws_d   = wb["DCF"]
    ws_c   = wb["Comparable Companies"]
    ws_v   = wb["Valuation Summary"]

    # Annual flow periods (excluding LTM col E for clean annual time series: B, C, D, F, G, H, I, J)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]  # FY2023A..FY2025A, FY2026E..FY2030E
    all_cols = list(range(2, 11))
    all_lbls = [ws_is.cell(4, c).value for c in all_cols]
    bs_lbls  = [ws_bs.cell(4, c).value for c in all_cols]

    def row_vals(ws, r, cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    catalog = []

    # 1. chart_01_stock_price_performance.png (24M indexed TTE vs XLE vs ^GSPC through 2026-11-27)
    df_tte = pd.read_csv(DATA_DIR / "hist_tte.csv", index_col=0, parse_dates=True)
    df_xle = pd.read_csv(DATA_DIR / "hist_xle.csv", index_col=0, parse_dates=True)
    df_spx = pd.read_csv(DATA_DIR / "hist_gspc.csv", index_col=0, parse_dates=True)
    for d in (df_tte, df_xle, df_spx):
        d.index = pd.to_datetime(d.index, utc=True).tz_convert(None)
    comb = pd.concat([
        df_tte["Close"].rename("TTE"),
        df_xle["Close"].rename("XLE"),
        df_spx["Close"].rename("SP500"),
    ], axis=1).dropna()
    comb = comb.loc[: "2026-11-27"].tail(504)  # ~24 months
    norm = comb / comb.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3, 1]}, sharex=True)
    ax1.plot(norm.index, norm["TTE"], color=NAVY, lw=2.2, label=f"TotalEnergies (TTE): {norm['TTE'].iloc[-1]-100:+.1f}% ($85.83)")
    ax1.plot(norm.index, norm["XLE"], color=ORANGE, lw=1.6, ls="--", label=f"Energy Select SPDR (XLE): {norm['XLE'].iloc[-1]-100:+.1f}%")
    ax1.plot(norm.index, norm["SP500"], color=GREY, lw=1.5, ls=":", label=f"S&P 500 (^GSPC): {norm['SP500'].iloc[-1]-100:+.1f}%")
    ax1.axhline(100, color="#999999", lw=0.8, ls="-")
    ax1.set_ylabel("Indexed Return (Start = 100)", fontsize=10, fontweight="bold")
    ax1.set_title("Figure 1 — TotalEnergies (NYSE: TTE) 24-Month Indexed Price Performance vs. XLE & S&P 500", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(comb.index, comb["TTE"], color=BLUE, lw=1.5)
    ax2.axhline(105.0, color=GREEN, ls="--", lw=1.2, label="12M Target: $105.00 (+22.3%)")
    ax2.axhline(85.83, color=RED, ls=":", lw=1.1, label="Close 2026-11-27: $85.83")
    ax2.set_ylabel("TTE Price ($)", fontsize=9.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.2, ncol=2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (Close 2026-11-27)")
    catalog.append(("chart_01_stock_price_performance.png", "Page 1 / Market Overview", "Yahoo Finance daily closes through 2026-11-27"))

    # 2. chart_02_revenue_and_ebitda_trajectory.png
    sales = [v / 1e3 for v in row_vals(ws_is, 5, ann_cols)]
    ebitda = [v / 1e3 for v in row_vals(ws_is, 18, ann_cols)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 19, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(ann_lbls))
    w = 0.36
    b1 = ax1.bar(x - w/2, sales, w, color=NAVY, alpha=0.9, label="Gross Sales ($B)")
    b2 = ax1.bar(x + w/2, ebitda, w, color=TEAL, alpha=0.9, label="IFRS EBITDA ($B)")
    ax1.axvline(2.5, color="#666666", ls="--", lw=1.1)
    ax1.text(2.6, max(sales)*0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#555555")
    for bar in b1:
        ax1.text(bar.get_x()+bar.get_width()/2, bar.get_height()+3, f"${bar.get_height():.0f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    for bar in b2:
        ax1.text(bar.get_x()+bar.get_width()/2, bar.get_height()+3, f"${bar.get_height():.1f}B", ha="center", va="bottom", fontsize=7.5, color=TEAL)
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=ORANGE, marker="o", lw=2.2, label="EBITDA Margin (%)")
    ax2.set_ylim(0, 35)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("EBITDA Margin (% of Gross Sales)", fontsize=10, fontweight="bold", color=ORANGE)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9.5)
    ax1.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, max(sales)*1.18)
    ax1.set_title("Figure 2 — TotalEnergies Gross Sales, IFRS EBITDA & Margin Trajectory (FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_02_revenue_and_ebitda_trajectory.png", "FY2025 20-F, Q3 2026 6-K, Analyst Model (Base Case)")
    catalog.append(("chart_02_revenue_and_ebitda_trajectory.png", "Financial Performance", "Income Statement tab (FY23A–FY30E)"))

    # 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY ⭐)
    seg_names = ["Refining & Chemicals", "Marketing & Services", "Integrated Power", "Integrated LNG", "Exploration & Production"]
    seg_rows  = [17, 18, 16, 15, 14]
    seg_data  = [[v/1e3 for v in row_vals(ws_rev, r, ann_cols)] for r in seg_rows]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *seg_data, labels=seg_names, colors=[NAVY, BLUE, TEAL, ORANGE, GREEN], alpha=0.88)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
    ax.text(2.6, 252, "Projected [ASSUMPTION] ->", fontsize=8.8, color="#333333", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9.5)
    ax.set_ylabel("External Sales ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 275)
    ax.set_title("Figure 3 — External Sales by IFRS Operating Segment (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.8, ncol=2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2025 20-F Note 3, Q3 2026 6-K, Revenue Model tab")
    catalog.append(("chart_03_revenue_by_product_stacked_area.png", "Core Priority — Segment Revenue", "Revenue Model tab (5 actual IFRS segments)"))

    # 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY ⭐)
    geo_names = ["Rest of Europe", "France", "Rest of the World", "Africa", "North America"]
    geo_rows  = [30, 29, 33, 32, 31]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    bottom = np.zeros(len(ann_lbls))
    g_colors = [NAVY, BLUE, TEAL, ORANGE, LTBLUE]
    for nm, r, colr in zip(geo_names, geo_rows, g_colors):
        vals = np.array([v/1e3 for v in row_vals(ws_rev, r, ann_cols)])
        ax.bar(x, vals, 0.58, bottom=bottom, label=nm, color=colr, alpha=0.9)
        bottom += vals
    for i, tot in enumerate(bottom):
        ax.text(i, tot + 3, f"${tot:.0f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
    ax.axvline(2.5, color="#555555", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9.5)
    ax.set_ylabel("External Sales ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 275)
    ax.set_title("Figure 4 — External Sales by Geographic Region (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 20-F Note 4, Revenue Model tab")
    catalog.append(("chart_04_revenue_by_geography_stacked_bar.png", "Core Priority — Geographic Revenue", "Revenue Model tab (5 geographic regions)"))

    # 5. chart_05_segment_adjusted_noi_mix.png (5-segment Adjusted NOI stacked bar + Power % share line)
    noi_names = ["Exploration & Production", "Integrated LNG", "Integrated Power", "Refining & Chemicals", "Marketing & Services"]
    noi_rows  = [38, 39, 40, 41, 42]
    pwr_pct   = [v*100 for v in row_vals(ws_rev, 45, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.2))
    bottom = np.zeros(len(ann_lbls))
    for nm, r, colr in zip(noi_names, noi_rows, [NAVY, BLUE, TEAL, ORANGE, GREY]):
        vals = np.array([v/1e3 for v in row_vals(ws_rev, r, ann_cols)])
        ax1.bar(x, vals, 0.56, bottom=bottom, label=nm, color=colr, alpha=0.9)
        bottom += vals
    ax1.axvline(2.5, color="#555555", ls="--", lw=1.1)
    ax2 = ax1.twinx()
    ax2.plot(x, pwr_pct, color=RED, marker="D", lw=2.2, label="Integrated Power Share of Segment NOI (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 30)
    ax2.set_ylabel("Integrated Power Share (%)", fontsize=10, fontweight="bold", color=RED)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9.5)
    ax1.set_ylabel("Segment Adjusted NOI ($ Billions)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, max(bottom)*1.22)
    ax1.set_title("Figure 5 — Multi-Energy Earnings Mix: Segment Adjusted NOI & Integrated Power Expansion", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.2, ncol=2)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_05_segment_adjusted_noi_mix.png", "FY2025 20-F Note 3, Q3 2026 6-K, Revenue Model tab")
    catalog.append(("chart_05_segment_adjusted_noi_mix.png", "Multi-Energy Segment Economics", "Revenue Model tab (Segment Adjusted NOI)"))

    # 6. chart_06_segment_roace_comparison.png (FY2025 Segment ROACE & Capital Employed)
    segs_r = ["Refining &\nChemicals", "Marketing &\nServices", "Exploration &\nProduction", "Integrated\nPower", "Integrated\nLNG", "Group\nFY2025", "Group\nLTM 3Q26"]
    roaces = [37.8, 20.0, 13.0, 9.7, 9.6, 12.6, 17.4]
    cap_emp = [7.0, 6.8, 65.1, 24.1, 44.4, 145.5, 152.0]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    cols_r = [ORANGE, GREY, NAVY, TEAL, BLUE, DARK, GREEN]
    bars = ax.bar(segs_r, roaces, color=cols_r, width=0.58, alpha=0.9)
    ax.axhline(12.0, color=TEAL, ls="--", lw=1.3, label="Integrated Power 2028 Target ROACE (~12.0%)")
    for bar, r_val, ce in zip(bars, roaces, cap_emp):
        ax.text(bar.get_x()+bar.get_width()/2, r_val + 0.8, f"{r_val:.1f}%\n(${ce:.0f}B CE)", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax.set_ylabel("Return on Average Capital Employed (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 45)
    ax.set_title("Figure 6 — Capital Efficiency: FY2025 Segment ROACE & Capital Employed vs. LTM 3Q26", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_06_segment_roace_comparison.png", "FY2025 Form 20-F Item 5 ROACE & Q3 2026 Form 6-K")
    catalog.append(("chart_06_segment_roace_comparison.png", "Capital Efficiency", "FY2025 20-F Item 5 ROACE & Q3 2026 6-K"))

    # 7. chart_07_commodity_macro_cycle.png (Brent & TTF historical + Bear/Base/Bull Forecast Deck)
    brent_base = row_vals(ws_rev, 6, ann_cols)
    ttf_base   = row_vals(ws_rev, 7, ann_cols)
    brent_bear = brent_base[:3] + [float(ws_sc.cell(8, c).value) for c in range(2, 7)]
    brent_bull = brent_base[:3] + [float(ws_sc.cell(44, c).value) for c in range(2, 7)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    ax1.fill_between(x[2:], brent_bear[2:], brent_bull[2:], color=LTBLUE, alpha=0.25, label="Bear–Bull Band ($65–$85/b)")
    ax1.plot(x, brent_base, color=NAVY, marker="o", lw=2.4, label="Base Case Brent ($/b)")
    ax1.plot(x[2:], brent_bear[2:], color=RED, ls="--", lw=1.4, label="Bear Case ($65/b mid-cycle)")
    ax1.plot(x[2:], brent_bull[2:], color=GREEN, ls="--", lw=1.4, label="Bull Case ($85/b mid-cycle)")
    for i, v in enumerate(brent_base):
        ax1.text(i, v + 2.5, f"${v:.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.5)
    ax1.set_ylabel("Brent Crude ($/bbl)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(45, 115)
    ax1.set_title("Brent Crude Price Deck (Bear/Base/Bull)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower left", fontsize=7.8, frameon=True, facecolor="white")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ttf_bear = ttf_base[:3] + [float(ws_sc.cell(9, c).value) for c in range(2, 7)]
    ttf_bull = ttf_base[:3] + [float(ws_sc.cell(45, c).value) for c in range(2, 7)]
    ax2.fill_between(x[2:], ttf_bear[2:], ttf_bull[2:], color="#FFE0B2", alpha=0.45, label="Bear–Bull Band ($8–$12.5)")
    ax2.plot(x, ttf_base, color=ORANGE, marker="s", lw=2.4, label="Base Case TTF ($/MMBtu)")
    for i, v in enumerate(ttf_base):
        ax2.text(i, v + 0.6, f"${v:.1f}", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_xticks(x); ax2.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.5)
    ax2.set_ylabel("European TTF ($/MMBtu)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(4, 21)
    ax2.set_title("European TTF Natural Gas Deck", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower left", fontsize=7.8, frameon=True, facecolor="white")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 7 — Commodity Price Assumptions: Post-2026 Windfall Normalization to Mid-Cycle Equilibrium", fontsize=11.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_07_commodity_macro_cycle.png", "Q3 2026 6-K Table 3, Scenarios tab [ASSUMPTION]")
    catalog.append(("chart_07_commodity_macro_cycle.png", "Industry & Macro Deck", "Scenarios & Revenue Model tabs"))

    # 8. chart_08_european_refining_margin_surge.png
    erm_vals = row_vals(ws_rev, 8, ann_cols)
    rc_noi = [v/1e3 for v in row_vals(ws_rev, 41, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.bar(x, rc_noi, width=0.52, color=NAVY, alpha=0.88, label="Refining & Chemicals Adj. NOI ($B)")
    for i, v in enumerate(rc_noi):
        ax1.text(i, v + 0.25, f"${v:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, erm_vals, color=RED, marker="o", lw=2.3, label="European Refining Margin Marker - ERM ($/b)")
    for i, v in enumerate(erm_vals):
        ax2.text(i, v + 0.9, f"${v:.1f}", ha="center", fontsize=8, color=RED, fontweight="bold")
    ax1.axvline(2.5, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9.5)
    ax1.set_ylabel("R&C Adjusted NOI ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylabel("European Refining Margin ($/bbl)", fontsize=10, fontweight="bold", color=RED)
    ax1.set_ylim(0, max(rc_noi)*1.28); ax2.set_ylim(0, 26)
    ax1.set_title("Figure 8 — European Refining Margin (ERM) Windfall Normalization & Downstream Earnings", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_08_european_refining_margin_surge.png", "Q3 2026 6-K Table 48, Revenue Model tab [ASSUMPTION]")
    catalog.append(("chart_08_european_refining_margin_surge.png", "Downstream Cyclicality", "Revenue Model tab & Q3 2026 6-K"))

    # 9. chart_09_upstream_production_and_lng_ramp.png
    prod = row_vals(ws_rev, 9, ann_cols)
    lng  = row_vals(ws_rev, 10, ann_cols)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    bars = ax1.bar(x, prod, width=0.52, color=NAVY, alpha=0.88, label="Hydrocarbon Production (kboe/d)")
    for i, v in enumerate(prod):
        ax1.text(i, v + 40, f"{v:,.0f}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, lng, color=TEAL, marker="s", lw=2.5, label="Integrated LNG Sales (Mtpa)")
    for i, v in enumerate(lng):
        ax2.text(i, v + 0.8, f"{v:.1f} Mt", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax1.axvline(2.5, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9.5)
    ax1.set_ylabel("Hydrocarbon Production (kboe/d)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Overall LNG Sales (Mtpa)", fontsize=10, fontweight="bold", color=TEAL)
    ax1.set_ylim(1800, 3250); ax2.set_ylim(30, 58)
    ax1.set_title("Figure 9 — Low-Cost Upstream Growth (~3%/yr) & Global #3 LNG Portfolio Ramp (>50 Mtpa)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_09_upstream_production_and_lng_ramp.png", "FY2025 20-F, Q3 2026 6-K Tables 17 & 30, Strategy & Outlook [ASSUMPTION]")
    catalog.append(("chart_09_upstream_production_and_lng_ramp.png", "Upstream & LNG Growth", "Revenue Model tab & Q3 2026 6-K"))

    # 10. chart_10_integrated_power_twh_and_capacity.png (Integrated Power TWh & Net Capacity post-EPH/TTEP!)
    pwr_twh = row_vals(ws_rev, 11, ann_cols)
    pwr_noi = [v/1e3 for v in row_vals(ws_rev, 40, ann_cols)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    ax1.bar(x, pwr_twh, color=TEAL, width=0.58, alpha=0.9, label="Net Power Production (TWh)")
    ax1.axhline(100, color=NAVY, ls="--", lw=1.3, label="2030 Strategic Target (>100 TWh)")
    for i, v in enumerate(pwr_twh):
        ax1.text(i, v + 2.2, f"{v:.0f}", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax1.axvline(2.5, color="#555555", ls="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.5)
    ax1.set_ylabel("Net Power Generation (TWh)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 120)
    ax1.set_title("Net Electricity Production Ramp (TWh)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Right panel: 3Q25 vs 3Q26 Net Installed Capacity (GW) highlighting EPH/TTEP +88% flex-gas jump!
    cap_lbls = ["3Q25 Net Capacity\n(Pre-EPH/TTEP)", "3Q26 Net Capacity\n(Post-EPH/TTEP)"]
    ren_gw = [18.7, 21.5]
    gas_gw = [6.5, 12.3]
    cx = np.arange(2)
    ax2.bar(cx, ren_gw, width=0.45, color=GREEN, alpha=0.88, label="Renewables Net Installed (GW)")
    ax2.bar(cx, gas_gw, width=0.45, bottom=ren_gw, color=ORANGE, alpha=0.9, label="Flexible Gas CCGT/BESS (GW)")
    for i, (rg, gg) in enumerate(zip(ren_gw, gas_gw)):
        ax2.text(i, rg/2, f"{rg:.1f} GW", ha="center", va="center", color="white", fontweight="bold", fontsize=9)
        ax2.text(i, rg + gg/2, f"{gg:.1f} GW", ha="center", va="center", color="white", fontweight="bold", fontsize=9)
        ax2.text(i, rg + gg + 1.0, f"Total: {rg+gg:.1f} GW", ha="center", fontweight="bold", fontsize=9.5, color=DARK)
    ax2.annotate("+88% YoY\n(EPH/TTEP JV)", xy=(1, 28), xytext=(0.45, 36),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.4), fontsize=8.5, fontweight="bold", color=NAVY, ha="center")
    ax2.set_xticks(cx); ax2.set_xticklabels(cap_lbls, fontsize=9)
    ax2.set_ylabel("Net Installed Capacity (GW)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 44)
    ax2.set_title("EPH/TTEP Step-Change in Flexible Power (GW)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 10 — Integrated Power Pillar: Profitable Clean Firm Power Growth (>100 TWh Target)", fontsize=11.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_10_integrated_power_twh_and_capacity.png", "Q3 2026 Form 6-K Table 35 & Revenue Model tab [ASSUMPTION]")
    catalog.append(("chart_10_integrated_power_twh_and_capacity.png", "Integrated Power Pillar", "Q3 2026 6-K Table 35 & Revenue Model tab"))

    # 11. chart_11_profitability_margins_evolution.png
    ebitda_m = [v*100 for v in row_vals(ws_is, 19, ann_cols)]
    ebit_m   = [v*100 for v in row_vals(ws_is, 17, ann_cols)]
    net_m    = [v*100 for v in row_vals(ws_is, 30, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.4, label="IFRS EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=TEAL, marker="s", lw=2.2, label="IFRS EBIT Margin (%)")
    ax.plot(x, net_m, color=ORANGE, marker="^", lw=2.2, label="Net Income Margin — TTE Share (%)")
    for i in range(len(ann_lbls)):
        ax.text(i, ebitda_m[i]+0.7, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, net_m[i]-1.5, f"{net_m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax.axvline(2.5, color="#555555", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 29)
    ax.set_ylabel("Margin (% of Gross Sales)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 11 — IFRS Profitability Margins Evolution (FY2023A–FY2030E, SBC Expensed)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_11_profitability_margins_evolution.png", "FY2025 20-F, Q3 2026 6-K, Income Statement tab")
    catalog.append(("chart_11_profitability_margins_evolution.png", "Profitability Analysis", "Income Statement tab (FY23A–FY30E)"))

    # 12. chart_12_cfo_capex_and_fcf_generation.png
    cfo   = [v/1e3 for v in row_vals(ws_cf, 11, ann_cols)]
    capex = [-v/1e3 for v in row_vals(ws_cf, 15, ann_cols)]
    fcf   = [v/1e3 for v in row_vals(ws_cf, 18, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.27
    ax.bar(x - w, cfo, w, color=NAVY, alpha=0.9, label="Operating Cash Flow (CFO)")
    ax.bar(x, capex, w, color=ORANGE, alpha=0.88, label="Organic CapEx (PP&E / Intang.)")
    ax.bar(x + w, fcf, w, color=TEAL, alpha=0.92, label="Organic Free Cash Flow (CFO - CapEx)")
    for i, v in enumerate(fcf):
        ax.text(i + w, v + 0.8, f"${v:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.axvline(2.5, color="#555555", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9.5)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(cfo)*1.18)
    ax.set_title("Figure 12 — Cash Generation Power: Operating Cash Flow, CapEx Discipline & Organic FCF", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_12_cfo_capex_and_fcf_generation.png", "FY2025 20-F, Cash Flow Statement tab [ASSUMPTION]")
    catalog.append(("chart_12_cfo_capex_and_fcf_generation.png", "Cash Flow & FCF", "Cash Flow Statement tab (FY23A–FY30E)"))

    # 13. chart_13_shareholder_returns_payout_policy.png (>40% CFFO Shareholder Return Policy)
    divs   = [-v/1e3 for v in row_vals(ws_cf, 23, ann_cols)]
    buyb   = [-v/1e3 for v in row_vals(ws_cf, 22, ann_cols)]
    payout = [v*100 for v in row_vals(ws_cf, 35, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x, divs, 0.54, color=NAVY, alpha=0.9, label="Ordinary Dividends Paid ($B)")
    ax1.bar(x, buyb, 0.54, bottom=divs, color=LTBLUE, alpha=0.9, label="Share Repurchases ($B)")
    for i, (d, b) in enumerate(zip(divs, buyb)):
        ax1.text(i, d + b + 0.45, f"${d+b:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, payout, color=RED, marker="o", lw=2.3, label="Total Shareholder Payout (% of CFFO)")
    ax2.axhline(40.0, color=GREEN, ls="--", lw=1.4, label="Policy Floor (>40% of CFFO)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(20, 75)
    ax2.set_ylabel("Shareholder Payout (% of CFFO)", fontsize=10, fontweight="bold", color=RED)
    ax1.axvline(2.5, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9.5)
    ax1.set_ylabel("Cash Returned to Shareholders ($B)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 22)
    ax1.set_title("Figure 13 — Disciplined Capital Allocation: Progressive Dividends + Buybacks (>40% CFFO Policy)", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.2, ncol=2)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_13_shareholder_returns_payout_policy.png", "FY2025 20-F, Cash Flow Statement tab [ASSUMPTION]")
    catalog.append(("chart_13_shareholder_returns_payout_policy.png", "Capital Allocation", "Cash Flow Statement tab (>40% CFFO policy)"))

    # 14. chart_14_scenario_ebitda_and_fcf_comparison.png (Bear / Base / Bull FY26E-FY30E EBITDA & Target Price)
    fc_lbls = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    fx = np.arange(5)
    eb_bear = [51.69, 35.82, 34.10, 35.63, 37.23]
    eb_base = [v/1e3 for v in row_vals(ws_is, 18, [6,7,8,9,10])]
    eb_bull = [61.90, 55.17, 55.75, 59.85, 63.95]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    ax1.fill_between(fx, eb_bear, eb_bull, color=LTBLUE, alpha=0.22)
    ax1.plot(fx, eb_bull, color=GREEN, marker="^", lw=2.2, label="Bull ($85/b Brent)")
    ax1.plot(fx, eb_base, color=NAVY, marker="o", lw=2.5, label="Base ($75/b Brent)")
    ax1.plot(fx, eb_bear, color=RED, marker="v", lw=2.2, label="Bear ($65/b Brent)")
    ax1.set_xticks(fx); ax1.set_xticklabels(fc_lbls, fontsize=9)
    ax1.set_ylabel("IFRS EBITDA ($ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(25, 72)
    ax1.set_title("IFRS EBITDA by Scenario ($B)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower left", fontsize=8.2, frameon=True, facecolor="white")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    sc_names = ["Bear Case\n(20% Prob.)", "Current Price\n(2026-11-27)", "Base Case\n(60% Prob.)", "Prob.-Weighted\nExpected", "Bull Case\n(20% Prob.)"]
    sc_vals  = [65.00, 85.83, 105.00, 107.77, 158.00]
    sc_cols  = [RED, GREY, NAVY, TEAL, GREEN]
    bars = ax2.bar(sc_names, sc_vals, color=sc_cols, width=0.56, alpha=0.9)
    ax2.axhline(85.83, color=DARK, ls=":", lw=1.1)
    for bar, v in zip(bars, sc_vals):
        ret = (v/85.83 - 1)*100
        lbl = f"${v:.0f}\n({ret:+.1f}%)" if abs(v-85.83) > 0.1 else f"${v:.2f}\n(Spot)"
        ax2.text(bar.get_x()+bar.get_width()/2, v + 3, lbl, ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax2.set_ylabel("Implied Share Price ($/share)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 182)
    ax2.set_title("Scenario Valuation Skew (+3.5:1 Upside/Downside)", fontsize=10.5, fontweight="bold")
    ax2.tick_params(axis="x", labelsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Analysis & Asymmetric Risk/Reward Profile", fontsize=11.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_14_scenario_ebitda_and_fcf_comparison.png", "Scenarios & Valuation Summary tabs [ASSUMPTION]")
    catalog.append(("chart_14_scenario_ebitda_and_fcf_comparison.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs (Case 1/2/3)"))

    # 15. chart_15_balance_sheet_net_debt_and_gearing.png
    nd_exl = [v/1e3 for v in row_vals(ws_bs, 48, all_cols)]
    nd_inc = [v/1e3 for v in row_vals(ws_bs, 47, all_cols)]
    gear   = [v*100 for v in row_vals(ws_bs, 49, all_cols)]
    bx = np.arange(len(bs_lbls))
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    w = 0.35
    ax1.bar(bx - w/2, nd_inc, w, color=NAVY, alpha=0.88, label="Net Debt — Incl. IFRS 16 Leases ($B)")
    ax1.bar(bx + w/2, nd_exl, w, color=LTBLUE, alpha=0.9, label="Net Debt — Ex-Leases ($B)")
    ax2 = ax1.twinx()
    ax2.plot(bx, gear, color=RED, marker="o", lw=2.3, label="Gearing Ratio Ex-Leases (%)")
    for i, g in enumerate(gear):
        ax2.text(i, g + 0.9, f"{g:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax1.axvline(3.5, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(bx); ax1.set_xticklabels(bs_lbls, fontsize=9)
    ax1.set_ylabel("Net Financial Debt ($ Billions)", fontsize=10, fontweight="bold")
    ax2.set_ylabel("Gearing Ratio Ex-Leases (%)", fontsize=10, fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_ylim(0, 38); ax2.set_ylim(0, 24)
    ax1.set_title("Figure 15 — Fortress Balance Sheet (Aa3 / A+): Net Debt & Gearing Deleveraging Trajectory", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_15_balance_sheet_net_debt_and_gearing.png", "FY2025 20-F, Q3 2026 6-K Table 91, Balance Sheet tab")
    catalog.append(("chart_15_balance_sheet_net_debt_and_gearing.png", "Balance Sheet & Credit", "Balance Sheet tab (Net Debt & Gearing)"))

    # 16. chart_16_perpetual_hybrid_notes_profile.png (Exact EUR 9,750M Perpetual Hybrid First-Call Schedule)
    call_yrs  = ["Apr 2027", "Jan 2028", "Feb 2030", "Sep 2030", "Feb 2031\n(New 2026)", "Jan 2033", "Nov 2034", "Jan 2037"]
    tranche_m = [1000, 1500, 1250, 1000, 1500, 1500, 1250, 750]
    coupons   = [2.000, 1.625, 4.120, 2.000, 3.790, 2.125, 4.500, 3.250]
    hx = np.arange(len(call_yrs))
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    bars = ax1.bar(hx, tranche_m, width=0.55, color=[NAVY if i != 4 else TEAL for i in range(len(hx))], alpha=0.9, label="Nominal Tranche (€ Millions)")
    for bar, v in zip(bars, tranche_m):
        ax1.text(bar.get_x()+bar.get_width()/2, v + 35, f"€{v:,}M", ha="center", fontsize=8.2, fontweight="bold", color=DARK)
    ax2 = ax1.twinx()
    ax2.plot(hx, coupons, color=ORANGE, marker="D", lw=2.3, label="Fixed EUR Coupon Rate (%)")
    ax2.axhline(2.925, color=RED, ls="--", lw=1.3, label="Weighted Avg EUR Coupon: 2.93%")
    for i, c in enumerate(coupons):
        ax2.text(i, c + 0.18, f"{c:.2f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax1.set_xticks(hx); ax1.set_xticklabels(call_yrs, fontsize=8.5)
    ax1.set_ylabel("Nominal Principal (€ Millions)", fontsize=10, fontweight="bold")
    ax2.set_ylabel("EUR Coupon Rate (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.set_ylim(0, 1950); ax2.set_ylim(0, 5.8)
    ax1.set_title("Figure 16 — Perpetual Subordinated Hybrid Notes (€9,750M / $11,085M Book) First-Call Ladder", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish_chart(fig, "chart_16_perpetual_hybrid_notes_profile.png", "FY2025 20-F Note 9 & Q3 2026 6-K Note 9 (Excl. €1.5B called Oct 6, 2026)")
    catalog.append(("chart_16_perpetual_hybrid_notes_profile.png", "Capital Structure Rigor", "FY2025 20-F Note 9 & Q3 2026 6-K Note 9"))

    # 17. chart_17_3tranche_wacc_breakdown.png
    we = float(ws_w["B25"].value)*100
    wd = float(ws_w["B26"].value)*100
    wp = float(ws_w["B27"].value)*100
    ke = float(ws_w["B10"].value)*100
    kd = float(ws_w["B16"].value)*100
    kp = float(ws_w["B18"].value)*100
    wacc_v = float(ws_w["B30"].value)*100
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    wedges, texts, autotexts = ax1.pie(
        [we, wd, wp],
        labels=[f"Common Equity\n$190.0B", f"Gross Debt\n$63.2B", f"Perpetual Hybrids\n$11.1B"],
        autopct="%1.1f%%", startangle=140, colors=[NAVY, LTBLUE, ORANGE],
        pctdistance=0.72, wedgeprops=dict(width=0.48, edgecolor="white", lw=1.8)
    )
    for t in autotexts:
        t.set_color("white"); t.set_fontweight("bold"); t.set_fontsize(9)
    ax1.set_title("3-Tranche Gross Capitalization ($264.2B)", fontsize=10.5, fontweight="bold")

    tr_lbls = ["Common Equity\n(Ke)", "Perpetual Hybrids\n(Kp, USD)", "Senior Debt\n(After-Tax Kd)", "3-Tranche\nUSD WACC"]
    tr_vals = [ke, kp, kd, wacc_v]
    tr_cols = [NAVY, ORANGE, LTBLUE, TEAL]
    bars = ax2.bar(tr_lbls, tr_vals, color=tr_cols, width=0.55, alpha=0.92)
    for bar, v in zip(bars, tr_vals):
        ax2.text(bar.get_x()+bar.get_width()/2, v + 0.25, f"{v:.2f}%", ha="center", fontweight="bold", fontsize=9.5)
    ax2.set_ylabel("Annual Cost of Capital (%)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 11.2)
    ax2.set_title("Component Costs & Resulting WACC (7.89%)", fontsize=10.5, fontweight="bold")
    ax2.tick_params(axis="x", labelsize=8.3)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — 3-Tranche Gross-Capitalization USD WACC Build (Rf 4.94%, Blume β 0.85, ERP 5.0%)", fontsize=11.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_17_3tranche_wacc_breakdown.png", "WACC tab, Yahoo Finance ^TNX (2026-11-27), Q3 2026 6-K")
    catalog.append(("chart_17_3tranche_wacc_breakdown.png", "Cost of Capital (WACC)", "WACC tab (3-tranche gross-cap build)"))

    # 18. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY ⭐ — float-safe fmt='.2f')
    wacc_ax = [float(ws_d.cell(r, 2).value)*100 for r in range(64, 69)]
    g_ax    = [float(ws_d.cell(63, c).value)*100 for c in range(3, 8)]
    mat = np.array([[float(ws_d.cell(r, c).value) for c in range(3, 8)] for r in range(64, 69)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.8, linecolor="white",
                cbar_kws={"label": "Implied Share Price ($/share)"}, ax=ax, annot_kws={"size": 10, "weight": "bold"})
    # Highlight center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("3-Tranche USD WACC", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 — DCF Perpetuity Sensitivity Matrix ($/share; Center = $118.34 vs. $85.83 Spot)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF tab (Live 5x5 SUMPRODUCT Sensitivity Grid, EOY Discounting)")
    catalog.append(("chart_28_dcf_sensitivity_heatmap.png", "Core Priority — DCF Sensitivity", "DCF tab 5x5 SUMPRODUCT grid"))

    # 19. chart_29_dcf_ev_to_equity_waterfall.png (Explicit Hybrid Notes + NCI Bridge Waterfall!)
    pv_ufcf = float(ws_d["B43"].value)/1e3
    pv_tv   = float(ws_d["B48"].value)/1e3
    ev_tot  = float(ws_d["B49"].value)/1e3
    debt_d  = -float(ws_d["C15"].value)/1e3
    hyb_d   = -float(ws_d["C16"].value)/1e3
    nci_d   = -float(ws_d["C17"].value)/1e3
    cash_a  = float(ws_d["C18"].value)/1e3
    eq_tot  = float(ws_d["B56"].value)/1e3

    wf_lbls = ["PV Explicit\nUFCFs", "PV Terminal\nValue (76%)", "Implied\nEV", "Less:\nGross Debt", "Less:\nPerp. Hybrids", "Less:\nNCI", "Plus:\nCash & STI", "Implied\nEquity"]
    wf_vals = [pv_ufcf, pv_tv, ev_tot, debt_d, hyb_d, nci_d, cash_a, eq_tot]
    bottoms = [0, pv_ufcf, 0, ev_tot + debt_d, ev_tot + debt_d + hyb_d, ev_tot + debt_d + hyb_d + nci_d, ev_tot + debt_d + hyb_d + nci_d, 0]
    heights = [pv_ufcf, pv_tv, ev_tot, -debt_d, -hyb_d, -nci_d, cash_a, eq_tot]
    wf_cols = [BLUE, LTBLUE, NAVY, RED, ORANGE, "#B91C1C", GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    wx = np.arange(len(wf_lbls))
    ax.bar(wx, heights, bottom=bottoms, width=0.58, color=wf_cols, alpha=0.92, edgecolor="white")
    for i, (val, b, h) in enumerate(zip(wf_vals, bottoms, heights)):
        y_txt = b + h + 6 if val >= 0 else b - 14
        sign_s = f"+${val:.1f}B" if i in (1, 6) else (f"-${abs(val):.1f}B" if val < 0 else f"${val:.1f}B")
        ax.text(i, y_txt, sign_s, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
    ax.set_xticks(wx); ax.set_xticklabels(wf_lbls, fontsize=8.5)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 345)
    ax.set_title("Figure 29 — DCF Perpetuity Valuation Bridge: Explicit Deduction of $11.1B Perpetual Hybrid Notes", fontsize=11.8, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_29_dcf_ev_to_equity_waterfall.png", "DCF tab & Q3 2026 Form 6-K Table 101 / Note 9 ($261.9B ÷ 2,213.5M shs = $118.34)")
    catalog.append(("chart_29_dcf_ev_to_equity_waterfall.png", "Valuation Bridge Waterfall", "DCF tab (Perpetuity Bridge incl. Hybrids & NCI)"))

    # 20. chart_30_comps_ev_ebitda_vs_fcf_yield.png (Peer Scatter: EV/EBITDA vs FCF Yield)
    p_tkrs, p_ev_eb, p_fcf_y, p_mcap = [], [], [], []
    for r in list(range(5, 15)) + [22]:
        tkr = ws_c.cell(r, 2).value
        ev_eb = float(ws_c.cell(r, 12).value)
        fcf_y = float(ws_c.cell(r, 15).value)*100
        mc    = float(ws_c.cell(r, 4).value)/1e3
        if tkr != "EQNR":  # Keep scatter readable; note EQNR 35.3% FCF yield outlier in caption
            p_tkrs.append(tkr); p_ev_eb.append(ev_eb); p_fcf_y.append(fcf_y); p_mcap.append(mc)
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for tkr, x_v, y_v, mc in zip(p_tkrs, p_fcf_y, p_ev_eb, p_mcap):
        is_tte = (tkr == "TTE")
        ax.scatter(x_v, y_v, s=max(mc*1.1, 70), color=RED if is_tte else (NAVY if tkr in ("XOM","CVX") else BLUE),
                   alpha=0.88 if is_tte else 0.72, edgecolors="black" if is_tte else "white", lw=1.8 if is_tte else 1.0, zorder=5 if is_tte else 3)
        dx, dy = (0.35, 0.25) if not is_tte else (0.35, -0.45)
        ax.text(x_v + dx, y_v + dy, f"{tkr} ({y_v:.1f}x)" if is_tte else tkr, fontsize=9 if is_tte else 8.5,
                fontweight="bold" if is_tte else "normal", color=RED if is_tte else DARK)
    ax.axhline(float(ws_c["L18"].value), color=GREY, ls="--", lw=1.1, label=f"10-Peer Median EV/EBITDA: {float(ws_c['L18'].value):.2f}x")
    ax.axvline(float(ws_c["O18"].value)*100, color=TEAL, ls=":", lw=1.2, label=f"10-Peer Median FCF Yield: {float(ws_c['O18'].value)*100:.1f}%")
    ax.set_xlabel("LTM Organic FCF Yield (%) — Higher = Cheaper Cash Generation", fontsize=10, fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_xlim(2.5, 17.5); ax.set_ylim(2.5, 9.8)
    ax.set_title("Figure 30 — Peer Relative Value Map: LTM EV/EBITDA vs. FCF Yield (Bubble = Market Cap)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_30_comps_ev_ebitda_vs_fcf_yield.png", "Comparable Companies tab (Nov 27, 2026; EQNR 2.0x / 35.3% outlier off-scale)")
    catalog.append(("chart_30_comps_ev_ebitda_vs_fcf_yield.png", "Peer Relative Value", "Comparable Companies tab"))

    # 21. chart_31_peer_multiples_benchmark.png (Horizontal Multiples Bar Chart: EV/EBITDA & EV/DACF)
    all_p = [(ws_c.cell(r, 2).value, float(ws_c.cell(r, 12).value), float(ws_c.cell(r, 13).value)) for r in list(range(5, 15)) + [22]]
    all_p.sort(key=lambda z: z[1])
    tkrs_s = [z[0] for z in all_p]
    eb_s   = [z[1] for z in all_p]
    da_s   = [z[2] for z in all_p]
    py = np.arange(len(tkrs_s))
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    h = 0.36
    ax.barh(py + h/2, eb_s, h, color=[RED if t=="TTE" else NAVY for t in tkrs_s], alpha=0.9, label="LTM EV / EBITDA (x)")
    ax.barh(py - h/2, da_s, h, color=[ORANGE if t=="TTE" else LTBLUE for t in tkrs_s], alpha=0.88, label="LTM EV / DACF (x)")
    ax.axvline(float(ws_c["L18"].value), color=NAVY, ls="--", lw=1.2, label=f"Peer Median EV/EBITDA ({float(ws_c['L18'].value):.2f}x)")
    for i, (ev_v, da_v) in enumerate(zip(eb_s, da_s)):
        ax.text(ev_v + 0.12, i + h/2, f"{ev_v:.2f}x", va="center", fontsize=8, fontweight="bold" if tkrs_s[i]=="TTE" else "normal")
        ax.text(da_v + 0.12, i - h/2, f"{da_v:.2f}x", va="center", fontsize=7.8, color="#444444")
    ax.set_yticks(py); ax.set_yticklabels(tkrs_s, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Enterprise Value Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_xlim(0, 10.6)
    ax.set_title("Figure 31 — Global Integrated Oil & Gas Peer Multiples: EV/EBITDA & EV/DACF (TTE Highlighted)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_31_peer_multiples_benchmark.png", "Comparable Companies tab (Yahoo Finance Close 2026-11-27)")
    catalog.append(("chart_31_peer_multiples_benchmark.png", "Peer Multiples Benchmark", "Comparable Companies tab (10 peers + TTE)"))

    # 22. chart_32_valuation_football_field.png (CORE PRIORITY ⭐)
    ff_methods, ff_lows, ff_mids, ff_highs = [], [], [], []
    for r in range(28, 21, -1):  # Bottom to top on horizontal bar
        ff_methods.append(ws_v.cell(r, 1).value.replace(" (NYSE: TTE)", "").replace(" (±50 bps WACC/g)", "\n(±50 bps WACC/g)").replace(" (±50 bps WACC, ±0.5x)", "\n(±50 bps WACC, ±0.5x)"))
        ff_lows.append(float(ws_v.cell(r, 2).value))
        ff_mids.append(float(ws_v.cell(r, 3).value))
        ff_highs.append(float(ws_v.cell(r, 4).value))
    curr_px = float(ws_v["D5"].value)
    tgt_px  = float(ws_v["B7"].value)
    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    fy = np.arange(len(ff_methods))
    f_cols = [GREY, LTBLUE, LTBLUE, BLUE, TEAL, NAVY, "#888888"]
    for i, (m, lo, mi, hi, colr) in enumerate(zip(ff_methods, ff_lows, ff_mids, ff_highs, f_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=colr, alpha=0.86, edgecolor="white")
        ax.scatter([mi], [i], color="white", edgecolors=DARK, s=42, zorder=5)
        ax.text(lo - 1.5, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
        ax.text(hi + 1.5, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)
    ax.axvline(curr_px, color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): ${curr_px:.2f}")
    ax.axvline(tgt_px, color=DARK, ls="-", lw=2.1, label=f"Blended 12M Target: ${tgt_px:.2f} (+22.3% | Buy)")
    ax.set_yticks(fy); ax.set_yticklabels(ff_methods, fontsize=9)
    ax.set_xlim(48, 162)
    ax.set_ylim(-0.6, len(ff_methods) - 0.1)
    ax.set_xlabel("Implied Equity Value per Share (USD)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 32 — TotalEnergies SE (NYSE: TTE) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=24)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.06), ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    finish_chart(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab (50% DCF Perp / 25% DCF Exit / 25% Comps)")
    catalog.append(("chart_32_valuation_football_field.png", "Core Priority — Valuation Football Field", "Valuation Summary tab"))

    # Verify every PNG via Pillow and write chart_index.txt
    lines = [
        "TOTALENERGIES SE (NYSE: TTE) — INSTITUTIONAL CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 88,
        f"Total Generated Charts: {len(catalog)}",
        "",
    ]
    for idx, (fname, sec, src) in enumerate(catalog, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:2d}. {fname} | {w_px}x{h_px}px ({kb:.0f} KB) | Section: {sec} | Source: {src}")

    lines += [
        "",
        "=" * 88,
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION COMPLIANCE):",
        "- SaaS / Subscription cohort charts (chart_19 Customer Acquisition, chart_20 Unit Economics / LTV-CAC, chart_23 R&D/S&M SaaS intensity) omitted as non-applicable to an integrated multi-energy oil, LNG, and power supermajor.",
        "- Precedent M&A multiples chart omitted because M&A is assigned 0% weight (TotalEnergies is a $190B French strategic major with near-zero takeover probability).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated and verified {len(catalog)} charts in {OUT_DIR}")
    for l in lines[5:5+len(catalog)]:
        print(" ", l)


if __name__ == "__main__":
    main()
