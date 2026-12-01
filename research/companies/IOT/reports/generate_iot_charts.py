#!/usr/bin/env python3
"""Generate 22 institutional 300 DPI PNG charts + chart_index.txt for Samsara Inc. (NYSE: IOT)."""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns

REPO = Path("/home/antigravity/edipal/equity-research")
IOT_DIR = REPO / "research/companies/IOT"
DATA_DIR = IOT_DIR / "data"
MODEL_XLSX = IOT_DIR / "models/IOT_Financial_Model_2026-11-30.xlsx"
CHART_DIR = IOT_DIR / "reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
AMBER = "#D97706"
CRIMSON = "#C00000"
GREEN = "#1E7E34"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "text.color": "#1A1A1A",
})


def save_fig(fig, fname: str, source: str) -> None:
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=7.5, style="italic", color=SLATE)
    fig.text(0.99, 0.008, "DRAFT — INTERNAL REVIEW ONLY", fontsize=7, style="italic", color="#888888", ha="right")
    fig.tight_layout(rect=[0.0, 0.03, 1.0, 0.96])
    fig.savefig(CHART_DIR / fname, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def load_series(ws, row: int, cols: list[int]) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (excluding LTM col 6 for clean annual time series!): C=3(FY24A), D=4(FY25A), E=5(FY26A), G=7..K=11(FY27E..FY31E)
    ANN_COLS = [3, 4, 5, 7, 8, 9, 10, 11]
    ANN_LBLS = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    x_ann = np.arange(len(ANN_LBLS))

    # Load market histories trimmed to 2026-11-27
    def read_hist(fname: str) -> pd.DataFrame:
        df = pd.read_csv(DATA_DIR / fname, index_col=0, parse_dates=True)
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)
        return df[df.index <= "2026-11-27"].copy()

    iot_h = read_hist("iot_price_history.csv")
    gspc_h = read_hist("gspc_price_history.csv")
    igv_h = read_hist("igv_price_history.csv")

    curr_px = float(ws_val["C5"].value)       # 40.12
    target_px = float(ws_val["C7"].value)     # 25.00
    target_raw = float(ws_val["C6"].value)    # 25.31
    wacc_val = float(ws_dcf["C19"].value)     # 0.1107
    tg_val = float(ws_dcf["C20"].value)       # 0.0325

    index_entries = []

    # -------------------------------------------------------------------------
    # 1. chart_01_stock_price_performance.png (Page 1 Cover Stock Chart)
    # -------------------------------------------------------------------------
    h1y = iot_h[iot_h.index >= "2025-11-27"].copy()
    iot_h["DMA50"] = iot_h["Close"].rolling(50).mean()
    iot_h["DMA200"] = iot_h["Close"].rolling(200).mean()
    h1y["DMA50"] = iot_h.loc[h1y.index, "DMA50"]
    h1y["DMA200"] = iot_h.loc[h1y.index, "DMA200"]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 3.55), gridspec_kw={"height_ratios": [3.4, 1]}, sharex=True)
    ax1.plot(h1y.index, h1y["Close"], color=NAVY, lw=2.0, label=f"IOT Close (${curr_px:.2f})")
    ax1.plot(h1y.index, h1y["DMA50"], color=AMBER, lw=1.2, ls="--", label="50-Day MA")
    ax1.plot(h1y.index, h1y["DMA200"], color=SLATE, lw=1.2, ls=":", label="200-Day MA")
    ax1.axhline(target_px, color=CRIMSON, lw=1.5, ls="-.", label=f"12M Target Price (${target_px:.2f}, SELL)")
    ax1.fill_between(h1y.index, target_px, h1y["Close"], where=(h1y["Close"] > target_px), color=CRIMSON, alpha=0.06)
    ax1.set_title("Samsara Inc. (NYSE: IOT) — 1-Year Price Action vs. Moving Averages & 12M Target", fontsize=11.0, fontweight="bold", color=NAVY, pad=6)
    ax1.set_ylabel("Share Price ($)", fontsize=9.0)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", fontsize=7.8, frameon=True, ncol=2)
    ax1.set_ylim(18, 54)
    ax1.annotate(f"Close: ${curr_px:.2f} (Nov 27)", xy=(h1y.index[-1], curr_px), xytext=(-115, 22),
                 textcoords="offset points", fontsize=8.0, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=NAVY, alpha=0.9),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))

    ax2.bar(h1y.index, h1y["Volume"] / 1e6, color=LT_BLUE, alpha=0.7, width=1.2)
    ax2.set_ylabel("Vol (M)", fontsize=8.5)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (Nov 27, 2026 Close) & Analyst Estimates [ASSUMPTION].")
    index_entries.append(("chart_01_stock_price_performance.png", "Figure 1: Samsara Inc. (NYSE: IOT) — 1-Year Daily Stock Price, Moving Averages & 12M Target"))

    # -------------------------------------------------------------------------
    # 2. chart_02_relative_performance_indexed.png (3-Year Relative Return)
    # -------------------------------------------------------------------------
    start3 = "2023-11-27"
    p_iot = iot_h.loc[iot_h.index >= start3, "Close"]
    p_sp = gspc_h.loc[gspc_h.index >= start3, "Close"]
    p_igv = igv_h.loc[igv_h.index >= start3, "Close"]
    rel = pd.concat([p_iot.rename("IOT"), p_sp.rename("SP500"), p_igv.rename("IGV")], axis=1).dropna()
    rel = rel / rel.iloc[0] * 100.0

    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    ax.plot(rel.index, rel["IOT"], color=NAVY, lw=2.2, label=f"Samsara (IOT): {rel['IOT'].iloc[-1]-100:+.1f}%")
    ax.plot(rel.index, rel["SP500"], color=SLATE, lw=1.6, ls="--", label=f"S&P 500 (^GSPC): {rel['SP500'].iloc[-1]-100:+.1f}%")
    ax.plot(rel.index, rel["IGV"], color=AMBER, lw=1.6, ls="-.", label=f"Software ETF (IGV): {rel['IGV'].iloc[-1]-100:+.1f}%")
    ax.axhline(100, color="#999999", lw=0.8)
    ax.set_title("3-Year Relative Total Return Performance (Indexed = 100, Nov 2023–Nov 2026)", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("Indexed Value (Nov 27, 2023 = 100)", fontsize=9.5)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", fontsize=9, frameon=True)
    save_fig(fig, "chart_02_relative_performance_indexed.png", "Yahoo Finance Daily Closing Prices through Nov 27, 2026.")
    index_entries.append(("chart_02_relative_performance_indexed.png", "Figure 2: 3-Year Relative Performance — IOT vs. S&P 500 & IGV Software ETF"))

    # -------------------------------------------------------------------------
    # 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY ⭐)
    # -------------------------------------------------------------------------
    sub_rev = load_series(ws_rev, 16, ANN_COLS)
    oth_rev = load_series(ws_rev, 18, ANN_COLS)
    tot_rev = load_series(ws_rev, 12, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.stackplot(x_ann, sub_rev, oth_rev, labels=["Subscription Revenue (Connected Operations Platform, ~98% Mix)", "Other Revenue (Replacement Hardware & Prof. Services, ~2%)"],
                 colors=[NAVY, AMBER], alpha=0.88)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.text(2.55, max(tot_rev) * 0.92, "Forecast [ASSUMPTION] →", fontsize=8.5, style="italic", color=SLATE)
    for i, tot in enumerate(tot_rev):
        ax.text(x_ann[i], tot + 95, f"${tot:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("Revenue ($ Millions)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(tot_rev) * 1.16)
    ax.set_title("Revenue by Type — Subscription Platform vs. Other Revenue (FY24A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2026 Form 10-K Note 7 (SEC filings do not disaggregate product-line revenue) & Analyst Base Model [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue Disaggregation — Subscription Platform vs. Other Revenue (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY ⭐)
    # -------------------------------------------------------------------------
    us_rev = load_series(ws_rev, 6, ANN_COLS)
    intl_rev = load_series(ws_rev, 9, ANN_COLS)
    intl_mix = [i / t * 100 for i, t in zip(intl_rev, tot_rev)]

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.bar(x_ann, us_rev, width=0.58, color=NAVY, label="United States Revenue ($M)")
    ax.bar(x_ann, intl_rev, width=0.58, bottom=us_rev, color=LT_BLUE, label="International Revenue — Europe, Canada & Mexico ($M)")
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    for i, (u, it, tot, im) in enumerate(zip(us_rev, intl_rev, tot_rev, intl_mix)):
        ax.text(x_ann[i], tot + 85, f"${tot:,.0f}M\n({im:.1f}% Intl)", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("Revenue ($ Millions)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(tot_rev) * 1.22)
    ax.set_title("Revenue by Geography — Accelerating International Mix Expansion (FY24A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2026 Form 10-K Note 14, Q2 FY2027 10-Q Note 12 & Analyst Base Model [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Revenue by Geography — United States vs. International Mix (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # 5. chart_05_arr_and_nnarr_trajectory.png
    # -------------------------------------------------------------------------
    arr_vals = load_series(ws_rev, 24, ANN_COLS)
    nnarr_vals = load_series(ws_rev, 26, ANN_COLS)
    arr_gr = [v * 100 for v in load_series(ws_rev, 25, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    bars1 = ax1.bar(x_ann - 0.18, arr_vals, width=0.36, color=NAVY, label="Ending ARR ($M)")
    bars2 = ax1.bar(x_ann + 0.18, nnarr_vals, width=0.36, color=LT_BLUE, label="Net New ARR ($M)")
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    for i, (a, n) in enumerate(zip(arr_vals, nnarr_vals)):
        ax1.text(x_ann[i] - 0.18, a + 80, f"${a/1000:.2f}B", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)
        ax1.text(x_ann[i] + 0.18, n + 70, f"${n:,.0f}M", ha="center", fontsize=7.0, color=BLUE)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ANN_LBLS, fontsize=9)
    ax1.set_ylabel("ARR / Net New ARR ($ Millions)", fontsize=9.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, max(arr_vals) * 1.22)

    ax2 = ax1.twinx()
    ax2.plot(x_ann, arr_gr, color=AMBER, marker="o", lw=2.2, label="ARR YoY Growth (%)")
    ax2.set_ylabel("ARR YoY Growth (%)", fontsize=9.5, color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 50)
    ax2.grid(False)
    for i, g in enumerate(arr_gr):
        ax2.text(x_ann[i], g + 1.8, f"{g:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=AMBER)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True)
    ax1.set_title("Annual Recurring Revenue (ARR), Net New ARR & Growth Deceleration (FY24A–FY31E)", fontsize=11.2, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_05_arr_and_nnarr_trajectory.png", "FY25/FY26 Form 10-K, Q2 FY27 8-K ($2.125B Q2 FY27 ARR) & Analyst Model [ASSUMPTION].")
    index_entries.append(("chart_05_arr_and_nnarr_trajectory.png", "Figure 5: Ending ARR, Net New ARR (NNARR) & YoY Growth Trajectory (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # 6. chart_06_enterprise_customer_expansion.png
    # -------------------------------------------------------------------------
    cust_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    cust_lbls = ["FY24A", "FY25A", "FY26A", "Q2 FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xc = np.arange(len(cust_lbls))
    cust_cnt = load_series(ws_rev, 27, cust_cols)
    avg_arr = load_series(ws_rev, 30, cust_cols)

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    ax1.bar(xc, cust_cnt, width=0.55, color=NAVY, label="Customers > $100K ARR (Count)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for i, c in enumerate(cust_cnt):
        ax1.text(xc[i], c + 180, f"{c:,.0f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.set_xticks(xc)
    ax1.set_xticklabels(cust_lbls, fontsize=8.5)
    ax1.set_ylabel("$100K+ ARR Enterprise Customers", fontsize=9.5)
    ax1.set_ylim(0, max(cust_cnt) * 1.2)

    ax2 = ax1.twinx()
    ax2.plot(xc, avg_arr, color=GREEN, marker="s", lw=2.0, label="Implied Avg ARR / $100K+ Customer ($K)")
    ax2.set_ylabel("Implied Avg ARR ($ Thousands)", fontsize=9.5, color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}K"))
    ax2.set_ylim(250, 500)
    ax2.grid(False)
    for i, a in enumerate(avg_arr):
        ax2.text(xc[i], a + 10, f"${a:,.0f}K", ha="center", fontsize=7.5, fontweight="bold", color=GREEN)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True)
    ax1.set_title("Enterprise Penetration — $100K+ ARR Customers & Average Account Size (FY24A–FY31E)", fontsize=11.2, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_06_enterprise_customer_expansion.png", "FY26 10-K, Q2 FY27 10-Q (3,605 $100K+ Customers; >$500M ARR from $1M+ cohort) & Analyst Model [ASSUMPTION].")
    index_entries.append(("chart_06_enterprise_customer_expansion.png", "Figure 6: $100K+ ARR Enterprise Customer Expansion & Average ARR per Account"))

    # -------------------------------------------------------------------------
    # 7. chart_07_quarterly_revenue_momentum.png
    # -------------------------------------------------------------------------
    q_lbls = ["Q1\nFY25", "Q2\nFY25", "Q3\nFY25", "Q4\nFY25", "Q1\nFY26", "Q2\nFY26", "Q3\nFY26", "Q4\nFY26", "Q1\nFY27", "Q2\nFY27", "Q3 FY27\nGuide"]
    q_rev = [280.7, 300.2, 322.0, 346.3, 366.9, 391.5, 416.0, 444.3, 478.8, 508.4, 515.0]
    q_yoy = [37.4, 36.9, 35.6, 25.3, 30.7, 30.4, 29.2, 28.3, 30.5, 29.9, 23.8]  # Q3 FY27 guide $515M / $416.0M = +23.8%
    xq = np.arange(len(q_lbls))

    fig, ax1 = plt.subplots(figsize=(8.2, 4.2))
    bar_cols = [NAVY] * 10 + [AMBER]
    ax1.bar(xq, q_rev, width=0.58, color=bar_cols, label="Quarterly Revenue ($M)")
    for i, r in enumerate(q_rev):
        ax1.text(xq[i], r + 12, f"${r:.0f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY if i < 10 else AMBER)
    ax1.set_xticks(xq)
    ax1.set_xticklabels(q_lbls, fontsize=8)
    ax1.set_ylabel("Quarterly Revenue ($M)", fontsize=9.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 620)

    ax2 = ax1.twinx()
    ax2.plot(xq, q_yoy, color=CRIMSON, marker="o", lw=2.0, label="YoY Revenue Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, color=CRIMSON)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(10, 48)
    ax2.grid(False)
    for i, g in enumerate(q_yoy):
        ax2.text(xq[i], g + 1.5, f"{g:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=CRIMSON)
    ax2.annotate("Q3 Guide Deceleration\n(-600 bps vs Q2!)", xy=(10, 23.8), xytext=(7.2, 14),
                 fontsize=8, fontweight="bold", color=CRIMSON, arrowprops=dict(arrowstyle="->", color=CRIMSON))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True)
    ax1.set_title("Quarterly Revenue & YoY Growth Cadence (Q1 FY25A–Q3 FY27 Midpoint Guide)", fontsize=11.2, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_07_quarterly_revenue_momentum.png", "Samsara Form 10-Q/10-K Filings & Q2 FY27 Earnings Release Guidance ($514M–$516M, Sep 3, 2026).")
    index_entries.append(("chart_07_quarterly_revenue_momentum.png", "Figure 7: Quarterly Revenue & YoY Growth Trajectory Including Q3 FY27 Guidance Deceleration"))

    # -------------------------------------------------------------------------
    # 8. chart_08_gross_margin_and_opex_leverage.png
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in load_series(ws_is, 10, ANN_COLS)]
    rd = [v * 100 for v in load_series(ws_is, 12, ANN_COLS)]
    sm = [v * 100 for v in load_series(ws_is, 14, ANN_COLS)]
    ga = [v * 100 for v in load_series(ws_is, 16, ANN_COLS)]

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.plot(x_ann, gm, color=NAVY, marker="o", lw=2.4, label="GAAP Gross Margin (%)")
    ax.plot(x_ann, sm, color=CRIMSON, marker="s", lw=2.0, label="GAAP S&M (% of Rev)")
    ax.plot(x_ann, rd, color=BLUE, marker="^", lw=1.8, label="GAAP R&D (% of Rev)")
    ax.plot(x_ann, ga, color=AMBER, marker="d", lw=1.8, label="GAAP G&A (% of Rev)")
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    for i in (0, 2, 3, 7):
        ax.text(x_ann[i], gm[i] + 2.0, f"{gm[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x_ann[i], sm[i] + 1.8, f"{sm[i]:.1f}%", ha="center", fontsize=7.5, color=CRIMSON)
        ax.text(x_ann[i], rd[i] + 1.5, f"{rd[i]:.1f}%", ha="center", fontsize=7.5, color=BLUE)
        ax.text(x_ann[i], ga[i] - 3.5, f"{ga[i]:.1f}%", ha="center", fontsize=7.5, color=AMBER)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("% of Consolidated Revenue", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 92)
    ax.set_title("Gross Margin Expansion & GAAP Operating Expense Leverage (FY24A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.legend(loc="center right", fontsize=8.2, frameon=True)
    save_fig(fig, "chart_08_gross_margin_and_opex_leverage.png", "FY2026 Form 10-K & Analyst Base Model (D&A and SBC embedded in GAAP functional lines) [ASSUMPTION].")
    index_entries.append(("chart_08_gross_margin_and_opex_leverage.png", "Figure 8: GAAP Gross Margin & Functional Operating Expense Leverage (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # 9. chart_09_gaap_vs_nongaap_ebit_chasm.png
    # -------------------------------------------------------------------------
    gaap_ebit_m = [v * 100 for v in load_series(ws_is, 21, ANN_COLS)]
    ng_ebit_m = [v * 100 for v in load_series(ws_is, 41, ANN_COLS)]

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.plot(x_ann, ng_ebit_m, color=BLUE, marker="o", lw=2.4, label="Management Non-GAAP Operating Margin (%)")
    ax.plot(x_ann, gaap_ebit_m, color=CRIMSON, marker="s", lw=2.4, label="GAAP Operating Margin (SBC Fully Expensed, %)")
    ax.fill_between(x_ann, gaap_ebit_m, ng_ebit_m, color=CRIMSON, alpha=0.12, label="SBC & Equity Payroll Tax Spread (~11–20% of Rev)")
    ax.axhline(0, color="#333333", lw=1.0)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    for i, (g, ng) in enumerate(zip(gaap_ebit_m, ng_ebit_m)):
        ax.text(x_ann[i], ng + 2.2, f"{ng:.1f}%", ha="center", fontsize=8, fontweight="bold", color=BLUE)
        ax.text(x_ann[i], g - 4.2, f"{g:.1f}%", ha="center", fontsize=8, fontweight="bold", color=CRIMSON)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("Operating Margin (% of Revenue)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(-44, 42)
    ax.set_title("The SBC Chasm — GAAP vs. Management Non-GAAP Operating Margin (FY24A–FY31E)", fontsize=11.2, fontweight="bold", color=NAVY)
    ax.legend(loc="lower right", fontsize=8.2, frameon=True)
    save_fig(fig, "chart_09_gaap_vs_nongaap_ebit_chasm.png", "FY2026 Form 10-K, Q4 FY26 & Q2 FY27 Form 8-K Reconciliations & Analyst Base Model [ASSUMPTION].")
    index_entries.append(("chart_09_gaap_vs_nongaap_ebit_chasm.png", "Figure 9: The SBC Chasm — GAAP vs. Management Non-GAAP Operating Margin (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # 10. chart_10_sbc_expense_and_dilution_bridge.png
    # -------------------------------------------------------------------------
    sbc_d = load_series(ws_is, 37, ANN_COLS)
    sbc_p = [v * 100 for v in load_series(ws_is, 38, ANN_COLS)]
    dil_sh = load_series(ws_is, 32, ANN_COLS)

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    ax1.bar(x_ann, sbc_d, width=0.52, color=CRIMSON, alpha=0.82, label="GAAP Stock-Based Compensation ($M)")
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    for i, (s, sp) in enumerate(zip(sbc_d, sbc_p)):
        ax1.text(x_ann[i], s + 12, f"${s:.0f}M\n({sp:.1f}%)", ha="center", fontsize=7.5, fontweight="bold", color=CRIMSON)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ANN_LBLS, fontsize=9)
    ax1.set_ylabel("Stock-Based Compensation ($M)", fontsize=9.5, color=CRIMSON)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 560)

    ax2 = ax1.twinx()
    ax2.plot(x_ann, dil_sh, color=NAVY, marker="o", lw=2.2, label="Weighted-Avg Diluted Shares (M)")
    ax2.set_ylabel("Diluted Share Count (Millions)", fontsize=9.5, color=NAVY)
    ax2.set_ylim(480, 690)
    ax2.grid(False)
    for i in (0, 2, 3, 7):
        ax2.text(x_ann[i], dil_sh[i] + 10, f"{dil_sh[i]:.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True)
    ax1.set_title("Stock-Based Compensation Expense ($M & % Rev) & Share Dilution Trajectory (FY24A–FY31E)", fontsize=11.0, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_10_sbc_expense_and_dilution_bridge.png", "FY2026 Form 10-K, Q2 FY27 10-Q Note 10 ($659.7M unrecognized RSU SBC) & Analyst Base Model [ASSUMPTION].")
    index_entries.append(("chart_10_sbc_expense_and_dilution_bridge.png", "Figure 10: Stock-Based Compensation Expense & Diluted Share Count Progression (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # 11. chart_11_rule_of_40_gaap_vs_nongaap.png
    # -------------------------------------------------------------------------
    r40_ng = [v * 100 for v in load_series(ws_is, 45, ANN_COLS)]
    r40_gaap = [v * 100 for v in load_series(ws_is, 44, ANN_COLS)]
    r40_econ = [v * 100 for v in load_series(ws_is, 46, ANN_COLS)]

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    w = 0.25
    ax.bar(x_ann - w, r40_ng, width=w, color=BLUE, label="Management Non-GAAP Rule of 40 (Rev Gr + Non-GAAP EBIT %)")
    ax.bar(x_ann, r40_gaap, width=w, color=NAVY, label="GAAP Operating Rule of 40 (Rev Gr + GAAP EBIT %)")
    ax.bar(x_ann + w, r40_econ, width=w, color=AMBER, label="Economic FCF ex-SBC Rule of 40 (Rev Gr + Econ FCF %)")
    ax.axhline(40, color=CRIMSON, lw=1.5, ls="--", label="Institutional Rule of 40 Benchmark (40%)")
    ax.axvline(2.5, color=SLATE, ls=":", lw=1.0)
    for i in (0, 2, 3, 7):
        ax.text(x_ann[i] - w, r40_ng[i] + 1.2, f"{r40_ng[i]:.0f}%", ha="center", fontsize=7.5, fontweight="bold", color=BLUE)
        ax.text(x_ann[i], r40_gaap[i] + 1.2, f"{r40_gaap[i]:.0f}%", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
        ax.text(x_ann[i] + w, r40_econ[i] + 1.2, f"{r40_econ[i]:.0f}%", ha="center", fontsize=7.5, fontweight="bold", color=AMBER)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("Rule of 40 Score (%)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 62)
    ax.set_title("Rule of 40 Comparison — Non-GAAP Illusion vs. GAAP & Economic FCF Reality", fontsize=11.2, fontweight="bold", color=NAVY)
    ax.legend(loc="upper right", fontsize=7.5, frameon=True)
    save_fig(fig, "chart_11_rule_of_40_gaap_vs_nongaap.png", "FY2026 Form 10-K, Q2 FY27 8-K & Analyst Base Model [ASSUMPTION].")
    index_entries.append(("chart_11_rule_of_40_gaap_vs_nongaap.png", "Figure 11: Rule of 40 Reality Check — Management Non-GAAP vs. GAAP EBIT vs. Economic FCF ex-SBC"))

    # -------------------------------------------------------------------------
    # 12. chart_12_fcf_vs_economic_fcf_ex_sbc.png
    # -------------------------------------------------------------------------
    fcf_vals = load_series(ws_cf, 32, ANN_COLS)
    econ_fcf = load_series(ws_cf, 34, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.bar(x_ann - 0.18, fcf_vals, width=0.36, color=NAVY, label="GAAP Levered FCF (CFO - CapEx, Adds Back SBC)")
    ax.bar(x_ann + 0.18, econ_fcf, width=0.36, color=[CRIMSON if v < 0 else GREEN for v in econ_fcf], label="True Economic FCF ex-SBC (GAAP FCF - SBC)")
    ax.axhline(0, color="#333333", lw=1.0)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    for i, (f, ef) in enumerate(zip(fcf_vals, econ_fcf)):
        ax.text(x_ann[i] - 0.18, f + (25 if f >= 0 else -55), f"${f:,.0f}", ha="center", fontsize=7.4, fontweight="bold", color=NAVY)
        ax.text(x_ann[i] + 0.18, ef + (25 if ef >= 0 else -55), f"${ef:,.0f}", ha="center", fontsize=7.4, fontweight="bold", color=CRIMSON if ef < 0 else GREEN)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("Free Cash Flow ($ Millions)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(-350, 1450)
    ax.set_title("Cash Flow Quality — GAAP Levered FCF vs. Economic FCF After SBC (FY24A–FY31E)", fontsize=11.2, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    save_fig(fig, "chart_12_fcf_vs_economic_fcf_ex_sbc.png", "FY2026 Form 10-K Cash Flow Statement & Analyst Base Model [ASSUMPTION].")
    index_entries.append(("chart_12_fcf_vs_economic_fcf_ex_sbc.png", "Figure 12: Cash Flow Quality — GAAP Levered FCF vs. True Economic FCF ex-SBC (FY24A–FY31E)"))

    # -------------------------------------------------------------------------
    # 13. chart_13_balance_sheet_liquidity_and_rpo.png
    # -------------------------------------------------------------------------
    bs_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    bs_lbls = ["FY24A", "FY25A", "FY26A", "Q2 FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xb = np.arange(len(bs_lbls))
    cash_st = load_series(ws_bs, 41, bs_cols)
    lt_inv = load_series(ws_bs, 15, bs_cols)
    rpo_s = load_series(ws_rev, 31, bs_cols)

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    ax1.bar(xb, cash_st, width=0.52, color=NAVY, label="Cash & Short-Term Investments ($M)")
    ax1.bar(xb, lt_inv, width=0.52, bottom=cash_st, color=LT_BLUE, label="Long-Term AFS Fixed-Income Investments ($M)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for i, (c, l) in enumerate(zip(cash_st, lt_inv)):
        ax1.text(xb[i], c + l + 120, f"${(c+l)/1000:.2f}B", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(xb)
    ax1.set_xticklabels(bs_lbls, fontsize=8.2)
    ax1.set_ylabel("Total Cash & Marketable Securities ($M)", fontsize=9.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 6200)

    ax2 = ax1.twinx()
    ax2.plot(xb, rpo_s, color=AMBER, marker="o", lw=2.2, label="Remaining Performance Obligations (RPO, $M)")
    ax2.set_ylabel("RPO Backlog ($M)", fontsize=9.5, color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, 10500)
    ax2.grid(False)
    for i in (0, 3, 4, 8):
        ax2.text(xb[i], rpo_s[i] + 300, f"${rpo_s[i]/1000:.2f}B", ha="center", fontsize=7.8, fontweight="bold", color=AMBER)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True)
    ax1.set_title("Debt-Free Liquidity Fortress ($0 Debt) & Contracted RPO Backlog (FY24A–FY31E)", fontsize=11.2, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_13_balance_sheet_liquidity_and_rpo.png", "FY26 10-K, Q2 FY27 10-Q Note 3 & Note 7 ($1.33B Liquidity, $4.29B RPO) & Analyst Model [ASSUMPTION].")
    index_entries.append(("chart_13_balance_sheet_liquidity_and_rpo.png", "Figure 13: Debt-Free Cash & Marketable Securities vs. Remaining Performance Obligations"))

    # -------------------------------------------------------------------------
    # 14. chart_14_connected_device_and_commissions_wc.png
    # -------------------------------------------------------------------------
    wc_cols = [3, 4, 5, 6]
    wc_lbls = ["FY24A", "FY25A", "FY26A", "Q2 FY27A"]
    xwc = np.arange(len(wc_lbls))
    conn_tot = [ws_bs.cell(11, c).value + ws_bs.cell(18, c).value for c in wc_cols]
    comm_tot = [ws_bs.cell(12, c).value + ws_bs.cell(19, c).value for c in wc_cols]
    defr_tot = [ws_bs.cell(26, c).value + ws_bs.cell(29, c).value for c in wc_cols]

    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    w = 0.25
    ax.bar(xwc - w, defr_tot, width=w, color=GREEN, label="Total Deferred Revenue (Liability — Customer Prepayments)")
    ax.bar(xwc, conn_tot, width=w, color=NAVY, label="Capitalized Connected Device Costs (5Y Amortized Asset)")
    ax.bar(xwc + w, comm_tot, width=w, color=AMBER, label="Capitalized Deferred Commissions (5Y Amortized Asset)")
    for i in range(len(wc_lbls)):
        ax.text(xwc[i] - w, defr_tot[i] + 18, f"${defr_tot[i]:.0f}M", ha="center", fontsize=8, fontweight="bold", color=GREEN)
        ax.text(xwc[i], conn_tot[i] + 18, f"${conn_tot[i]:.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xwc[i] + w, comm_tot[i] + 18, f"${comm_tot[i]:.0f}M", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax.set_xticks(xwc)
    ax.set_xticklabels(wc_lbls, fontsize=9.5)
    ax.set_ylabel("Balance Sheet Carrying Value ($M)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 1020)
    ax.set_title("Hardware-Enabled SaaS Contract Accounting — Deferred Revenue vs. Capitalized Costs", fontsize=11.0, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    save_fig(fig, "chart_14_connected_device_and_commissions_wc.png", "FY2025/FY2026 Form 10-K & Q2 FY2027 Form 10-Q Consolidated Balance Sheets.")
    index_entries.append(("chart_14_connected_device_and_commissions_wc.png", "Figure 14: Contract Accounting — Deferred Revenue vs. Capitalized Device Costs & Commissions"))

    # -------------------------------------------------------------------------
    # 15. chart_15_scenario_revenue_and_ebit.png
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(Case = 1, 25% Prob)", "Base Case\n(Case = 2, 50% Prob)", "Bull Case\n(Case = 3, 25% Prob)"]
    sc_rev31 = [3262.1, 4097.4, 4731.9]
    sc_ebit31 = [12.5, 20.0, 24.5]
    sc_tgt = [15.88, 25.31, 34.98]
    xs = np.arange(3)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
    cols_sc = [CRIMSON, NAVY, GREEN]
    ax1.bar(xs, sc_rev31, width=0.52, color=cols_sc)
    for i, r in enumerate(sc_rev31):
        ax1.text(xs[i], r + 110, f"${r:,.0f}M\n({sc_ebit31[i]:.1f}% EBIT)", ha="center", fontsize=8, fontweight="bold", color=cols_sc[i])
    ax1.set_xticks(xs)
    ax1.set_xticklabels(["Bear", "Base", "Bull"], fontsize=9.5)
    ax1.set_ylabel("FY2031E Revenue ($M)", fontsize=9.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 5800)
    ax1.set_title("FY2031E Revenue & GAAP EBIT Margin", fontsize=10.5, fontweight="bold", color=NAVY)

    ax2.bar(xs, sc_tgt, width=0.52, color=cols_sc)
    ax2.axhline(curr_px, color="#333333", ls="--", lw=1.4, label=f"Current Price (${curr_px:.2f})")
    for i, t in enumerate(sc_tgt):
        ax2.text(xs[i], t + 1.1, f"${t:.2f}\n({(t/curr_px-1)*100:+.1f}%)", ha="center", fontsize=8, fontweight="bold", color=cols_sc[i])
    ax2.set_xticks(xs)
    ax2.set_xticklabels(["Bear\n(25% Wt)", "Base\n(50% Wt)", "Bull\n(25% Wt)"], fontsize=9)
    ax2.set_ylabel("Blended Implied Fair Value ($/sh)", fontsize=9.5)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, 48)
    ax2.legend(loc="upper left", fontsize=8, frameon=True)
    ax2.set_title("Blended Fair Value vs. Current ($40.12)", fontsize=10.5, fontweight="bold", color=NAVY)
    fig.suptitle("Bear / Base / Bull Scenario Analysis (Prob-Weighted Value: $25.37/sh)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_15_scenario_revenue_and_ebit.png", "Samsara Integrated Financial Model (Scenarios & Valuation Summary Tabs) [ASSUMPTION].")
    index_entries.append(("chart_15_scenario_revenue_and_ebit.png", "Figure 15: Bear / Base / Bull Scenario Comparison — FY31E Scale, Margins & Blended Fair Value"))

    # -------------------------------------------------------------------------
    # 16. chart_16_10y_dcf_ufcf_and_pv_waterfall.png
    # -------------------------------------------------------------------------
    dcf_cols = list(range(3, 13))
    dcf_lbls = [f"FY{y}E" for y in range(27, 37)]
    xd = np.arange(10)
    ufcfs = load_series(ws_dcf, 36, dcf_cols)
    pvs = load_series(ws_dcf, 40, dcf_cols)

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.bar(xd - 0.18, ufcfs, width=0.36, color=NAVY, label="Undiscounted UFCF (Zero SBC Add-Back, $M)")
    ax.bar(xd + 0.18, pvs, width=0.36, color=LT_BLUE, label=f"EOY Present Value @ {wacc_val*100:.2f}% WACC ($M)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax.text(4.6, max(ufcfs) * 0.92, "Years 6–10 Fade →", fontsize=8.5, style="italic", color=SLATE)
    for i in (0, 2, 4, 7, 9):
        ax.text(xd[i] - 0.18, ufcfs[i] + 30, f"${ufcfs[i]:,.0f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
        ax.text(xd[i] + 0.18, pvs[i] + 30, f"${pvs[i]:,.0f}", ha="center", fontsize=7.5, color=BLUE)
    ax.set_xticks(xd)
    ax.set_xticklabels(dcf_lbls, fontsize=8.5)
    ax.set_ylabel("Unlevered Free Cash Flow ($M)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(ufcfs) * 1.18)
    ax.set_title(f"10-Year DCF Explicit UFCF & Present Value (PV Explicit: $3.60B | PV TV: $6.81B = 65.4% EV)", fontsize=10.8, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    save_fig(fig, "chart_16_10y_dcf_ufcf_and_pv_waterfall.png", "Samsara Financial Model (DCF Tab — SBC Fully Expensed, EOY Discounting) [ASSUMPTION].")
    index_entries.append(("chart_16_10y_dcf_ufcf_and_pv_waterfall.png", "Figure 16: 10-Year Explicit UFCF (Zero SBC Add-Back) & EOY Present Value Profile"))

    # -------------------------------------------------------------------------
    # 17. chart_17_dcf_ev_to_equity_bridge.png
    # -------------------------------------------------------------------------
    pv_exp = float(ws_dcf["C44"].value)
    pv_tv_p = float(ws_dcf["C46"].value)
    ev_p = float(ws_dcf["C47"].value)
    cash_st_v = float(ws_dcf["C16"].value)
    lt_inv_v = float(ws_dcf["C17"].value)
    eq_p = float(ws_dcf["C52"].value)

    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    steps = ["PV Explicit\n10Y UFCF", "PV Terminal\nValue (g=3.25%)", "Implied\nEV", "+ Cash &\nST Inv.", "+ LT Fixed\nIncome Inv.", "Implied\nEquity Value"]
    vals = [pv_exp, pv_tv_p, ev_p, cash_st_v, lt_inv_v, eq_p]
    bottoms = [0, pv_exp, 0, ev_p, ev_p + cash_st_v, 0]
    b_colors = [BLUE, LT_BLUE, NAVY, GREEN, "#4CAF50", AMBER]
    xb2 = np.arange(len(steps))
    ax.bar(xb2, vals, bottom=bottoms, width=0.55, color=b_colors, edgecolor="#333333", lw=0.6)
    for i, (v, b) in enumerate(zip(vals, bottoms)):
        top = b + v
        lbl = f"${v:,.0f}M" if i != 5 else f"${v:,.0f}M\n(${ws_dcf['C54'].value:.2f}/sh)"
        ax.text(xb2[i], top + 280, lbl, ha="center", fontsize=8.2, fontweight="bold", color=NAVY if i != 5 else AMBER)
    ax.set_xticks(xb2)
    ax.set_xticklabels(steps, fontsize=8.5)
    ax.set_ylabel("Valuation ($ Millions)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, eq_p * 1.24)
    ax.set_title("DCF Perpetuity Growth Enterprise-to-Equity Valuation Bridge (611.35M TSM Diluted Shares)", fontsize=11.0, fontweight="bold", color=NAVY)
    save_fig(fig, "chart_17_dcf_ev_to_equity_bridge.png", "Samsara Financial Model (DCF Tab) & Q2 FY27 10-Q Balance Sheet (Zero Financial Debt) [ASSUMPTION].")
    index_entries.append(("chart_17_dcf_ev_to_equity_bridge.png", "Figure 17: DCF Perpetuity Enterprise-to-Equity Valuation Bridge ($19.20/sh Base)"))

    # -------------------------------------------------------------------------
    # 18. chart_18_peers_ev_ntm_rev_vs_growth.png
    # -------------------------------------------------------------------------
    p_tkrs, p_gr, p_mult = [], [], []
    for r in range(6, 16):
        p_tkrs.append(ws_comp.cell(r, 2).value)
        p_gr.append(float(ws_comp.cell(r, 10).value) * 100)
        p_mult.append(float(ws_comp.cell(r, 16).value))
    iot_gr = float(ws_comp.cell(23, 10).value) * 100
    iot_mult = float(ws_comp.cell(23, 16).value)

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    # Fit OLS excluding extreme outlier NET (27x) so industrial/SaaS slope is informative, plus show all peers!
    mask = [t != "NET" for t in p_tkrs]
    gx = np.array([g for g, m in zip(p_gr, mask) if m])
    my = np.array([v for v, m in zip(p_mult, mask) if m])
    slope, intercept = np.polyfit(gx, my, 1)
    x_line = np.linspace(5, 42, 50)
    ax.plot(x_line, slope * x_line + intercept, color=SLATE, ls="--", lw=1.3, label="Peer Regression Trend (ex-NET outlier)")

    ax.scatter(p_gr, p_mult, s=70, color=BLUE, edgecolors=NAVY, zorder=4, label="Vertical/Industrial & Cloud SaaS Peers")
    ax.scatter([iot_gr], [iot_mult], s=140, color=CRIMSON, marker="*", edgecolors="black", zorder=5, label=f"Samsara (IOT): {iot_gr:.1f}% Gr, {iot_mult:.1f}x EV/NTM")
    for t, g, m in zip(p_tkrs, p_gr, p_mult):
        dy = 0.7 if t not in ("TYL", "NOW") else -1.2
        ax.annotate(t, (g, m), xytext=(4, dy * 6), textcoords="offset points", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.annotate("IOT ($40.12)", (iot_gr, iot_mult), xytext=(-62, 10), textcoords="offset points", fontsize=8.8, fontweight="bold", color=CRIMSON)
    ax.set_xlabel("LTM Revenue Growth (%)", fontsize=9.5)
    ax.set_ylabel("EV / NTM Revenue Multiple (x)", fontsize=9.5)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
    ax.set_xlim(4, 43)
    ax.set_ylim(0, 30)
    ax.set_title("Relative Valuation — EV / NTM Revenue vs. LTM Revenue Growth (10 Peers + IOT)", fontsize=11.2, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    save_fig(fig, "chart_18_peers_ev_ntm_rev_vs_growth.png", "Yahoo Finance Closing Prices (Nov 27, 2026) & Samsara Comparable Companies Tab.")
    index_entries.append(("chart_18_peers_ev_ntm_rev_vs_growth.png", "Figure 18: Peer Valuation Regression — EV / NTM Revenue vs. LTM Revenue Growth"))

    # -------------------------------------------------------------------------
    # 19. chart_19_peers_margin_and_fcf_benchmark.png
    # -------------------------------------------------------------------------
    all_tkrs = p_tkrs + ["IOT"]
    all_ebm = [float(ws_comp.cell(r, 12).value) * 100 for r in range(6, 16)] + [float(ws_comp.cell(23, 12).value) * 100]
    all_fcfm = [float(ws_comp.cell(r, 13).value) * 100 for r in range(6, 16)] + [float(ws_comp.cell(23, 13).value) * 100]
    order = np.argsort(all_fcfm)
    s_tkrs = [all_tkrs[i] for i in order]
    s_ebm = [all_ebm[i] for i in order]
    s_fcfm = [all_fcfm[i] for i in order]
    yp = np.arange(len(s_tkrs))

    fig, ax = plt.subplots(figsize=(8.2, 4.6))
    ax.barh(yp - 0.18, s_fcfm, height=0.35, color=[CRIMSON if t == "IOT" else NAVY for t in s_tkrs], label="LTM FCF Margin (%)")
    ax.barh(yp + 0.18, s_ebm, height=0.35, color=[AMBER if t == "IOT" else LT_BLUE for t in s_tkrs], label="LTM GAAP EBITDA Margin (%)")
    ax.axvline(float(ws_comp["M19"].value) * 100, color=NAVY, ls="--", lw=1.0, label=f"Peer Median FCF Margin ({ws_comp['M19'].value*100:.1f}%)")
    ax.set_yticks(yp)
    ax.set_yticklabels(s_tkrs, fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Margin (% of LTM Revenue)", fontsize=9.5)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Peer Cash Generation & GAAP EBITDA Margin Benchmark (IOT Lowest FCF Margin)", fontsize=11.0, fontweight="bold", color=NAVY)
    ax.legend(loc="lower right", fontsize=8, frameon=True)
    save_fig(fig, "chart_19_peers_margin_and_fcf_benchmark.png", "Yahoo Finance LTM Financials (Nov 27, 2026) & Samsara Q2 FY27 10-Q.")
    index_entries.append(("chart_19_peers_margin_and_fcf_benchmark.png", "Figure 19: Peer Operating Quality Benchmark — LTM FCF Margin & GAAP EBITDA Margin"))

    # -------------------------------------------------------------------------
    # 20. chart_20_reverse_dcf_implied_hurdle.png
    # -------------------------------------------------------------------------
    base_r36 = float(ws_dcf["L25"].value)
    bull_r36 = 8285.26
    mkt_r36 = float(ws_val["G33"].value)
    base_u36 = float(ws_dcf["L36"].value)
    bull_u36 = 2211.39
    mkt_u36 = float(ws_val["C32"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
    cats = ["Base Case\n(14.8% CAGR)", "Bull Case\n(17.7% CAGR)", "Market-Implied\n@ $40.12 (27.6%)"]
    x3 = np.arange(3)
    c3 = [NAVY, GREEN, CRIMSON]
    ax1.bar(x3, [base_r36 / 1000, bull_r36 / 1000, mkt_r36 / 1000], width=0.52, color=c3)
    for i, v in enumerate([base_r36 / 1000, bull_r36 / 1000, mkt_r36 / 1000]):
        ax1.text(x3[i], v + 0.45, f"${v:.2f}B", ha="center", fontsize=8.8, fontweight="bold", color=c3[i])
    ax1.set_xticks(x3)
    ax1.set_xticklabels(cats, fontsize=8.2)
    ax1.set_ylabel("FY2036E Revenue ($ Billions)", fontsize=9.5)
    ax1.set_ylim(0, 22)
    ax1.set_title("Required FY2036E Revenue ($B)", fontsize=10.5, fontweight="bold", color=NAVY)

    ax2.bar(x3, [base_u36 / 1000, bull_u36 / 1000, mkt_u36 / 1000], width=0.52, color=c3)
    for i, v in enumerate([base_u36 / 1000, bull_u36 / 1000, mkt_u36 / 1000]):
        ax2.text(x3[i], v + 0.12, f"${v:.2f}B", ha="center", fontsize=8.8, fontweight="bold", color=c3[i])
    ax2.set_xticks(x3)
    ax2.set_xticklabels(["Base Case\n(FY36E UFCF)", "Bull Case\n(FY36E UFCF)", "Market-Implied\n(2.88x Base!)"], fontsize=8.2)
    ax2.set_ylabel("FY2036E Unlevered FCF ($ Billions)", fontsize=9.5)
    ax2.set_ylim(0, 5.2)
    ax2.set_title("Required FY2036E UFCF (Ex-SBC, $B)", fontsize=10.5, fontweight="bold", color=NAVY)
    fig.suptitle("Reverse DCF Diagnostic — Perfection Priced Into $40.12 ($23.20B EV)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_20_reverse_dcf_implied_hurdle.png", "Samsara Financial Model (Valuation Summary Tab — Reverse DCF at 11.07% WACC, 3.25% g) [ASSUMPTION].")
    index_entries.append(("chart_20_reverse_dcf_implied_hurdle.png", "Figure 20: Reverse DCF Diagnostic — Market-Implied FY36E Revenue & UFCF vs. Base/Bull"))

    # -------------------------------------------------------------------------
    # 21. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY ⭐ — float fmt!)
    # -------------------------------------------------------------------------
    wacc_lbls = [f"{ws_dcf.cell(r, 2).value*100:.2f}%" for r in range(60, 65)]
    tg_lbls = [f"{ws_dcf.cell(59, c).value*100:.2f}%" for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(60, 65)])

    fig, ax = plt.subplots(figsize=(7.6, 4.4))
    sns.heatmap(mat, annot=True, fmt=".2f", cmap="RdYlGn", center=20.0,
                xticklabels=tg_lbls, yticklabels=wacc_lbls,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    # Highlight Base Center Cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold")
    ax.set_title(f"DCF Perpetuity Sensitivity Matrix ($/sh) — Base: ${mat[2,2]:.2f} vs. Current: ${curr_px:.2f}", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Samsara Financial Model (DCF Tab — Live 5x5 Matrix, SBC Expensed) [ASSUMPTION].")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 21: DCF Perpetuity Sensitivity Heatmap — WACC vs. Terminal Growth Rate ($/sh)"))

    # -------------------------------------------------------------------------
    # 22. chart_32_valuation_football_field.png (CORE PRIORITY ⭐)
    # -------------------------------------------------------------------------
    ff_rows = [
        ("52-Week Trading Range\n(0% Wt — Ref Only)", float(ws_val["C18"].value), float(ws_val["D18"].value), float(ws_val["E18"].value), LIGHT_GREY),
        ("Trading Comps — EV/NTM Rev\n(25% Wt: 6.3x – 8.0x – 9.5x)", float(ws_val["C17"].value), float(ws_val["D17"].value), float(ws_val["E17"].value), LT_BLUE),
        ("DCF — Exit Multiple\n(25% Wt: 16x – 18x – 20x EBITDA)", float(ws_val["C16"].value), float(ws_val["D16"].value), float(ws_val["E16"].value), BLUE),
        ("DCF — Perpetuity Growth\n(50% Wt: 11.07% WACC, 3.25% g)", float(ws_val["C15"].value), float(ws_val["D15"].value), float(ws_val["E15"].value), NAVY),
        ("Blended 12M Fair Value\n(50% / 25% / 25% Weighted)", float(ws_val["C20"].value), float(ws_val["D20"].value), float(ws_val["E20"].value), AMBER),
    ]
    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    yff = np.arange(len(ff_rows))
    for i, (lbl, lo, ba, hi, col_c) in enumerate(ff_rows):
        ax.barh(yff[i], hi - lo, left=lo, height=0.48, color=col_c, alpha=0.88, edgecolor="#333333", lw=0.7)
        ax.plot(ba, yff[i], marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lo - 0.7, yff[i], f"${lo:.2f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color="#333333")
        ax.text(hi + 0.7, yff[i], f"${hi:.2f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color="#333333")

    ax.axvline(curr_px, color=CRIMSON, ls="--", lw=1.8, label=f"Current Price: ${curr_px:.2f} (Nov 27, 2026)")
    ax.axvline(target_px, color=GREEN, ls="-.", lw=1.8, label=f"12M Target Price: ${target_px:.2f} (-37.7%, SELL)")
    ax.set_yticks(yff)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.5, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per Diluted Share ($)", fontsize=9.5)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(10, 56)
    ax.set_title("Samsara Inc. (NYSE: IOT) — Valuation Football Field Summary ($/sh)", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.legend(loc="upper right", fontsize=8.3, frameon=True)
    save_fig(fig, "chart_32_valuation_football_field.png", "Samsara Financial Model (Valuation Summary Tab) & Yahoo Finance (Nov 27, 2026) [ASSUMPTION].")
    index_entries.append(("chart_32_valuation_football_field.png", "Figure 22: Valuation Football Field — Multi-Methodology Range vs. Current ($40.12) & Target ($25.00)"))

    # Write chart_index.txt
    idx_lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "Samsara Inc. (NYSE: IOT) — Chart Index (Report Date: 2026-11-30 | Market Close: 2026-11-27)",
        f"Total Charts Generated: {len(index_entries)} (300 DPI PNG)",
        "=" * 95,
    ]
    for fn, cap in index_entries:
        idx_lines.append(f"{fn:48s} | {cap}")
    idx_lines.extend([
        "=" * 95,
        "Omission / Disclosure Notes (No-Fabrication Rule):",
        "- Product-line dollar revenue splits (Video-Based Safety vs. Vehicle Telematics vs. Equipment Monitoring) are not disaggregated in Samsara's Form 10-K/10-Q; chart_03 accurately presents disclosed Subscription vs. Other Revenue (Note 7).",
        "- Individual country revenue splits outside the U.S. are not disclosed (no single foreign country >10% of revenue); chart_04 presents disclosed U.S. vs. International revenue (Note 14).",
        "- Precedent M&A transactions are omitted as a valuation weight (0%) given 84.4% Class B founder super-voting control and organic strategy.",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(index_entries)} charts at 300 DPI + chart_index.txt successfully!")


if __name__ == "__main__":
    main()
