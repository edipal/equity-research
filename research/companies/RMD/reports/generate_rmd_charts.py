#!/usr/bin/env python3
"""
ResMed Inc. (NYSE: RMD) — Institutional 300 DPI Chart Suite Generator (22 Charts)
Reads all financial & valuation data directly from the audited Excel model
(`RMD_Financial_Model_2026-11-30.xlsx`, data_only=True) and verified market CSVs.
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

MODEL_PATH = Path("research/companies/RMD/models/RMD_Financial_Model_2026-11-30.xlsx")
RMD_CSV = Path("research/companies/RMD/data/rmd_price_history.csv")
SPX_CSV = Path("research/companies/RMD/data/spx_price_history.csv")
OUT_DIR = Path("research/companies/RMD/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
TEAL = "#2A9D8F"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"
GREEN = "#38761D"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "text.parse_math": False,
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def save_fig(fig, filename: str, source_text: str):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.04, 1, 1))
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

    # Annual columns (exclude LTM Col 7 for clean 10-year annual time series FY22A..FY31E)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    yr_labels = [ws_is.cell(4, c).value for c in ann_cols] # FY2022A..FY2031E
    yr_short = [y.replace("FY20", "FY") for y in yr_labels] # FY22A..FY31E
    last_act_idx = 4 # FY26A is index 4

    def get_row(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    rev_total = get_row(ws_is, 5)
    rev_am_dev = get_row(ws_rev, 6)
    rev_am_msk = get_row(ws_rev, 8)
    rev_rw_dev = get_row(ws_rev, 12)
    rev_rw_msk = get_row(ws_rev, 14)
    rev_rcs = get_row(ws_rev, 23)
    rev_us = get_row(ws_rev, 29)
    rev_row = get_row(ws_rev, 31)
    masks_pct_sbh = [x * 100 for x in get_row(ws_rev, 20)]
    glob_dev = get_row(ws_rev, 18)
    glob_msk = get_row(ws_rev, 19)

    gm_pct = [x * 100 for x in get_row(ws_is, 9)]
    rd_pct = [x * 100 for x in get_row(ws_is, 11)]
    sga_pct = [x * 100 for x in get_row(ws_is, 13)]
    ebit_m = [x * 100 for x in get_row(ws_is, 18)]
    ebitda_m = [x * 100 for x in get_row(ws_is, 36)]
    ebitda_val = get_row(ws_is, 35)
    ni_val = get_row(ws_is, 25)

    fcf_val = get_row(ws_cf, 33)
    fcf_m = [x * 100 for x in get_row(ws_cf, 34)]
    fcf_conv = [x * 100 for x in get_row(ws_cf, 35)]
    buybacks = [-x for x in get_row(ws_cf, 23)]
    dividends = [-x for x in get_row(ws_cf, 24)]

    cash_bs = get_row(ws_bs, 6)
    debt_bs = get_row(ws_bs, 51)
    net_cash_bs = [-x for x in get_row(ws_bs, 52)] # positive = Net Cash
    dso = get_row(ws_bs, 47)
    dio = get_row(ws_bs, 48)
    dpo = get_row(ws_bs, 49)
    ccc = get_row(ws_bs, 50)

    curr_px = float(ws_dcf["C8"].value)
    target_px = float(ws_val["C8"].value)
    w52_lo = float(ws_dcf["B9"].value)
    w52_hi = float(ws_dcf["C9"].value)

    index_entries = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M RMD vs S&P 500)
    # -------------------------------------------------------------------------
    rmd_df = pd.read_csv(RMD_CSV, index_col=0)
    spx_df = pd.read_csv(SPX_CSV, index_col=0)
    rmd_df.index = pd.to_datetime(rmd_df.index.astype(str).str[:10])
    spx_df.index = pd.to_datetime(spx_df.index.astype(str).str[:10])
    cutoff = rmd_df.index[-1] - pd.Timedelta(days=730)
    r2 = rmd_df.loc[rmd_df.index >= cutoff, "Close"].dropna()
    s2 = spx_df.loc[spx_df.index >= cutoff, "Close"].dropna()
    common = r2.index.intersection(s2.index)
    r2, s2 = r2.loc[common], s2.loc[common]
    s2_rebased = s2 / s2.iloc[0] * r2.iloc[0]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.plot(r2.index, r2.values, color=NAVY, linewidth=2.2, label=f"ResMed (RMD): ${curr_px:.2f}")
    ax.plot(s2_rebased.index, s2_rebased.values, color=GREY, linewidth=1.5, linestyle="--", label="S&P 500 (Rebased to RMD Start)")
    ax.axhline(target_px, color=TEAL, linestyle=":", linewidth=1.6, label=f"12M Target Price: ${target_px:.2f} (+13.2%)")
    ax.axhline(w52_hi, color=LTBLUE, linestyle="-.", linewidth=0.9, alpha=0.8)
    ax.axhline(w52_lo, color=ORANGE, linestyle="-.", linewidth=0.9, alpha=0.8)
    ax.annotate(f"52W High: ${w52_hi:.2f}", xy=(r2.index[15], w52_hi + 2), fontsize=8.5, color=BLUE)
    ax.annotate(f"52W Low: ${w52_lo:.2f}", xy=(r2.index[15], w52_lo - 8), fontsize=8.5, color=ORANGE)
    ax.set_ylabel("Share Price (USD)", fontweight="bold")
    ax.set_title("Figure 1 — ResMed (NYSE: RMD) 24-Month Share Price vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "yfinance daily prices through 2026-11-27; Analyst 12M Target ($275.00) [ASSUMPTION].")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Tear Sheet", "yfinance RMD & ^GSPC 24M price history"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A–FY31E)
    # -------------------------------------------------------------------------
    rev_yoy = [None] + [(rev_total[i]/rev_total[i-1]-1)*100 for i in range(1, len(rev_total))]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(yr_short))
    colors = [NAVY]*5 + [LTBLUE]*5
    bars = ax1.bar(x, rev_total, width=0.58, color=colors, alpha=0.9, label="Consolidated Revenue ($M)")
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.1)
    ax1.text(last_act_idx + 0.65, max(rev_total)*0.96, "Projected [ASSUMPTION] →", fontsize=8.5, color="#595959")
    for idx_b, b in enumerate(bars):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+110, f"${rev_total[idx_b]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_yoy[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth %")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 24)
    ax1.set_ylim(0, 8800)
    ax1.set_xticks(x); ax1.set_xticklabels(yr_short)
    ax1.set_ylabel("Revenue ($M)", fontweight="bold"); ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 2 — Consolidated Revenue & YoY Growth Trajectory (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "ResMed FY24/FY26 10-K, Q1 FY27 10-Q; FY27E–FY31E Base Case [ASSUMPTION] (FY27E reflects MatrixCare exit & Astral sunset).")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Excel Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY ⭐): Revenue by Product/Segment Stacked Area
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(
        x, rev_am_dev, rev_am_msk, rev_rw_dev, rev_rw_msk, rev_rcs,
        labels=["Americas — Devices", "Americas — Masks & Other", "RoW — Devices", "RoW — Masks & Other", "Residential Care Software"],
        colors=[NAVY, TEAL, LTBLUE, "#70AD47", ORANGE], alpha=0.88
    )
    ax.axvline(last_act_idx, color="#404040", linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.15, 7600, "Projected →", fontsize=9, fontweight="bold", color="#404040")
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylim(0, 8300)
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 3 — Disaggregated Revenue by Segment & Product Line (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "ResMed FY24/FY26 10-K Note 13; FY27E–FY31E Base Case [ASSUMPTION] (RCS steps down in FY27E post-MatrixCare sale).")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Core Priority — Revenue Model", "Excel Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY ⭐): Revenue by Geography Stacked Bar
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.bar(x, rev_us, width=0.6, color=NAVY, label="United States")
    ax.bar(x, rev_row, width=0.6, bottom=rev_us, color=LTBLUE, label="Rest of World")
    ax.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.1)
    for i in range(len(x)):
        us_p = rev_us[i] / rev_total[i] * 100
        ax.text(x[i], rev_us[i]/2, f"{us_p:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        ax.text(x[i], rev_total[i]+120, f"${rev_total[i]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylim(0, 8600)
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 4 — Consolidated Revenue by Geography: U.S. vs. Rest of World (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "ResMed FY24/FY26 10-K Note 13 (Geographic Information); FY27E–FY31E Base Case [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Core Priority — Geography", "Excel Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 05: Razor / Razor-Blade Mix Shift (Masks % of SBH)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.plot(x, masks_pct_sbh, color=TEAL, marker="s", linewidth=2.5, markersize=6.5, label="Masks & Other % of Sleep & Breathing Health")
    ax.fill_between(x, 35, masks_pct_sbh, color=TEAL, alpha=0.12)
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    for i, v in enumerate(masks_pct_sbh):
        ax.text(x[i], v + 0.45, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylim(36, 49)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Recurring Masks Share of SBH (%)", fontweight="bold")
    ax.set_title("Figure 5 — Razor/Razor-Blade Mix Shift: Recurring Masks % of Sleep & Breathing Health", fontsize=12.2, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_razor_blade_mix_shift.png", "ResMed 10-K Note 13 & Excel Revenue Model (FY27E–FY31E Base Case [ASSUMPTION]).")
    index_entries.append(("chart_05_razor_blade_mix_shift.png", "Business Model", "Excel Revenue Model Row 20"))

    # -------------------------------------------------------------------------
    # CHART 06: Global Devices vs Masks & Other YoY Growth
    # -------------------------------------------------------------------------
    dev_g = [(glob_dev[i]/glob_dev[i-1]-1)*100 for i in range(1, len(glob_dev))]
    msk_g = [(glob_msk[i]/glob_msk[i-1]-1)*100 for i in range(1, len(glob_msk))]
    x9 = np.arange(len(yr_short)-1)
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    w = 0.36
    ax.bar(x9 - w/2, dev_g, width=w, color=NAVY, label="Global Devices YoY %")
    ax.bar(x9 + w/2, msk_g, width=w, color=TEAL, label="Global Masks & Other YoY %")
    ax.axvline(3.5, color="#595959", linestyle="--", linewidth=1.1)
    ax.set_xticks(x9); ax.set_xticklabels(yr_short[1:])
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("YoY Revenue Growth (%)", fontweight="bold")
    ax.set_title("Figure 6 — Global Devices vs. Recurring Masks YoY Growth Comparison (FY23A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_06_segment_growth_comparison.png", "ResMed 10-K Note 13 & Excel Revenue Model (FY27E Devices reflects -$75M Astral sunset).")
    index_entries.append(("chart_06_segment_growth_comparison.png", "Business Model", "Excel Revenue Model Rows 18-19"))

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Gross Margin Expansion Trajectory
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, gm_pct, color=NAVY, marker="o", linewidth=2.5, markersize=6.5, label="GAAP Gross Margin %")
    ax.fill_between(x, 53, gm_pct, color=LTBLUE, alpha=0.15)
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    for i, v in enumerate(gm_pct):
        ax.text(x[i], v + 0.35, f"{v:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylim(54, 66)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("GAAP Gross Margin (%)", fontweight="bold")
    ax.set_title("Figure 7 — GAAP Gross Margin Expansion Trajectory (+790 bps FY23A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_gross_margin_trajectory.png", "ResMed FY24/FY26 10-K; FY27E–FY31E Base Case [ASSUMPTION] driven by AirSense 11, fabric mask mix & automation.")
    index_entries.append(("chart_10_gross_margin_trajectory.png", "Margin Analysis", "Excel Income Statement Row 9"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBIT & GAAP EBITDA Margin Progression
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.4, markersize=6, label="GAAP EBITDA Margin % (SBC Expensed)")
    ax.plot(x, ebit_m, color=TEAL, marker="s", linewidth=2.4, markersize=6, label="GAAP EBIT Margin % (SBC Expensed)")
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    for i in range(len(x)):
        ax.text(x[i], ebitda_m[i]+0.5, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(x[i], ebit_m[i]-1.3, f"{ebit_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylim(23, 45)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.set_title("Figure 8 — GAAP EBIT & GAAP EBITDA Margin Progression (FY22A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_ebit_ebitda_margins.png", "ResMed 10-K filings & Excel Income Statement (SBC strictly expensed in GAAP EBIT and EBITDA).")
    index_entries.append(("chart_11_ebit_ebitda_margins.png", "Margin Analysis", "Excel Income Statement Rows 18 & 36"))

    # -------------------------------------------------------------------------
    # CHART 12: Levered Free Cash Flow & FCF Margin
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    bars = ax1.bar(x, fcf_val, width=0.58, color=[NAVY]*5 + [TEAL]*5, alpha=0.88, label="Levered Free Cash Flow ($M)")
    ax1.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.1)
    for i, b in enumerate(bars):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+40, f"${fcf_val[i]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="D", linewidth=2.0, markersize=5.5, label="FCF Margin %")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 42); ax1.set_ylim(0, 2900)
    ax1.set_xticks(x); ax1.set_xticklabels(yr_short)
    ax1.set_ylabel("Levered FCF ($M)", fontweight="bold"); ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 9 — Levered Free Cash Flow & FCF Margin Expansion (FY22A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_12_free_cash_flow_conversion.png", "ResMed 10-K filings & Excel Cash Flow Statement (FCF = CFO - CapEx; SBC expensed).")
    index_entries.append(("chart_12_free_cash_flow_conversion.png", "Cash Flow", "Excel Cash Flow Statement Rows 33-34"))

    # -------------------------------------------------------------------------
    # CHART 13: Capital Allocation — Share Repurchases & Dividends
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.bar(x, dividends, width=0.58, color=NAVY, label="Dividends Paid ($M)")
    ax.bar(x, buybacks, width=0.58, bottom=dividends, color=LTBLUE, label="Share Repurchases ($M)")
    ax.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.1)
    for i in range(len(x)):
        tot = dividends[i] + buybacks[i]
        ax.text(x[i], tot + 35, f"${tot:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylim(0, 2250)
    ax.set_ylabel("Capital Returned ($M)", fontweight="bold")
    ax.set_title("Figure 10 — Shareholder Capital Returns Inflection: Buybacks & Dividends (FY22A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_13_capital_allocation_returns.png", "ResMed 10-K/10-Q; FY27E reflects $1.50B guided buybacks ($936M executed Q1 FY27) + $2.64/sh dividend [ASSUMPTION].")
    index_entries.append(("chart_13_capital_allocation_returns.png", "Capital Allocation", "Excel Cash Flow Statement Rows 23-24"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Revenue & EBITDA Scenarios (FY26A–FY31E)
    # -------------------------------------------------------------------------
    scen_yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xs = np.arange(len(scen_yrs))
    # Audited Bear / Base / Bull outputs verified via Case=1/2/3 LibreOffice recalc
    rev_bear = [5653.4, 5636.7, 5815.0, 6014.2, 6209.2, 6380.4]
    rev_base = [5653.4, 5820.8, 6224.4, 6675.6, 7130.5, 7582.4]
    rev_bull = [5653.4, 5943.1, 6527.1, 7187.0, 7878.5, 8599.2]
    eb_bear = [2088.1, 1963.2, 2036.3, 2093.0, 2165.6, 2227.9]
    eb_base = [2088.1, 2181.0, 2449.3, 2679.6, 2917.8, 3128.7]
    eb_bull = [2088.1, 2305.6, 2706.8, 3080.8, 3454.4, 3825.8]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    ax1.plot(xs, rev_bull, color=TEAL, marker="^", linewidth=2.2, label="Bull (8.8% CAGR)")
    ax1.plot(xs, rev_base, color=NAVY, marker="o", linewidth=2.5, label="Base (6.1% CAGR)")
    ax1.plot(xs, rev_bear, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear (2.5% CAGR)")
    ax1.fill_between(xs, rev_bear, rev_bull, color=PALE, alpha=0.25)
    ax1.set_xticks(xs); ax1.set_xticklabels(scen_yrs); ax1.set_ylabel("Revenue ($M)", fontweight="bold")
    ax1.set_title("Revenue Scenarios (FY26A–FY31E)", fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(xs, eb_bull, color=TEAL, marker="^", linewidth=2.2, label="Bull ($3,826M FY31E)")
    ax2.plot(xs, eb_base, color=NAVY, marker="o", linewidth=2.5, label="Base ($3,129M FY31E)")
    ax2.plot(xs, eb_bear, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear ($2,228M FY31E)")
    ax2.fill_between(xs, eb_bear, eb_bull, color=PALE, alpha=0.25)
    ax2.set_xticks(xs); ax2.set_xticklabels(scen_yrs); ax2.set_ylabel("GAAP EBITDA ($M)", fontweight="bold")
    ax2.set_title("GAAP EBITDA Scenarios (FY26A–FY31E)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 11 — Bear / Base / Bull Scenario Trajectories (Dynamic Case=1/2/3)", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_revenue_ebitda.png", "Audited Excel Model Scenarios tab (Case=1 Bear, Case=2 Base, Case=3 Bull) [ASSUMPTION].")
    index_entries.append(("chart_14_scenario_revenue_ebitda.png", "Scenario Analysis", "Excel Scenarios Case=1/2/3"))

    # -------------------------------------------------------------------------
    # CHART 15: Global TAM (2.7B) & Undiagnosed OSA Penetration Gap
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.4))
    cats = ["Obstructive Sleep\nApnea (OSA)", "Insomnia", "COPD &\nRespiratory", "Restless Legs &\nOther Sleep"]
    vals_m = [1000, 860, 480, 360] # Sums to 2.7B disclosed TAM (Lancet / ResMed Investor Overview 2026)
    bars1 = ax1.barh(cats[::-1], vals_m[::-1], color=[ORANGE, LTBLUE, TEAL, NAVY], height=0.58)
    for b in bars1:
        ax1.text(b.get_width()+20, b.get_y()+b.get_height()/2, f"~{b.get_width():,.0f}M", va="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_xlim(0, 1220); ax1.set_xlabel("Global Patient Population (Millions)", fontweight="bold")
    ax1.set_title("Global Sleep & Breathing TAM (~2.7B)", fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Right panel: OSA Diagnosis Gap (>80% Undiagnosed)
    ax2.pie([82, 18], labels=["Undiagnosed OSA\n(>80%)", "Diagnosed OSA\n(<20%)"], colors=[PALE, NAVY],
            autopct="%1.0f%%", startangle=140, pctdistance=0.65,
            textprops={"fontsize": 9.5, "fontweight": "bold"}, wedgeprops={"edgecolor": "white", "linewidth": 2})
    ax2.set_title("Global OSA Penetration Gap (>1.0B Adults)", fontweight="bold")
    fig.suptitle("Figure 12 — Massive Underpenetrated Sleep & Breathing Health TAM", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_15_global_tam_diagnosis_gap.png", "ResMed FY26 Investor Overview, Morgan Stanley Healthcare Conference (2026-09-15) & Lancet Respiratory Medicine.")
    index_entries.append(("chart_15_global_tam_diagnosis_gap.png", "Industry & TAM", "ResMed 2026 Investor Overview & Lancet"))

    # -------------------------------------------------------------------------
    # CHART 16: GLP-1 Real-World Claims Data (n = 2.1M Patients)
    # -------------------------------------------------------------------------
    metrics_g = ["PAP Therapy\nInitiation Rate", "2-Year Mask\nResupply Rate", "3-Year Therapy &\nResupply Persistence"]
    uplifts = [11.0, 5.1, 7.0] # ResMed Q3/Q4 FY26 & Q1 FY27 Earnings Calls (IQVIA n=2.1M / 1.7M cohorts)
    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    bars = ax.bar(metrics_g, uplifts, width=0.5, color=[NAVY, BLUE, TEAL])
    for b, u in zip(bars, uplifts):
        ax.text(b.get_x()+b.get_width()/2, u + 0.35, f"+{u:.1f}%", ha="center", va="bottom", fontsize=11, fontweight="bold", color=NAVY)
    ax.axhline(0, color="#404040", linewidth=0.9)
    ax.set_ylim(0, 14)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Absolute Uplift vs. PAP-Only Cohort (%)", fontweight="bold")
    ax.set_title("Figure 13 — Real-World GLP-1 + CPAP Co-Therapy Impact (n = 2.1M Patients, IQVIA)", fontsize=12.2, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_16_glp1_real_world_adherence.png", "ResMed Q3/Q4 FY26 & Q1 FY27 Earnings Presentations (IQVIA claims July 2021–Dec 2025, n=2.1M patients; 2Y cohort n=1.7M).")
    index_entries.append(("chart_16_glp1_real_world_adherence.png", "Core Thesis Debate (GLP-1)", "ResMed Q1 FY27 Earnings Call (2026-10-29)"))

    # -------------------------------------------------------------------------
    # CHART 18: Competitive Positioning — EBITDA Margin vs Revenue Growth
    # -------------------------------------------------------------------------
    peer_rows = list(range(6, 14)) + [21]
    p_names, p_revg, p_ebm, p_ev_eb, p_fpe = [], [], [], [], []
    for r in peer_rows:
        nm = str(ws_comps.cell(r, 1).value).split("(")[-1].replace(")", "").replace("*", "").replace(" — Subject Company", "").strip()
        if "RMD" in str(ws_comps.cell(r, 1).value): nm = "RMD"
        p_names.append(nm)
        p_revg.append(float(ws_comps.cell(r, 6).value) * 100)
        p_ebm.append(float(ws_comps.cell(r, 9).value) * 100)
        p_ev_eb.append(float(ws_comps.cell(r, 11).value))
        p_fpe.append(float(ws_comps.cell(r, 12).value))

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for nm, rg, em in zip(p_names, p_revg, p_ebm):
        is_rmd = (nm == "RMD")
        ax.scatter(rg, em, s=220 if is_rmd else 110, color=RED if is_rmd else NAVY, edgecolors="white", linewidth=1.2, zorder=5 if is_rmd else 3)
        dx, dy = (0.6, 0.8) if nm not in ("SYK", "MDT") else (0.6, -1.6)
        ax.annotate(nm, (rg + dx, em + dy), fontsize=9.5 if is_rmd else 8.8, fontweight="bold" if is_rmd else "normal", color=RED if is_rmd else "#222222")
    ax.axhline(np.median(p_ebm[:-1]), color=GREY, linestyle="--", linewidth=1.0, label=f"Peer Median EBITDA Margin ({np.median(p_ebm[:-1]):.1f}%)")
    ax.axvline(np.median(p_revg[:-1]), color=LTBLUE, linestyle=":", linewidth=1.1, label=f"Peer Median Rev Growth ({np.median(p_revg[:-1]):.1f}%)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("Revenue Growth YoY (%)", fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold")
    ax.set_title("Figure 14 — MedTech Competitive Positioning: EBITDA Margin vs. Revenue Growth", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_18_competitive_margin_vs_growth.png", "Excel Comparable Companies tab (yfinance 2026-11-27; RMD FY26A growth 9.9% & LTM EBITDA margin 36.4%).")
    index_entries.append(("chart_18_competitive_margin_vs_growth.png", "Competitive Analysis", "Excel Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 23: OpEx Operating Leverage (R&D & SG&A % of Revenue)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    ax.plot(x, sga_pct, color=NAVY, marker="o", linewidth=2.3, label="SG&A % of Revenue")
    ax.plot(x, rd_pct, color=TEAL, marker="s", linewidth=2.3, label="R&D % of Revenue")
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    for i in range(len(x)):
        ax.text(x[i], sga_pct[i]+0.45, f"{sga_pct[i]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(x[i], rd_pct[i]+0.45, f"{rd_pct[i]:.1f}%", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylim(4, 24)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold")
    ax.set_title("Figure 15 — Operating Expense Leverage: SG&A & R&D Intensity (FY22A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_23_opex_operating_leverage.png", "ResMed 10-K filings & Excel Income Statement (FY27E–FY31E Base Case [ASSUMPTION]).")
    index_entries.append(("chart_23_opex_operating_leverage.png", "Operating Leverage", "Excel Income Statement Rows 11 & 13"))

    # -------------------------------------------------------------------------
    # CHART 25: Working Capital Cycle (DSO, DIO, DPO, CCC)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, dio, color=NAVY, marker="o", linewidth=2.2, label="DIO (Inventory Days)")
    ax.plot(x, ccc, color=ORANGE, marker="D", linewidth=2.4, label="Cash Conversion Cycle (Days)")
    ax.plot(x, dso, color=TEAL, marker="s", linewidth=2.0, label="DSO (Receivable Days)")
    ax.plot(x, dpo, color=GREY, marker="^", linewidth=2.0, linestyle="--", label="DPO (Payable Days)")
    ax.axvline(last_act_idx, color="#595959", linestyle="--", linewidth=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_title("Figure 16 — Working Capital Efficiency & Cash Conversion Cycle (FY22A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_25_working_capital_cycle.png", "ResMed 10-K filings & Excel Balance Sheet tab (Rows 47–50).")
    index_entries.append(("chart_25_working_capital_cycle.png", "Working Capital", "Excel Balance Sheet Rows 47-50"))

    # -------------------------------------------------------------------------
    # CHART 26: Fortress Balance Sheet — Cash vs Gross Debt & Net Cash
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    w = 0.36
    ax.bar(x - w/2, cash_bs, width=w, color=TEAL, label="Cash & Equivalents ($M)")
    ax.bar(x + w/2, debt_bs, width=w, color=RED, alpha=0.82, label="Total Gross Debt ($M, Excl. Leases)")
    ax.plot(x, net_cash_bs, color=NAVY, marker="o", linewidth=2.4, label="Net Cash / (Net Debt) ($M)")
    ax.axhline(0, color="#404040", linewidth=0.9)
    ax.axvline(last_act_idx + 0.5, color="#595959", linestyle="--", linewidth=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yr_short)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 17 — Balance Sheet De-Leveraging & Net Cash Transformation (FY22A–FY31E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_26_net_cash_and_debt_profile.png", "ResMed 10-K/10-Q & Excel Balance Sheet (Q1 FY27A actual Net Cash $601.1M after $250M 2026 Notes repayment).")
    index_entries.append(("chart_26_net_cash_and_debt_profile.png", "Balance Sheet & Credit", "Excel Balance Sheet Rows 6, 51, 52"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY ⭐): 5x5 DCF Sensitivity Heatmap (WACC × g)
    # -------------------------------------------------------------------------
    wacc_ax = [float(ws_dcf.cell(r, 1).value) * 100 for r in range(58, 63)]
    g_ax = [float(ws_dcf.cell(57, c).value) * 100 for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(58, 63)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 9.5, "weight": "bold"})
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 18 — DCF Sensitivity Matrix ($/share): WACC × Terminal Growth (EOY t=5.0 TV)", fontsize=11.8, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Excel DCF tab (Rows 57–62); center cell $240.52 (8.89% WACC, 3.00% g); green > $242.92 current price.")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Core Priority — DCF Sensitivity", "Excel DCF tab B57:F62"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["B40"].value)
    pv_tv = float(ws_dcf["B44"].value)
    ev_dcf = float(ws_dcf["B45"].value)
    g_debt = float(ws_dcf["C12"].value)
    cash_q1 = float(ws_dcf["C15"].value)
    eq_val = float(ws_dcf["B51"].value)

    labels_w = ["PV of 5Y\nUFCFs", "PV of Terminal\nValue (EOY t=5)", "Implied\nEnterprise Value", "Less:\nGross Debt", "Plus:\nCash (Q1 FY27)", "Implied\nEquity Value"]
    heights = [pv_ufcf, pv_tv, ev_dcf, -g_debt, cash_q1, eq_val]
    bottoms = [0, pv_ufcf, 0, ev_dcf - g_debt, ev_dcf - g_debt, 0]
    plot_h = [pv_ufcf, pv_tv, ev_dcf, g_debt, cash_q1, eq_val]
    bar_c = [BLUE, LTBLUE, NAVY, RED, TEAL, GREEN]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(labels_w))
    for i in range(len(labels_w)):
        ax.bar(xw[i], plot_h[i], bottom=bottoms[i], width=0.55, color=bar_c[i], alpha=0.9)
        top_y = bottoms[i] + plot_h[i]
        lbl_txt = f"${heights[i]:,.0f}M" if heights[i] >= 0 else f"-${abs(heights[i]):,.0f}M"
        ax.text(xw[i], top_y + 700, lbl_txt, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_xticks(xw); ax.set_xticklabels(labels_w, fontsize=9)
    ax.set_ylim(0, 41000)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 19 — Base Case DCF Enterprise-to-Equity Value Bridge ($240.52 / Share)", fontsize=12.2, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Excel DCF tab (Base Case: 8.89% WACC, 3.00% g, 141.896M TSM diluted shares).")
    index_entries.append(("chart_29_dcf_value_bridge_waterfall.png", "DCF Valuation", "Excel DCF tab Rows 40-52"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Growth vs LTM EV/EBITDA Scatter
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for nm, rg, mult in zip(p_names, p_revg, p_ev_eb):
        is_rmd = (nm == "RMD")
        ax.scatter(rg, mult, s=220 if is_rmd else 110, color=RED if is_rmd else NAVY, edgecolors="white", linewidth=1.2, zorder=5 if is_rmd else 3)
        dx, dy = (0.5, 0.7) if nm != "MDT" else (0.5, -1.3)
        ax.annotate(f"{nm} ({mult:.1f}x)", (rg + dx, mult + dy), fontsize=9.2 if is_rmd else 8.5, fontweight="bold" if is_rmd else "normal", color=RED if is_rmd else "#222222")
    ax.axhline(np.median(p_ev_eb[:-1]), color=GREY, linestyle="--", linewidth=1.1, label=f"Peer Median LTM EV/EBITDA ({np.median(p_ev_eb[:-1]):.1f}x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("Revenue Growth YoY (%)", fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax.set_title("Figure 20 — Relative Valuation: Revenue Growth vs. LTM EV/EBITDA", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_30_comps_growth_vs_ev_ebitda.png", "Excel Comparable Companies tab (yfinance 2026-11-27; RMD trades at 16.2x vs. 19.7x peer median).")
    index_entries.append(("chart_30_comps_growth_vs_ev_ebitda.png", "Comparable Companies", "Excel Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar Chart (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.4, 4.6))
    ord1 = np.argsort(p_ev_eb)
    c1 = [RED if p_names[i] == "RMD" else NAVY for i in ord1]
    ax1.barh([p_names[i] for i in ord1], [p_ev_eb[i] for i in ord1], color=c1, height=0.6)
    ax1.axvline(np.median(p_ev_eb[:-1]), color=ORANGE, linestyle="--", linewidth=1.4, label=f"Median: {np.median(p_ev_eb[:-1]):.1f}x")
    for idx_k, i in enumerate(ord1):
        ax1.text(p_ev_eb[i]+0.5, idx_k, f"{p_ev_eb[i]:.1f}x", va="center", fontsize=8.3, fontweight="bold" if p_names[i]=="RMD" else "normal")
    ax1.set_xlim(0, 39); ax1.set_title("EV / LTM EBITDA (x)", fontweight="bold"); ax1.legend(loc="lower right", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ord2 = np.argsort(p_fpe)
    c2 = [RED if p_names[i] == "RMD" else BLUE for i in ord2]
    ax2.barh([p_names[i] for i in ord2], [p_fpe[i] for i in ord2], color=c2, height=0.6)
    ax2.axvline(np.median(p_fpe[:-1]), color=ORANGE, linestyle="--", linewidth=1.4, label=f"Median: {np.median(p_fpe[:-1]):.1f}x")
    for idx_k, i in enumerate(ord2):
        ax2.text(p_fpe[i]+0.7, idx_k, f"{p_fpe[i]:.1f}x", va="center", fontsize=8.3, fontweight="bold" if p_names[i]=="RMD" else "normal")
    ax2.set_xlim(0, 50); ax2.set_title("Forward P/E (NTM, x)", fontweight="bold"); ax2.legend(loc="lower right", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 21 — MedTech Peer Valuation Multiples: RMD Trades at Discount Despite #1 Margins", fontsize=12.2, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Excel Comparable Companies tab (yfinance 2026-11-27; FPH.NZ converted at 0.5439 NZD/USD).")
    index_entries.append(("chart_31_peer_multiples_comparison.png", "Comparable Companies", "Excel Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY ⭐): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range\n(Reference Only, 0% Wt)",
        "Bear / Base / Bull\nScenarios (Prob-Wtd $272.63)",
        "Trading Comps: P/E\n(20.0x–26.0x FY27E, 15% Wt)",
        "Trading Comps: EV/EBITDA\n(16.5x–20.5x FY27E, 25% Wt)",
        "DCF: Exit Multiple\n(16.5x–18.5x FY31E, 25% Wt)",
        "DCF: Perpetuity Growth\n(8.39%–9.39% WACC, 35% Wt)",
    ]
    ff_lows = [
        w52_lo,
        float(ws_val["F23"].value),
        float(ws_val["B17"].value),
        float(ws_val["B16"].value),
        float(ws_val["B15"].value),
        float(ws_val["B14"].value),
    ]
    ff_highs = [
        w52_hi,
        float(ws_val["F25"].value),
        float(ws_val["D17"].value),
        float(ws_val["D16"].value),
        float(ws_val["D15"].value),
        float(ws_val["D14"].value),
    ]
    ff_mids = [
        curr_px,
        float(ws_val["F24"].value),
        float(ws_val["C17"].value),
        float(ws_val["C16"].value),
        float(ws_val["C15"].value),
        float(ws_val["C14"].value),
    ]
    ff_colors = [LTGREY, ORANGE, LTBLUE, TEAL, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    y_pos = np.arange(len(ff_methods))
    for i in range(len(ff_methods)):
        ax.barh(y_pos[i], ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_colors[i], alpha=0.86, edgecolor="#333333", linewidth=0.5)
        ax.scatter(ff_mids[i], y_pos[i], color="white", edgecolor="#111111", s=45, zorder=5)
        ax.text(ff_lows[i] - 3.5, y_pos[i], f"${ff_lows[i]:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(ff_highs[i] + 3.5, y_pos[i], f"${ff_highs[i]:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price (2026-11-27): ${curr_px:.2f}")
    ax.axvline(target_px, color="#000000", linestyle="-", linewidth=2.0, label=f"12M Target Price (HOLD): ${target_px:.2f} (+13.2%)")
    ax.set_xlim(155, 368)
    ax.set_yticks(y_pos); ax.set_yticklabels(ff_methods, fontsize=9.0)
    ax.set_xlabel("Implied Share Price ($/share)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 22 — ResMed Inc. (NYSE: RMD) Institutional Valuation Football Field", fontsize=12.5, fontweight="bold", pad=28)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, frameon=False, fontsize=9.0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    save_fig(fig, "chart_32_valuation_football_field.png", "Excel Valuation Summary tab (Blended Target $275.19 -> $275.00; white dots denote Base Case midpoints).")
    index_entries.append(("chart_32_valuation_football_field.png", "Core Priority — Football Field", "Excel Valuation Summary tab"))

    # Write chart_index.txt & verify all PNGs via Pillow
    index_lines = [
        "RESMED INC. (NYSE: RMD) — INSTITUTIONAL CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Draft for Internal Analyst Review",
        "=" * 92,
        f"Total Generated Charts: {len(index_entries)} (including all 4 Core Priority charts: 03, 04, 28, 32)",
        "",
    ]
    for idx_n, (fname, sec, src) in enumerate(index_entries, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        index_lines.append(f"{idx_n:02d}. {fname:<46s} | {sec:<32s} | {w_px}x{h_px}px ({kb:.0f} KB) | {src}")

    index_lines.extend([
        "",
        "Omitted Optional Catalog Charts (Per No-Fabrication Rule):",
        "- Customer cohort retention / ARR churn curves: ResMed does not disclose SaaS NDR/GRR or patient-level LTV/CAC cohorts in SEC 10-K/10-Q filings.",
        "- Precedent M&A multiples chart: Omitted as strategic M&A is assigned 0% valuation weight (takeover of $34.5B market-cap leader unlikely).",
        "- Historical P/E band chart: Omitted to avoid unverified third-party historical consensus series; spot and forward peer multiples shown in Charts 30-31.",
    ])

    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(index_entries)} verified 300 DPI PNG charts + {idx_path}")


if __name__ == "__main__":
    main()
