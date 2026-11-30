#!/usr/bin/env python3
"""
Task 4 — Publication-Grade 300 DPI Chart Generator for O'Reilly Automotive, Inc. (NASDAQ: ORLY)
Reads verified cached values directly from ORLY_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified yfinance / SEC EDGAR market data CSVs.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

BASE = Path("research/companies/ORLY")
MODEL_PATH = BASE / "models/ORLY_Financial_Model_2026-11-28.xlsx"
DATA_DIR = BASE / "data"
OUT_DIR = BASE / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
LTGRAY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def save_fig(fig, filename, source_text):
    fig.text(0.01, 0.005, f"Source: {source_text}", fontsize=7.8, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_vs = wb["Valuation Summary"]

    # Annual columns: FY21A..FY25A = cols 2..6, FY26E..FY30E = cols 8..12 (skipping LTM col 7 for clean annual timelines!)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    yr_labels = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    x = np.arange(len(yr_labels))

    def get_row(ws, row, cols=ann_cols):
        return np.array([float(ws.cell(row, c).value) for c in cols], dtype=float)

    index_entries = []

    # =========================================================================
    # 1. CHART 01 — Stock Price Performance (24M Indexed vs S&P 500 & AutoZone)
    # =========================================================================
    orly_df = pd.read_csv(DATA_DIR / "hist_ORLY.csv", index_col=0, parse_dates=True)
    spx_df = pd.read_csv(DATA_DIR / "hist_GSPC.csv", index_col=0, parse_dates=True)
    azo_df = pd.read_csv(DATA_DIR / "hist_AZO.csv", index_col=0, parse_dates=True)
    px_df = pd.DataFrame({"ORLY": orly_df["Close"], "SPX": spx_df["Close"], "AZO": azo_df["Close"]}).dropna()
    px_df.index = pd.to_datetime(px_df.index, utc=True).tz_localize(None)
    px_2y = px_df.tail(504).copy()
    norm = px_2y / px_2y.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.2), gridspec_kw={"height_ratios": [2.2, 1.0]}, sharex=True)
    ax1.plot(px_2y.index, px_2y["ORLY"], color=NAVY, linewidth=2.0, label=f"ORLY Price (${px_2y['ORLY'].iloc[-1]:.2f})")
    ax1.axhline(89.00, color=GREEN, linestyle="--", linewidth=1.3, label="12M Price Target ($89.00 — HOLD)")
    ax1.axhline(px_2y["ORLY"].tail(252).max(), color=LTGRAY, linestyle=":", linewidth=1.0)
    ax1.fill_between(px_2y.index, px_2y["ORLY"], px_2y["ORLY"].min() * 0.96, color=LTBLUE, alpha=0.12)
    ax1.set_ylabel("Share Price ($)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Figure 1 — O'Reilly Automotive (ORLY) 24-Month Share Price & Relative Performance", fontsize=11.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax1)

    ax2.plot(norm.index, norm["ORLY"], color=NAVY, linewidth=1.7, label=f"ORLY ({norm['ORLY'].iloc[-1]-100:+.1f}%)")
    ax2.plot(norm.index, norm["SPX"], color=GRAY, linewidth=1.3, linestyle="--", label=f"S&P 500 ({norm['SPX'].iloc[-1]-100:+.1f}%)")
    ax2.plot(norm.index, norm["AZO"], color=ORANGE, linewidth=1.3, linestyle="-.", label=f"AZO ({norm['AZO'].iloc[-1]-100:+.1f}%)")
    ax2.set_ylabel("Indexed (100)", fontsize=9, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8, ncol=3)
    clean_ax(ax2)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance), split-adjusted (15-for-1 June 2025) through 2026-11-27.")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 / Summary", "yfinance daily prices (2024-11 to 2026-11-27)"))

    # =========================================================================
    # 2. CHART 02 — Revenue ($B) & YoY Growth (%)
    # =========================================================================
    rev = get_row(ws_is, 5) / 1000.0
    rev_g = np.array([np.nan] + [(rev[i]/rev[i-1]-1)*100 for i in range(1, len(rev))])
    # Fill FY21A YoY growth from 10-K (~14.8% vs FY20 $11.60B) or leave clean starting FY22A
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    colors = [NAVY]*5 + [LTBLUE]*5
    bars = ax1.bar(x, rev, width=0.58, color=colors, alpha=0.9, label="Total Revenue ($B)")
    ax1.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.text(4.65, rev.max()*1.04, "Projected [ASSUMPTION] →", fontsize=8.5, color="#595959")
    for b, v in zip(bars, rev):
        ax1.text(b.get_x()+b.get_width()/2, v+0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222222")
    ax1.set_ylim(0, rev.max()*1.18)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, fontsize=9)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Revenue Growth (%)")
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv+0.55, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 15)
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 2 — Consolidated Revenue Trajectory ($B) & YoY Growth (FY21A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_02_revenue_and_growth.png", "O'Reilly FY2021–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab (FY21A–FY30E)"))

    # =========================================================================
    # 3. CHART 03 (PRIORITY ⭐) — Revenue by Customer Channel (Stacked Area)
    # =========================================================================
    diy = get_row(ws_rev, 6) / 1000.0
    pro = get_row(ws_rev, 9) / 1000.0
    oth = get_row(ws_rev, 12) / 1000.0
    pro_pct = pro / (diy + pro + oth) * 100

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    ax.stackplot(x, pro, diy, oth, labels=["Professional (DIFM)", "Do-It-Yourself (DIY)", "Other & Adjustments"],
                 colors=[NAVY, LTBLUE, LTGRAY], alpha=0.90)
    ax.axvline(4.5, color="#333333", linestyle="--", linewidth=1.1)
    ax.text(4.65, (diy+pro+oth).max()*0.95, "Projected →", fontsize=8.5, color="#333333", fontweight="bold")
    # Annotate Pro mix milestone
    ax.annotate(f"Pro crosses >50%\nin FY26E ({pro_pct[5]:.1f}%)", xy=(5, pro[5]*0.65), xytext=(5.5, 5.5),
                arrowprops=dict(arrowstyle="->", color="white", lw=1.3),
                fontsize=8.5, fontweight="bold", color="white",
                bbox=dict(boxstyle="round,pad=0.3", fc="#14324E", ec="none", alpha=0.9))
    ax.text(0.15, 2.2, f"Pro: {pro_pct[0]:.1f}%", color="white", fontsize=8.5, fontweight="bold")
    ax.text(8.1, 6.0, f"FY30E Pro:\n{pro_pct[-1]:.1f}%", color="white", fontsize=8.5, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, fontsize=9)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 3 — Revenue Mix by Customer Channel: Professional (DIFM) vs. DIY (FY21A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "O'Reilly FY2023/FY2025 10-K, Q3 2026 10-Q Note 11 (ASC 606 Disaggregation), internal model [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Company 101 / Revenue Model", "Revenue Model tab (ASC 606 DIY vs Pro)"))

    # =========================================================================
    # 4. CHART 04 (PRIORITY ⭐) — Store Footprint by Geography (Stacked Bar)
    # =========================================================================
    us_st = get_row(ws_rev, 19)
    mx_st = get_row(ws_rev, 20)
    ca_st = get_row(ws_rev, 21)
    tot_st = us_st + mx_st + ca_st

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.bar(x, us_st, width=0.58, color=NAVY, label="U.S. & Puerto Rico")
    ax.bar(x, mx_st, width=0.58, bottom=us_st, color=ORANGE, label="Mexico (O'Reilly Autopartes)")
    ax.bar(x, ca_st, width=0.58, bottom=us_st+mx_st, color=GREEN, label="Canada (Vast-Auto)")
    ax.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    for xi, tv, intl in zip(x, tot_st, mx_st+ca_st):
        ax.text(xi, tv+90, f"{int(tv):,}", ha="center", va="bottom", fontsize=8, fontweight="bold")
        if intl > 0:
            ax.text(xi, tv-350, f"Intl:{int(intl)}", ha="center", va="top", fontsize=6.8, color="white", fontweight="bold")
    ax.set_ylim(0, tot_st.max()*1.15)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, fontsize=9)
    ax.set_ylabel("Ending Store Count (Units)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 4 — North American Store Footprint by Geography (FY21A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "O'Reilly FY2021–FY2025 10-K, Q3 2026 PR (6,758 stores as of 2026-09-30), internal model [ASSUMPTION]. Note 2: Intl dollar revenue immaterial.")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Company 101 / Geography", "Revenue Model tab (Primary 10-K/10-Q geographic store counts)"))

    # =========================================================================
    # 5. CHART 05 — Comparable Store Sales Growth (%)
    # =========================================================================
    comps = get_row(ws_rev, 26) * 100.0
    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    bar_cols = [NAVY]*5 + [LTBLUE]*5
    bars = ax.bar(x, comps, width=0.58, color=bar_cols, alpha=0.9)
    ax.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    ax.axhline(comps.mean(), color=ORANGE, linestyle=":", linewidth=1.4, label=f"10Y Avg: {comps.mean():.1f}%")
    for b, v in zip(bars, comps):
        ax.text(b.get_x()+b.get_width()/2, v+0.25, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax.set_ylim(0, 15.5)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, fontsize=9)
    ax.set_ylabel("Comparable Store Sales Growth (%)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 5 — U.S. Comparable Store Sales Growth: 33+ Consecutive Positive Years (FY21A–FY30E)", fontsize=11, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_05_comp_store_sales_history.png", "O'Reilly FY2021–FY2025 10-K, Q3 2026 PR (+7.2% Q3 / +7.1% 9M26A), internal model [ASSUMPTION].")
    index_entries.append(("chart_05_comp_store_sales_history.png", "Financial Analysis", "Revenue Model tab Row 26"))

    # =========================================================================
    # 6. CHART 06 — Net New Store Openings & Sales per Average Store
    # =========================================================================
    openings = get_row(ws_rev, 23)
    sps = get_row(ws_rev, 25)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    bars = ax1.bar(x, openings, width=0.55, color=[NAVY]*5 + [LTBLUE]*5, alpha=0.88, label="Net New Store Openings")
    for b, v in zip(bars, openings):
        ax1.text(b.get_x()+b.get_width()/2, v+6, f"{int(v)}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, 345)
    ax1.set_ylabel("Net New Stores Opened (Units)", fontsize=9.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, fontsize=9)
    ax1.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, sps, color=ORANGE, marker="s", linewidth=2.0, markersize=5.5, label="Sales / Avg. Store ($M)")
    for xi, v in zip(x, sps):
        ax2.text(xi, v+0.04, f"${v:.2f}M", ha="center", va="bottom", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(2.0, 3.45)
    ax2.set_ylabel("Sales per Average Store ($M)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
    ax1.set_title("Figure 6 — Store Expansion Acceleration (265–275 Target in FY27E) & Store Productivity", fontsize=11, fontweight="bold", pad=12)
    save_fig(fig, "chart_06_store_openings_and_productivity.png", "O'Reilly 10-K, Q3 2026 Earnings Call (2027 store target), internal model [ASSUMPTION].")
    index_entries.append(("chart_06_store_openings_and_productivity.png", "Operating Drivers", "Revenue Model tab Rows 23 & 25"))

    # =========================================================================
    # 7. CHART 07 — Gross Profit ($B) & Gross Margin (%)
    # =========================================================================
    gp = get_row(ws_is, 8) / 1000.0
    gm = get_row(ws_is, 9) * 100.0
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    bars = ax1.bar(x, gp, width=0.55, color=[NAVY]*5 + [LTBLUE]*5, alpha=0.88, label="Gross Profit ($B)")
    for b, v in zip(bars, gp):
        ax1.text(b.get_x()+b.get_width()/2, v+0.2, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, gp.max()*1.22)
    ax1.set_ylabel("Gross Profit ($ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, fontsize=9)
    ax1.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=GREEN, marker="o", linewidth=2.2, markersize=5.5, label="Gross Margin (%)")
    for xi, v in zip(x, gm):
        ax2.text(xi, v+0.12, f"{v:.1f}%", ha="center", va="bottom", fontsize=8, color=GREEN, fontweight="bold")
    ax2.set_ylim(49.5, 53.5)
    ax2.set_ylabel("Gross Margin (%)", fontsize=9.5, fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
    ax1.set_title("Figure 7 — Gross Profit ($B) & Gross Margin Stability (~52%) (FY21A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    save_fig(fig, "chart_07_gross_margin_trajectory.png", "O'Reilly Form 10-K / Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
    index_entries.append(("chart_07_gross_margin_trajectory.png", "Profitability", "Income Statement tab Rows 8 & 9"))

    # =========================================================================
    # 8. CHART 08 — Operating Margin (EBIT %) & GAAP EBITDA Margin (%)
    # =========================================================================
    ebit_m = get_row(ws_is, 13) * 100.0
    ebitda_m = get_row(ws_is, 25) * 100.0
    sga_m = get_row(ws_is, 11) * 100.0
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.2, label="GAAP EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=BLUE, marker="s", linewidth=2.2, label="Operating Margin — EBIT (%)")
    ax.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    for xi, v1, v2 in zip(x, ebitda_m, ebit_m):
        ax.text(xi, v1+0.25, f"{v1:.1f}%", ha="center", va="bottom", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(xi, v2-0.55, f"{v2:.1f}%", ha="center", va="top", fontsize=8, color=BLUE, fontweight="bold")
    ax.set_ylim(17.5, 26.0)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, fontsize=9)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 8 — Operating Margin (EBIT) & GAAP EBITDA Margin Progression (FY21A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_08_ebit_and_ebitda_margins.png", "O'Reilly Form 10-K / Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
    index_entries.append(("chart_08_ebit_and_ebitda_margins.png", "Profitability", "Income Statement tab Rows 13 & 25"))

    # =========================================================================
    # 9. CHART 09 — Split-Adjusted Diluted EPS ($) & Share Count Reduction (M)
    # =========================================================================
    eps = get_row(ws_is, 30)
    dsh = get_row(ws_is, 29)
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    bars = ax1.bar(x, eps, width=0.55, color=[NAVY]*5 + [LTBLUE]*5, alpha=0.9, label="GAAP Diluted EPS ($)")
    for b, v in zip(bars, eps):
        ax1.text(b.get_x()+b.get_width()/2, v+0.08, f"${v:.2f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, eps.max()*1.2)
    ax1.set_ylabel("Split-Adjusted Diluted EPS ($)", fontsize=9.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, fontsize=9)
    ax1.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, dsh, color=RED, marker="D", linewidth=2.0, markersize=5, label="Diluted Shares Outstanding (M)")
    for xi, v in zip(x, dsh):
        if xi in (0, 2, 4, 5, 7, 9):
            ax2.text(xi, v+18, f"{v:.0f}M", ha="center", va="bottom", fontsize=7.8, color=RED, fontweight="bold")
    ax2.set_ylim(600, 1150)
    ax2.set_ylabel("Diluted Shares (Millions, Split-Adj.)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper center", frameon=False, fontsize=8.5, ncol=2)
    ax1.set_title("Figure 9 — Split-Adjusted Diluted EPS Compounding & Relentless Share Count Reduction", fontsize=11, fontweight="bold", pad=12)
    save_fig(fig, "chart_09_diluted_eps_and_buybacks.png", "O'Reilly Form 10-K (split-adjusted 15-for-1 June 2025), internal model [ASSUMPTION].")
    index_entries.append(("chart_09_diluted_eps_and_buybacks.png", "Earnings & Capital Return", "Income Statement tab Rows 29 & 30"))

    # =========================================================================
    # 10. CHART 10 — Cash Flow Profile (CFO, CapEx, Levered FCF)
    # =========================================================================
    cfo = get_row(ws_cf, 12) / 1000.0
    capex = -get_row(ws_cf, 15) / 1000.0
    fcf = get_row(ws_cf, 26) / 1000.0
    w = 0.27
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax.bar(x, capex, width=w, color=ORANGE, label="Capital Expenditures (CapEx)")
    ax.bar(x + w, fcf, width=w, color=GREEN, label="Levered Free Cash Flow (FCF)")
    ax.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    for xi, fv in zip(x, fcf):
        ax.text(xi + w, fv + 0.08, f"${fv:.1f}B", ha="center", va="bottom", fontsize=7.2, color=GREEN, fontweight="bold")
    ax.set_ylim(0, cfo.max()*1.18)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, fontsize=9)
    ax.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 10 — Operating Cash Flow, Growth CapEx & Levered Free Cash Flow (FY21A–FY30E)", fontsize=11, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5, ncol=3)
    clean_ax(ax)
    save_fig(fig, "chart_10_fcf_and_capex_profile.png", "O'Reilly Form 10-K / Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
    index_entries.append(("chart_10_fcf_and_capex_profile.png", "Cash Flow", "Cash Flow Statement tab Rows 12, 15, 26"))

    # =========================================================================
    # 11. CHART 11 — Supplier Financing Moat: AP vs. Inventory & AP/Inv Ratio
    # =========================================================================
    inv = get_row(ws_bs, 9) / 1000.0
    ap = get_row(ws_bs, 20) / 1000.0
    ap_inv = get_row(ws_bs, 42) * 100.0
    w = 0.36
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x - w/2, inv, width=w, color=LTBLUE, label="Inventory ($B)")
    ax1.bar(x + w/2, ap, width=w, color=NAVY, label="Accounts Payable ($B, incl. Supplier Finance)")
    ax1.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    ax1.set_ylim(0, ap.max()*1.22)
    ax1.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, fontsize=9)
    clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, ap_inv, color=ORANGE, marker="o", linewidth=2.2, label="AP / Inventory Ratio (%)")
    ax2.axhline(100, color=RED, linestyle=":", linewidth=1.2, label="100% Self-Funded Threshold")
    for xi, v in zip(x, ap_inv):
        ax2.text(xi, v+1.2, f"{v:.1f}%", ha="center", va="bottom", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(90, 145)
    ax2.set_ylabel("AP / Inventory Ratio (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8, ncol=2)
    ax1.set_title("Figure 11 — Supplier Financing Moat: AP Consistently Exceeds 120% of Inventory", fontsize=11, fontweight="bold", pad=12)
    save_fig(fig, "chart_11_supplier_financing_moat.png", "O'Reilly Form 10-K / Q3 2026 10-Q Note 6 ($5.1B Supplier Finance), internal model [ASSUMPTION].")
    index_entries.append(("chart_11_supplier_financing_moat.png", "Balance Sheet & Moat", "Balance Sheet tab Rows 9, 20, 42"))

    # =========================================================================
    # 12. CHART 12 — Cash Conversion Cycle (DSO, DIO, DPO, CCC)
    # =========================================================================
    dso = get_row(ws_bs, 38)
    dio = get_row(ws_bs, 39)
    dpo = get_row(ws_bs, 40)
    ccc = get_row(ws_bs, 41)
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    ax.plot(x, dpo, color=NAVY, marker="o", linewidth=2.1, label="DPO (Days Payable)")
    ax.plot(x, dio, color=LTBLUE, marker="s", linewidth=2.1, label="DIO (Days Inventory)")
    ax.plot(x, dso, color=GRAY, marker="^", linewidth=1.6, label="DSO (Days Receivable)")
    ax.bar(x, ccc, width=0.42, color=GREEN, alpha=0.7, label="Cash Conversion Cycle (Negative = Cash Source)")
    ax.axhline(0, color="#333333", linewidth=0.9)
    ax.axvline(4.5, color="#595959", linestyle="--", linewidth=1.0)
    for xi, v in zip(x, ccc):
        ax.text(xi, v - 8, f"{v:.0f}d", ha="center", va="top", fontsize=7.8, color=GREEN, fontweight="bold")
    ax.set_ylim(-85, 340)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels, fontsize=9)
    ax.set_ylabel("Days", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 12 — Working Capital Cycle: Structural Negative Cash Conversion Cycle (~-45 Days)", fontsize=11, fontweight="bold", pad=12)
    ax.legend(loc="center left", frameon=False, fontsize=8.2, ncol=2)
    clean_ax(ax)
    save_fig(fig, "chart_12_cash_conversion_cycle.png", "O'Reilly Form 10-K / Q3 2026 10-Q, Balance Sheet tab Rows 38–41 [ASSUMPTION].")
    index_entries.append(("chart_12_cash_conversion_cycle.png", "Working Capital", "Balance Sheet tab Rows 38–41"))

    # =========================================================================
    # 13. CHART 13 — Debt Maturity Schedule (Q3 2026 Form 10-Q Note 7)
    # =========================================================================
    mat_yrs = ["CP\n(Var)", "2026", "2027", "2028", "2029", "2030", "2031", "2032", "2034", "2036", "2037"]
    mat_amt = [450, 750, 750, 500, 1200, 500, 1000, 850, 500, 850, 400]
    mat_cpn = ["4.17%", "5.75%", "3.60%", "4.35%", "3.90% /\n4.80%", "4.20%", "1.75% /\n5.05%", "4.70%", "5.00%", "5.10%", "5.55%"]
    xm = np.arange(len(mat_yrs))
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    b_cols = [ORANGE] + [NAVY]*10
    bars = ax.bar(xm, mat_amt, width=0.58, color=b_cols, alpha=0.9)
    for b, amt, cpn in zip(bars, mat_amt, mat_cpn):
        ax.text(b.get_x()+b.get_width()/2, amt+25, f"${amt:,}M\n({cpn})", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
    ax.set_ylim(0, 1480)
    ax.set_xticks(xm)
    ax.set_xticklabels(mat_yrs, fontsize=8.8)
    ax.set_ylabel("Principal Amount ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 13 — Senior Notes & Commercial Paper Maturity Ladder ($7,750M Principal; BBB / Baa1)", fontsize=11, fontweight="bold", pad=12)
    clean_ax(ax)
    save_fig(fig, "chart_13_debt_maturity_profile.png", "O'Reilly Q3 2026 Form 10-Q Note 7 (as of September 30, 2026). Weighted-average effective rate: 4.53%.")
    index_entries.append(("chart_13_debt_maturity_profile.png", "Credit & Balance Sheet", "Q3 2026 Form 10-Q Note 7"))

    # =========================================================================
    # 14. CHART 14 — Bear / Base / Bull Scenario Implied Target Comparison
    # =========================================================================
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)", "Prob.-Weighted\nExpected Value"]
    sc_vals = [float(ws_vs.cell(16, 5).value), float(ws_vs.cell(17, 5).value), float(ws_vs.cell(18, 5).value), float(ws_vs.cell(19, 5).value)]
    cur_px = float(ws_wacc.cell(6, 2).value)
    fig, ax = plt.subplots(figsize=(8.5, 4.5))
    sc_cols = [RED, NAVY, GREEN, BLUE]
    bars = ax.bar(np.arange(4), sc_vals, width=0.52, color=sc_cols, alpha=0.88)
    ax.axhline(cur_px, color="#333333", linestyle="--", linewidth=1.6, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
    for b, v in zip(bars, sc_vals):
        ret = (v / cur_px - 1) * 100
        ax.text(b.get_x()+b.get_width()/2, v+2.0, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 134)
    ax.set_xticks(np.arange(4))
    ax.set_xticklabels(sc_names, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Implied 12-Month Share Price ($)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 14 — Bear / Base / Bull Scenario Valuation & Probability-Weighted Cross-Check", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_14_scenario_comparison.png", "Internal draft model (Valuation Summary tab) [ASSUMPTION]; Current price as of 2026-11-27.")
    index_entries.append(("chart_14_scenario_comparison.png", "Scenario Analysis", "Valuation Summary tab Rows 16–19"))

    # =========================================================================
    # 15. CHART 15 — Peer Profitability Benchmarking (Gross Margin & EBIT Margin)
    # =========================================================================
    comp_rows = [19, 5, 6, 7, 8, 9, 10, 11]  # ORLY first, then 7 peers
    p_tkrs = [ws_comps.cell(r, 2).value for r in comp_rows]
    p_gm = [float(ws_comps.cell(r, 11).value)*100 for r in comp_rows]
    p_om = [float(ws_comps.cell(r, 12).value)*100 for r in comp_rows]
    xp = np.arange(len(p_tkrs))
    w = 0.36
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    b1 = ax.bar(xp - w/2, p_gm, width=w, color=[NAVY]+[LTBLUE]*7, label="Gross Margin (%)")
    b2 = ax.bar(xp + w/2, p_om, width=w, color=[GREEN]+[ORANGE]*7, label="Operating Margin — EBIT (%)")
    for b, v in zip(b1, p_gm):
        ax.text(b.get_x()+b.get_width()/2, v+0.8, f"{v:.1f}%", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
    for b, v in zip(b2, p_om):
        ax.text(b.get_x()+b.get_width()/2, v+0.8, f"{v:.1f}%", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
    ax.set_ylim(0, 62)
    ax.set_xticks(xp)
    ax.set_xticklabels(p_tkrs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Margin (%)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 15 — Peer Profitability Benchmark: ORLY Leads Every Peer in Operating Margin (19.8%)", fontsize=11, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_15_peer_margins_comparison.png", "Yahoo Finance (yfinance) LTM data as of 2026-11-27 & ORLY Q3 2026 Form 10-Q.")
    index_entries.append(("chart_15_peer_margins_comparison.png", "Competitive Landscape", "Comparable Companies tab Columns K & L"))

    # =========================================================================
    # 16. CHART 16 — Peer Valuation Scatter: EBIT Margin vs. EV/NTM EBITDA
    # =========================================================================
    p_ev_eb = [float(ws_comps.cell(r, 14).value) for r in comp_rows]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    # Regression across all 8
    m_slope, b_int = np.polyfit(p_om, p_ev_eb, 1)
    x_line = np.linspace(min(p_om)-1, max(p_om)+1.5, 50)
    r2 = np.corrcoef(p_om, p_ev_eb)[0, 1]**2
    ax.plot(x_line, m_slope*x_line + b_int, color=GRAY, linestyle="--", linewidth=1.3, label=f"OLS Trendline ($R^2$ = {r2:.2f})")

    for i, (tkr, omv, mult) in enumerate(zip(p_tkrs, p_om, p_ev_eb)):
        if tkr == "ORLY":
            ax.scatter(omv, mult, s=160, color=RED, zorder=5, edgecolors="black", linewidth=1.2, label="ORLY (Target)")
            ax.annotate(f"ORLY\n({omv:.1f}%, {mult:.1f}x)", (omv, mult), xytext=(-48, 8), textcoords="offset points",
                        fontsize=8.5, fontweight="bold", color=RED)
        else:
            ax.scatter(omv, mult, s=95, color=NAVY, zorder=4, alpha=0.85)
            dx, dy = (6, 5) if tkr not in ("LOW", "AZO") else (-28, -16)
            ax.annotate(f"{tkr} ({mult:.1f}x)", (omv, mult), xytext=(dx, dy), textcoords="offset points", fontsize=8.3, fontweight="bold", color="#222222")
    ax.set_xlabel("Operating Margin — EBIT (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("EV / NTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(2, 22.5)
    ax.set_ylim(5.5, 20.8)
    ax.set_title("Figure 16 — Relative Valuation Regression: Operating Margin vs. EV / NTM EBITDA", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_16_peer_multiples_scatter.png", "Comparable Companies tab (yfinance consensus NTM estimates as of 2026-11-27 & ORLY model).")
    index_entries.append(("chart_16_peer_multiples_scatter.png", "Valuation — Comps", "Comparable Companies tab Columns L & N"))

    # =========================================================================
    # 17. CHART 28 (PRIORITY ⭐) — DCF Sensitivity 5x5 Heatmap (Float-Safe!)
    # =========================================================================
    wacc_ax = [float(ws_dcf.cell(r, 1).value)*100 for r in range(45, 50)]
    g_ax = [float(ws_dcf.cell(44, c).value)*100 for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(45, 50)], dtype=float)

    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    # Highlight Base center cell (2, 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10, fontweight="bold")
    ax.set_ylabel("WACC (Discount Rate)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 17 — DCF Sensitivity Matrix (Perpetuity Growth Method, $/share; Center = $66.14)", fontsize=10.8, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF model (DCF tab Rows 44–49, live SUMPRODUCT sensitivity) [ASSUMPTION]. Color centered on $96.28 current price.")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF", "DCF tab Rows 44–49 (Perpetuity Sensitivity)"))

    # =========================================================================
    # 18. CHART 29 — DCF Enterprise-to-Equity Value Bridge (Exit Multiple Base)
    # =========================================================================
    pv_ufcf = float(ws_dcf.cell(27, 3).value) / 1000.0
    pv_tv_ex = float(ws_dcf.cell(29, 3).value) / 1000.0
    ev_ex = float(ws_dcf.cell(30, 3).value) / 1000.0
    debt_b = float(ws_dcf.cell(33, 3).value) / 1000.0  # negative
    cash_b = float(ws_dcf.cell(36, 3).value) / 1000.0
    eq_ex = float(ws_dcf.cell(38, 3).value) / 1000.0

    labels_wf = ["PV of 5Y\nUFCF", "PV of Exit TV\n(18.0x EBITDA)", "Implied\nEnterprise Value", "Less: Gross\nDebt", "Plus:\nCash", "Implied\nEquity Value"]
    vals_wf = [pv_ufcf, pv_tv_ex, ev_ex, debt_b, cash_b, eq_ex]
    bottoms = [0, pv_ufcf, 0, ev_ex + debt_b, ev_ex + debt_b, 0]
    heights = [pv_ufcf, pv_tv_ex, ev_ex, -debt_b, cash_b, eq_ex]
    cols_wf = [BLUE, LTBLUE, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    bars = ax.bar(np.arange(len(labels_wf)), heights, bottom=bottoms, width=0.55, color=cols_wf, alpha=0.9)
    for i, (b, h, bot, raw) in enumerate(zip(bars, heights, bottoms, vals_wf)):
        y_top = bot + h
        lbl = f"${raw:.1f}B" if raw >= 0 else f"-${abs(raw):.1f}B"
        ax.text(b.get_x()+b.get_width()/2, y_top + 1.5, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, ev_ex * 1.18)
    ax.set_xticks(np.arange(len(labels_wf)))
    ax.set_xticklabels(labels_wf, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
    ax.set_title(f"Figure 18 — DCF Enterprise-to-Equity Value Bridge (Exit Multiple Base = ${float(ws_dcf.cell(40,3).value):.2f}/sh)", fontsize=11, fontweight="bold", pad=12)
    clean_ax(ax)
    save_fig(fig, "chart_29_dcf_value_bridge.png", "Internal draft DCF model (DCF tab Col C, Exit Multiple 18.0x FY30E EBITDA, WACC 8.06%) [ASSUMPTION].")
    index_entries.append(("chart_29_dcf_value_bridge.png", "Valuation — DCF", "DCF tab Rows 27–38 (Value Bridge)"))

    # =========================================================================
    # 19. CHART 32 (PRIORITY ⭐) — Valuation Football Field
    # =========================================================================
    ff_methods = [
        "52-Week Trading Range\n(Cross-Check, 0% Wt)",
        "Trading Comps: NTM P/E\n(19.0x–27.5x, 25% Wt)",
        "Trading Comps: EV/NTM EBITDA\n(14.2x–20.0x, 25% Wt)",
        "DCF: Exit Multiple\n(18.0x FY30E EBITDA, 35% Wt)",
        "DCF: Perpetuity Growth\n(WACC 8.06%, g 3.0%, 15% Wt)",
        "Blended 12M Valuation Range\n(Target = $89.00 — HOLD)",
    ]
    ff_rows = [10, 9, 8, 7, 6, 12]
    lows = [float(ws_vs.cell(r, 2).value) for r in ff_rows]
    bases = [float(ws_vs.cell(r, 3).value) for r in ff_rows]
    highs = [float(ws_vs.cell(r, 4).value) for r in ff_rows]
    target_px = float(ws_vs.cell(12, 3).value)

    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    y_pos = np.arange(len(ff_methods))
    ff_cols = [GRAY, LTBLUE, BLUE, NAVY, "#4F81BD", GREEN]
    for i, (lo, bs, hi, col) in enumerate(zip(lows, bases, highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.scatter(bs, i, color="white", edgecolors="#222222", s=55, zorder=5, linewidth=1.2)
        ax.text(lo - 1.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 1.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(cur_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
    ax.axvline(target_px, color="#111111", linestyle="-", linewidth=1.8, label=f"12M Price Target: ${target_px:.2f} (HOLD)")
    ax.set_xlim(42, 120)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_methods, fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($ / share)", fontsize=9.8, fontweight="bold")
    ax.set_title("Figure 19 — Valuation Football Field: Multi-Methodology Reconciliation (ORLY)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
    clean_ax(ax)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.grid(axis="y", visible=False)
    save_fig(fig, "chart_32_valuation_football_field.png", "Internal draft valuation model (Valuation Summary tab) [ASSUMPTION]. White dots mark Base Case point estimates.")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Summary", "Valuation Summary tab Rows 6–12"))

    # Write chart_index.txt & verify every PNG via Pillow
    lines = [
        "O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY) — CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 95,
        f"Total Generated Charts: {len(index_entries)}",
        "",
    ]
    for idx, (fname, sec, src) in enumerate(index_entries, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:2d}. {fname:46s} | {sec:26s} | {w_px}x{h_px}px ({kb:.0f} KB) | {src}")

    lines.extend([
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Customer Cohort Retention / LTV-CAC / ARR Bridges: Not applicable (transaction-based auto parts retail; no subscription cohorts disclosed).",
        "- Country-Level Dollar Revenue Breakdown: Per FY2025 Form 10-K Note 2, international revenues (Mexico & Canada) are immaterial and not disclosed in dollars; geographic expansion is charted accurately using primary disclosed store counts (chart_04).",
        "- Precedent M&A Transactions Chart: Excluded (0% target weight); O'Reilly ($85B EV) is an industry consolidator, not a plausible acquisition target.",
    ])

    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines), encoding="utf-8")
    print(f"Generated {len(index_entries)} verified 300 DPI charts and wrote {idx_path}")


if __name__ == "__main__":
    main()
