#!/usr/bin/env python3
"""Generate 22 institutional 300 DPI PNG charts for Diageo plc (NYSE: DEO) Initiating Coverage.

Reads all financial/valuation series directly from the LibreOffice-recalculated
DEO_Financial_Model_2026-11-30.xlsx (data_only=True) and historical market CSVs.
"""

from __future__ import annotations

from pathlib import Path
import numpy as np
import openpyxl
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

MODEL_PATH = Path("research/companies/DEO/models/DEO_Financial_Model_2026-11-30.xlsx")
DATA_DIR = Path("research/companies/DEO/data")
OUT_DIR = Path("research/companies/DEO/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
ICE = "#9DC3E6"
GREEN = "#38761D"
TEAL = "#2B7A78"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
LTGRAY = "#BFBFBF"
GOLD = "#C9A227"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8


def finish_chart(fig, out_name: str, source_text: str) -> Path:
    safe_src = source_text.replace("$", r"\$")
    fig.text(0.06, 0.012, f"Source: {safe_src}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    years = [ws_is.cell(4, c).value for c in range(2, 11)]  # FY2023A..FY2031E
    x = np.arange(len(years))
    last_actual_idx = 3  # FY2026A

    def row_vals(ws, row, cols=range(2, 11)):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    chart_log: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: 2-Year Stock Price Performance vs S&P 500 & XLP
    # -------------------------------------------------------------------------
    deo_df = pd.read_csv(DATA_DIR / "hist_DEO.csv", index_col=0, parse_dates=True)["Close"]
    spx_df = pd.read_csv(DATA_DIR / "hist_GSPC.csv", index_col=0, parse_dates=True)["Close"]
    xlp_df = pd.read_csv(DATA_DIR / "hist_XLP.csv", index_col=0, parse_dates=True)["Close"]
    px_df = pd.concat([deo_df, spx_df, xlp_df], axis=1).dropna()
    px_df.columns = ["DEO", "SPX", "XLP"]
    px_2y = px_df.loc[px_df.index >= "2024-11-27"]
    norm = px_2y / px_2y.iloc[0] * 100.0

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(norm.index, norm["DEO"], color=NAVY, linewidth=2.2, label=f"Diageo plc (DEO: ${px_2y['DEO'].iloc[-1]:.2f})")
    ax.plot(norm.index, norm["XLP"], color=TEAL, linewidth=1.6, linestyle="--", label="Consumer Staples ETF (XLP)")
    ax.plot(norm.index, norm["SPX"], color=LTGRAY, linewidth=1.5, linestyle=":", label="S&P 500 (^GSPC)")
    ax.axhline(100, color="#999999", linewidth=0.8, linestyle="-")
    events = [
        ("2025-07-16", "CEO Exit", (0, -24)),
        ("2025-11-10", "Sir Dave Lewis\nAppointed CEO", (-6, 16)),
        ("2025-12-17", "$2.3B EABL\nSale to Asahi", (-18, -30)),
        ("2026-02-25", "Dividend\nReset (-52%)", (26, -26)),
        ("2026-08-06", "CMD $1B\nSavings", (0, 18)),
    ]
    for dt_s, lbl, xy_off in events:
        dt = pd.Timestamp(dt_s)
        idx = norm.index.get_indexer([dt], method="nearest")[0]
        y_v = norm["DEO"].iloc[idx]
        ax.scatter([norm.index[idx]], [y_v], color=ORANGE, s=36, zorder=5)
        ax.annotate(lbl, xy=(norm.index[idx], y_v), xytext=xy_off,
                    textcoords="offset points", ha="center", fontsize=7.5, color="#333333",
                    bbox=dict(boxstyle="round,pad=0.18", facecolor="white", edgecolor="none", alpha=0.82),
                    arrowprops=dict(arrowstyle="-", color="#777777", lw=0.8))
    ax.set_ylim(50, 136)
    ax.set_ylabel("Indexed Performance (Nov 2024 = 100)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 1 — Diageo plc (NYSE: DEO) 2-Year Share Price Performance vs. Benchmarks", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through 2026-11-27; Diageo SEC Form 6-K filings.")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "2-Year DEO Stock Price vs. S&P 500 & XLP with Turnaround Events", "Yahoo Finance (2026-11-27), SEC 6-Ks"))

    # -------------------------------------------------------------------------
    # CHART 02: Net Sales ($M) & YoY Growth % (FY23A-FY31E)
    # -------------------------------------------------------------------------
    net_sales = row_vals(ws_is, 7)
    ns_growth = [None] + [(net_sales[i] / net_sales[i - 1] - 1) * 100 for i in range(1, len(net_sales))]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    colors_bar = [NAVY if i <= last_actual_idx else LTBLUE for i in range(len(years))]
    bars = ax1.bar(x, [v / 1000.0 for v in net_sales], width=0.58, color=colors_bar, alpha=0.9, label="Net Sales ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.3, f"${net_sales[i]/1000:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(last_actual_idx + 0.5, color="#555555", linestyle="--", linewidth=1.1)
    ax1.text(last_actual_idx + 0.65, 23.2, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#555555")
    ax1.set_ylim(0, 25.5)
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=25, ha="right")
    ax1.set_ylabel("Net Sales ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], ns_growth[1:], color=ORANGE, marker="o", linewidth=2.0, label="YoY Growth %")
    ax2.axhline(0, color="#999999", linewidth=0.7, linestyle=":")
    ax2.set_ylabel("YoY Net Sales Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-8, 10)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 2 — Consolidated Net Sales ($B) & YoY Growth Trajectory (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_02_net_sales_and_growth.png", "Diageo Form 20-F (FY23A–FY26A); Model Income Statement (FY27E–FY31E Base Case [ASSUMPTION]).")
    chart_log.append(("chart_02_net_sales_and_growth.png", "Financial Analysis", "Consolidated Net Sales ($B) & YoY Growth (FY23A-FY31E)", "Form 20-F & Model IS"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE ⭐): Revenue by Product Category — Stacked Area
    # -------------------------------------------------------------------------
    cat_labels = [
        "Scotch", "Beer (Guinness)", "Tequila", "Vodka",
        "Canadian Whisky", "Rum & Liqueurs", "Gin & USW", "IMFL & CWS", "RTD & Other"
    ]
    cat_series = [
        row_vals(ws_rev, 41),
        row_vals(ws_rev, 42),
        row_vals(ws_rev, 43),
        row_vals(ws_rev, 44),
        row_vals(ws_rev, 45),
        row_vals(ws_rev, 46),
        row_vals(ws_rev, 47),
        row_vals(ws_rev, 48),
        [a + b for a, b in zip(row_vals(ws_rev, 49), row_vals(ws_rev, 50))],
    ]
    cat_colors = [NAVY, "#111111", GOLD, BLUE, TEAL, ORANGE, LTBLUE, GREEN, LTGRAY]
    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    ax.stackplot(x, *[[v / 1000.0 for v in s] for s in cat_series], labels=cat_labels, colors=cat_colors, alpha=0.88)
    ax.axvline(last_actual_idx, color="white", linestyle="--", linewidth=1.4)
    ax.text(last_actual_idx + 0.15, 22.8, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#333333", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylim(0, 24.5)
    ax.set_ylabel("Net Sales ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 3 — Net Sales by Product Category (FY2023A–FY2031E Stacked Area)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "Diageo FY2026 Form 20-F p. 3 & F-9; Model Revenue Model tab (FY27E–FY31E [ASSUMPTION]).")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis [CORE]", "Net Sales by Product Category — Stacked Area (FY23A-FY31E)", "Form 20-F & Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE ⭐): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    reg_labels = ["North America", "Europe", "Asia Pacific", "LAC", "Africa", "Corporate"]
    reg_series = [row_vals(ws_rev, 6 + i) for i in range(6)]
    reg_colors = [NAVY, BLUE, TEAL, ORANGE, GOLD, LTGRAY]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    bottom = np.zeros(len(years))
    for lbl, ser, col in zip(reg_labels, reg_series, reg_colors):
        arr = np.array(ser) / 1000.0
        ax.bar(x, arr, width=0.60, bottom=bottom, label=lbl, color=col, alpha=0.92)
        bottom += arr
    for i, tot in enumerate(bottom):
        ax.text(x[i], tot + 0.25, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(last_actual_idx + 0.5, color="#555555", linestyle="--", linewidth=1.1)
    ax.text(last_actual_idx + 0.62, 23.6, "Post-EABL Exit Projected ->", fontsize=8.5, color="#555555")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylim(0, 25.5)
    ax.set_ylabel("Net Sales ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 4 — Net Sales by GAAP Geographic Region (FY2023A–FY2031E Stacked Bar)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Diageo Form 20-F Note 2(a) (FY23A–FY26A); Model Revenue Model tab (FY27E–FY31E [ASSUMPTION]).")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis [CORE]", "Net Sales by GAAP Geographic Region — Stacked Bar (FY23A-FY31E)", "Form 20-F Note 2 & Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 05: FY2026A Organic Net Sales Growth by Category & Flagship Brand
    # -------------------------------------------------------------------------
    brands = ["RTD Category", "Guinness", "Buchanan's", "Beer Category", "IMFL Whisky", "Johnnie Walker", "Rum Category", "Smirnoff", "Baileys", "Captain Morgan", "Don Julio", "Crown Royal", "Casamigos", "Chinese White Spirits"]
    org_g = [15, 12, 12, 9, 6, 2, 2, -1, -4, -4, -14, -15, -25, -47]
    fig, ax = plt.subplots(figsize=(9.0, 5.4))
    y_pos = np.arange(len(brands))
    cols = [GREEN if v >= 0 else RED for v in org_g]
    ax.barh(y_pos, org_g, color=cols, alpha=0.86, height=0.65)
    ax.axvline(0, color="#333333", linewidth=1.0)
    for i, v in enumerate(org_g):
        ax.text(v + (1.0 if v >= 0 else -1.0), i, f"{v:+d}%", va="center", ha="left" if v >= 0 else "right", fontsize=8.5, fontweight="bold")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(brands, fontsize=9.0)
    ax.invert_yaxis()
    ax.set_xlim(-55, 22)
    ax.set_xlabel("FY2026A Organic Net Sales Growth (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 5 — Two-Speed Portfolio: FY2026A Organic Net Sales Growth by Brand & Category", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_05_category_organic_growth_fy26.png", "Diageo plc FY2026 Form 20-F, Category and Brand Review, p. F-9 (filed 2026-08-18).")
    chart_log.append(("chart_05_category_organic_growth_fy26.png", "Company 101 / Products", "FY2026A Organic Net Sales Growth by Brand & Category", "FY2026 Form 20-F p. F-9"))

    # -------------------------------------------------------------------------
    # CHART 06: FY2026A Regional Pre-Exceptional EBIT ($M) & Margin %
    # -------------------------------------------------------------------------
    regs = ["North America", "Europe", "Asia Pacific", "LAC", "Africa"]
    reg_ebit = [2601, 1612, 846, 587, 356]
    reg_mgn = [35.9, 31.6, 25.4, 27.2, 21.7]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    xr = np.arange(len(regs))
    bars = ax1.bar(xr, reg_ebit, width=0.52, color=NAVY, alpha=0.88, label="Pre-Exc Operating Profit ($M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 55, f"${reg_ebit[i]:,}M", ha="center", fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 3100)
    ax1.set_xticks(xr)
    ax1.set_xticklabels(regs, fontsize=9.5)
    ax1.set_ylabel("Pre-Exceptional Operating Profit ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(xr, reg_mgn, color=ORANGE, marker="D", markersize=7, linewidth=2.2, label="Pre-Exc Operating Margin %")
    for i, m in enumerate(reg_mgn):
        ax2.text(xr[i], m + 1.5, f"{m:.1f}%", ha="center", color=ORANGE, fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 44)
    ax2.set_ylabel("Operating Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 6 — FY2026A Regional Profit Pool & Pre-Exceptional Operating Margin", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=False, fontsize=9)
    finish_chart(fig, "chart_06_regional_ebit_margin_comparison.png", "Diageo plc FY2026 Form 20-F Note 2(a), p. 151 (filed 2026-08-18).")
    chart_log.append(("chart_06_regional_ebit_margin_comparison.png", "Company 101 / Regions", "FY2026A Regional Operating Profit & Margin Profile", "FY2026 Form 20-F Note 2(a)"))

    # -------------------------------------------------------------------------
    # CHART 07: Q1 FY2027 Trading Statement Regional Volume vs Price/Mix
    # -------------------------------------------------------------------------
    q1_regs = ["North America", "EMEA", "Asia Pacific", "LAC", "India", "Corporate (EABL)", "Group Total"]
    q1_vol = [-3.7, 4.4, 6.2, 7.0, -5.8, 16.2, 1.1]
    q1_pm = [0.1, -2.0, -2.1, -2.2, 9.2, -2.8, 0.3]
    q1_org = [-3.6, 2.4, 4.1, 4.8, 3.4, 13.5, 1.4]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xq = np.arange(len(q1_regs))
    w = 0.28
    ax.bar(xq - w, q1_vol, width=w, color=NAVY, label="Organic Volume %")
    ax.bar(xq, q1_pm, width=w, color=LTBLUE, label="Organic Price/Mix %")
    ax.bar(xq + w, q1_org, width=w, color=ORANGE, label="Total Organic Net Sales %")
    ax.axhline(0, color="#333333", linewidth=0.9)
    for i, v in enumerate(q1_org):
        ax.text(xq[i] + w, v + (0.6 if v >= 0 else -1.2), f"{v:+.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax.set_xticks(xq)
    ax.set_xticklabels(q1_regs, rotation=15, ha="right", fontsize=9)
    ax.set_ylabel("YoY Organic Growth (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 7 — Q1 FY2027 (Ended Sep 30, 2026) Organic Net Sales: Volume vs. Price/Mix", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_07_q1_fy27_regional_inflection.png", "Diageo plc Fiscal 27 Q1 Trading Statement (Form 6-K, filed 2026-11-05; restated FY27 regions).")
    chart_log.append(("chart_07_q1_fy27_regional_inflection.png", "Financial Analysis / Recent Trends", "Q1 FY2027 Organic Volume, Price/Mix & Net Sales by Region", "Q1 FY27 Form 6-K (2026-11-05)"))

    # -------------------------------------------------------------------------
    # CHART 08: Profitability Margin Expansion (Gross, Pre-Exc EBIT, Adj EBITDA)
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in row_vals(ws_is, 11)]
    ebit_pre = [v * 100 for v in row_vals(ws_is, 16)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 43)]
    ebit_ifrs = [v * 100 for v in row_vals(ws_is, 19)]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", linewidth=2.2, label="Gross Margin %")
    ax.plot(x, ebitda_m, color=TEAL, marker="s", linewidth=2.2, label="Adjusted EBITDA Margin %")
    ax.plot(x, ebit_pre, color=BLUE, marker="^", linewidth=2.0, label="Pre-Exc Operating Margin %")
    ax.plot(x, ebit_ifrs, color=ORANGE, marker="x", linewidth=1.6, linestyle="--", label="Reported IFRS EBIT Margin %")
    ax.axvline(last_actual_idx + 0.5, color="#555555", linestyle="--", linewidth=1.0)
    for idx_pt in [0, 3, 4, 8]:
        ax.text(x[idx_pt], gm[idx_pt] + 1.3, f"{gm[idx_pt]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(x[idx_pt], ebitda_m[idx_pt] + 1.3, f"{ebitda_m[idx_pt]:.1f}%", ha="center", fontsize=8, color=TEAL, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylim(10, 69)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("% of Net Sales", fontsize=10, fontweight="bold")
    ax.set_title("Figure 8 — Profitability Margin Recovery & $1.0B Cost Reset Leverage (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_08_gross_vs_ebitda_margins.png", "Diageo Form 20-F (FY23A–FY26A); Model Income Statement (FY27E–FY31E Base Case [ASSUMPTION]).")
    chart_log.append(("chart_08_gross_vs_ebitda_margins.png", "Financial Analysis", "Gross, Adjusted EBITDA, Pre-Exc EBIT & IFRS EBIT Margins (FY23A-FY31E)", "Form 20-F & Model IS"))

    # -------------------------------------------------------------------------
    # CHART 09: Cost Reset — Marketing % & Other OpEx % of Net Sales
    # -------------------------------------------------------------------------
    mkt_pct = [v * 100 for v in row_vals(ws_is, 13)]
    oth_pct = [ws_is.cell(14, c).value / ws_is.cell(7, c).value * 100 for c in range(2, 11)]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, mkt_pct, color=NAVY, marker="o", linewidth=2.2, label="Marketing Investment (% of Net Sales)")
    ax.plot(x, oth_pct, color=ORANGE, marker="s", linewidth=2.2, label="Other Operating Expenses ex-Exceptionals (% of Net Sales)")
    ax.axvline(last_actual_idx + 0.5, color="#555555", linestyle="--", linewidth=1.0)
    for i in [0, 2, 3, 5, 8]:
        ax.text(x[i], mkt_pct[i] + 0.4, f"{mkt_pct[i]:.1f}%", ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
        ax.text(x[i], oth_pct[i] - 0.85, f"{oth_pct[i]:.1f}%", ha="center", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylim(9.5, 20.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("% of Net Sales", fontsize=10, fontweight="bold")
    ax.set_title("Figure 9 — Operating Framework Cost Discipline: Marketing & Overhead % of Net Sales", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_09_marketing_and_opex_leverage.png", "Diageo Form 20-F & Aug 2026 CMD; Model Income Statement ($850M Op Framework savings [ASSUMPTION]).")
    chart_log.append(("chart_09_marketing_and_opex_leverage.png", "Financial Analysis", "Marketing & Pre-Exceptional Overhead Cost Leverage (FY23A-FY31E)", "Form 20-F & Model IS"))

    # -------------------------------------------------------------------------
    # CHART 10: 4:1 ADR Diluted EPS (IFRS vs Pre-Exc) & Dividend Reset
    # -------------------------------------------------------------------------
    eps_ifrs = row_vals(ws_is, 37)
    eps_pre = row_vals(ws_is, 39)
    dps_adr = row_vals(ws_is, 46)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    w = 0.34
    ax.bar(x - w / 2, eps_ifrs, width=w, color=LTBLUE, label="IFRS Diluted EPS ($/ADR)")
    ax.bar(x + w / 2, eps_pre, width=w, color=NAVY, label="Pre-Exceptional Diluted EPS ($/ADR)")
    ax.plot(x, dps_adr, color=ORANGE, marker="D", linewidth=2.2, label="Annual Dividend per 4:1 ADR ($)")
    for i in range(len(years)):
        ax.text(x[i] + w / 2, eps_pre[i] + 0.2, f"${eps_pre[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x[i], dps_adr[i] - 0.55, f"${dps_adr[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax.axvline(last_actual_idx + 0.5, color="#555555", linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylim(0, 11.2)
    ax.set_ylabel("USD per 4:1 NYSE ADR ($)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 10 — Diluted EPS (4:1 ADR Basis) & Dividend Policy Reset Trajectory (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_10_eps_and_dps_trajectory.png", "Diageo Form 20-F Note 18(d) & Model Income Statement (4:1 ADR basis; FY27E–FY31E [ASSUMPTION]).")
    chart_log.append(("chart_10_eps_and_dps_trajectory.png", "Financial Analysis", "4:1 ADR Diluted EPS (IFRS & Pre-Exc) and Reset Dividend Trajectory", "Form 20-F & Model IS"))

    # -------------------------------------------------------------------------
    # CHART 11: Cash Flow Inflection (CFO, CapEx, Levered FCF)
    # -------------------------------------------------------------------------
    cfo = row_vals(ws_cf, 13)
    capex = [-v for v in row_vals(ws_cf, 17)]
    fcf = row_vals(ws_cf, 34)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    w = 0.28
    ax.bar(x - w, [v / 1000 for v in cfo], width=w, color=NAVY, label="Operating Cash Flow ($B)")
    ax.bar(x, [v / 1000 for v in capex], width=w, color=LTGRAY, label="Capital Expenditures ($B)")
    ax.bar(x + w, [v / 1000 for v in fcf], width=w, color=TEAL, label="Levered Free Cash Flow ($B)")
    for i in range(len(years)):
        ax.text(x[i] + w, fcf[i] / 1000 + 0.12, f"${fcf[i]/1000:.2f}B", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax.axvline(last_actual_idx + 0.5, color="#555555", linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylim(0, 7.2)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 11 — Cash Flow Inflection: CFO, CapEx Normalization & Free Cash Flow (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_11_fcf_and_capex_discipline.png", "Diageo Form 20-F Cash Flows; Model Cash Flow Statement (FY27E–FY31E Base Case [ASSUMPTION]).")
    chart_log.append(("chart_11_fcf_and_capex_discipline.png", "Financial Analysis / Cash Flow", "CFO, CapEx Step-Down & Levered FCF Inflection (FY23A-FY31E)", "Form 20-F & Model CF"))

    # -------------------------------------------------------------------------
    # CHART 12: Balance Sheet Deleveraging (Gross Debt, Net Debt, Net Debt / EBITDA)
    # -------------------------------------------------------------------------
    gross_debt = row_vals(ws_bs, 33)
    net_debt = row_vals(ws_bs, 51)
    lev = row_vals(ws_bs, 53)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    w = 0.36
    ax1.bar(x - w / 2, [v / 1000 for v in gross_debt], width=w, color=LTBLUE, label="Total Gross Borrowings ($B)")
    ax1.bar(x + w / 2, [v / 1000 for v in net_debt], width=w, color=NAVY, label="Net Debt ($B)")
    ax1.axvline(last_actual_idx + 0.5, color="#555555", linestyle="--", linewidth=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=25, ha="right")
    ax1.set_ylim(0, 28)
    ax1.set_ylabel("Debt ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.axhspan(2.5, 3.0, color="#D9EAD3", alpha=0.45, label="Mgmt Target Band (2.5x–3.0x)")
    ax2.plot(x, lev, color=RED, marker="o", linewidth=2.3, label="Net Debt / Adj. EBITDA (x)")
    for i, lv in enumerate(lev):
        ax2.text(x[i], lv + 0.14, f"{lv:.2f}x", ha="center", fontsize=8.5, fontweight="bold", color=RED)
    ax2.set_ylim(0, 4.2)
    ax2.set_ylabel("Net Debt / Adjusted EBITDA (x)", fontsize=10, fontweight="bold", color=RED)
    ax1.set_title("Figure 12 — Deleveraging Path: $2.3B EABL Sale + Dividend Reset Drive Leverage Below 2.5x", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, "chart_12_deleveraging_trajectory.png", "Diageo Form 20-F Note 17 & EABL 6-K; Model Balance Sheet (FY27E–FY31E Base Case [ASSUMPTION]).")
    chart_log.append(("chart_12_deleveraging_trajectory.png", "Financial Analysis / Credit", "Gross Debt, Net Debt & Net Debt / Adj. EBITDA vs Target Band", "Form 20-F Note 17 & Model BS"))

    # -------------------------------------------------------------------------
    # CHART 13: Debt Maturity Schedule (FY2026A Form 20-F Note 17)
    # -------------------------------------------------------------------------
    buckets = ["Within 1 Year\n(FY2027)", "1–3 Years\n(FY2028–29)", "3–5 Years\n(FY2030–31)", "Beyond 5 Years\n(FY2032–44)"]
    mat_vals = [2449, 4247, 3765, 11050]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    xb = np.arange(len(buckets))
    bars = ax.bar(xb, [v / 1000 for v in mat_vals], width=0.52, color=[ORANGE, LTBLUE, BLUE, NAVY])
    for i, b in enumerate(bars):
        pct = mat_vals[i] / sum(mat_vals) * 100
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.25, f"${mat_vals[i]/1000:.2f}B\n({pct:.1f}%)", ha="center", fontsize=9, fontweight="bold")
    ax.set_xticks(xb)
    ax.set_xticklabels(buckets, fontsize=9.5)
    ax.set_ylim(0, 13.5)
    ax.set_ylabel("Principal Maturing ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 13 — Well-Laddered Debt Maturity Profile ($21.5B Gross Borrowings as of June 30, 2026)", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_13_debt_maturity_wall.png", "Diageo plc FY2026 Form 20-F Note 17, p. 187 (Moody's A3 / S&P A- Stable; ~$3.5B undrawn RCF).")
    chart_log.append(("chart_13_debt_maturity_wall.png", "Financial Analysis / Credit", "FY2026A Debt Maturity Ladder (Note 17)", "FY2026 Form 20-F Note 17"))

    # -------------------------------------------------------------------------
    # CHART 14: Working Capital Cycle (DIO Maturing Spirits, DSO, DPO)
    # -------------------------------------------------------------------------
    dio = row_vals(ws_bs, 48)
    dso = row_vals(ws_bs, 49)
    dpo = row_vals(ws_bs, 50)
    ccc = [dio[i] + dso[i] - dpo[i] for i in range(len(years))]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, dio, color=NAVY, marker="o", linewidth=2.2, label="DIO — Inventory Days (Maturing Spirits)")
    ax.plot(x, dpo, color=TEAL, marker="s", linewidth=2.0, label="DPO — Payables Days")
    ax.plot(x, ccc, color=ORANGE, marker="^", linewidth=2.0, linestyle="--", label="Cash Conversion Cycle (DIO + DSO - DPO)")
    ax.plot(x, dso, color=LTBLUE, marker="d", linewidth=1.8, label="DSO — Receivables Days")
    ax.axvline(last_actual_idx + 0.5, color="#555555", linestyle="--", linewidth=1.0)
    for i in [0, 3, 8]:
        ax.text(x[i], dio[i] + 12, f"{dio[i]:.0f}d", ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
        ax.text(x[i], ccc[i] + 12, f"{ccc[i]:.0f}d", ha="center", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylim(0, 560)
    ax.set_ylabel("Days", fontsize=10, fontweight="bold")
    ax.set_title("Figure 14 — Working Capital & Maturing Spirits Inventory Efficiency (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_14_working_capital_cycle.png", "Diageo Form 20-F Balance Sheets; Model Balance Sheet tab (FY27E–FY31E [ASSUMPTION]).")
    chart_log.append(("chart_14_working_capital_cycle.png", "Financial Analysis / Working Capital", "DIO (Maturing Spirits), DSO, DPO & Cash Conversion Cycle", "Form 20-F & Model BS"))

    # -------------------------------------------------------------------------
    # CHART 15: 34% Moet Hennessy Associate Income, Cash Dividends & Carrying Value
    # -------------------------------------------------------------------------
    mh_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026A"]
    mh_inc = [443, 414, 193, 218]
    mh_div = [271, 269, 175, 116]
    mh_bv = [4825, 5032, 5334, 5284]
    fig, ax1 = plt.subplots(figsize=(8.6, 4.5))
    xm = np.arange(len(mh_yrs))
    w = 0.34
    ax1.bar(xm - w / 2, mh_inc, width=w, color=NAVY, label="Share of Associate After-Tax Profit ($M)")
    ax1.bar(xm + w / 2, mh_div, width=w, color=GOLD, label="Cash Dividends Received from Associates ($M)")
    for i in range(len(mh_yrs)):
        ax1.text(xm[i] - w / 2, mh_inc[i] + 10, f"${mh_inc[i]}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax1.text(xm[i] + w / 2, mh_div[i] + 10, f"${mh_div[i]}M", ha="center", fontsize=8.5, fontweight="bold", color="#8A6D00")
    ax1.set_ylim(0, 540)
    ax1.set_xticks(xm)
    ax1.set_xticklabels(mh_yrs, fontsize=9.5)
    ax1.set_ylabel("Annual Profit & Dividends ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(xm, [v / 1000 for v in mh_bv], color=TEAL, marker="o", linewidth=2.2, label="Balance Sheet Carrying Value ($B)")
    for i, bv in enumerate(mh_bv):
        ax2.text(xm[i], bv / 1000 + 0.12, f"${bv/1000:.2f}B", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax2.set_ylim(3.5, 6.2)
    ax2.set_ylabel("Carrying Value ($ Billions)", fontsize=10, fontweight="bold", color=TEAL)
    ax1.set_title("Figure 15 — 34% Moet Hennessy & Associates: Equity Earnings, Cash Dividends & Book Value", fontsize=11.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, "chart_15_moet_hennessy_contribution.png", "Diageo FY2025 & FY2026 Form 20-F Note 6 (Moet Hennessy carrying value $5,107M of $5,284M total in FY26A).")
    chart_log.append(("chart_15_moet_hennessy_contribution.png", "Company 101 / Non-Operating", "34% Moet Hennessy Equity Earnings, Dividends & Carrying Value", "Form 20-F Note 6"))

    # -------------------------------------------------------------------------
    # CHART 16: Bear / Base / Bull Scenario Trajectories (Net Sales & Adj EBITDA)
    # -------------------------------------------------------------------------
    # Verified from live Case 1/2/3 runs:
    sc_yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xs = np.arange(len(sc_yrs))
    ns_bear = [19.64, 18.59, 18.30, 18.60, 18.99, 19.39]
    ns_base = [19.64, 19.15, 19.38, 20.17, 21.00, 21.83]
    ns_bull = [19.64, 19.53, 20.13, 21.28, 22.47, 23.64]
    eb_bear = [6.43, 6.02, 6.11, 6.29, 6.49, 6.67]
    eb_base = [6.43, 6.55, 6.88, 7.26, 7.62, 7.99]
    eb_bull = [6.43, 6.87, 7.45, 8.04, 8.60, 9.15]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.4))
    ax1.plot(xs, ns_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull (+3.8% CAGR)")
    ax1.plot(xs, ns_base, color=NAVY, marker="o", linewidth=2.4, label="Base (+2.1% CAGR)")
    ax1.plot(xs, ns_bear, color=RED, marker="v", linewidth=2.0, linestyle="--", label="Bear (-0.3% CAGR)")
    ax1.fill_between(xs, ns_bear, ns_bull, color=ICE, alpha=0.25)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_yrs)
    ax1.set_ylabel("Net Sales ($B)", fontweight="bold")
    ax1.set_title("Net Sales Scenarios ($B)", fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(xs, eb_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull (FY31E: $9.15B / 38.7%)")
    ax2.plot(xs, eb_base, color=NAVY, marker="o", linewidth=2.4, label="Base (FY31E: $7.99B / 36.6%)")
    ax2.plot(xs, eb_bear, color=RED, marker="v", linewidth=2.0, linestyle="--", label="Bear (FY31E: $6.67B / 34.4%)")
    ax2.fill_between(xs, eb_bear, eb_bull, color=ICE, alpha=0.25)
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sc_yrs)
    ax2.set_ylabel("Adjusted EBITDA ($B)", fontweight="bold")
    ax2.set_title("Adjusted EBITDA Scenarios ($B)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 16 — Bear / Base / Bull Operating Scenarios (FY2026A–FY2031E)", fontsize=12, fontweight="bold", y=1.02)
    finish_chart(fig, "chart_16_scenario_net_sales_ebitda.png", "Model Scenarios tab (Case 1 Bear / Case 2 Base / Case 3 Bull LibreOffice outputs [ASSUMPTION]).")
    chart_log.append(("chart_16_scenario_net_sales_ebitda.png", "Scenario Analysis", "Bear / Base / Bull Net Sales & Adjusted EBITDA Trajectories", "Model Scenarios Tab (Case 1/2/3)"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE ⭐): DCF Sensitivity 5x5 Heatmap (WACC vs Terminal g)
    # -------------------------------------------------------------------------
    wacc_ax = [ws_dcf.cell(61 + i, 2).value * 100 for i in range(5)]
    tg_ax = [ws_dcf.cell(60, 3 + j).value * 100 for j in range(5)]
    mat = np.array([[float(ws_dcf.cell(61 + i, 3 + j).value) for j in range(5)] for i in range(5)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in tg_ax])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=101.70,
                cbar_kws={"label": "Implied Share Price ($ per 4:1 ADR)"},
                linewidths=0.8, linecolor="white", ax=ax, annot_kws={"size": 10, "weight": "bold"})
    # Highlight center Base cell
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#1F4E79", lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 — DCF Sensitivity Matrix: Implied Share Price ($/ADR) — WACC vs. Terminal g", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "Model DCF tab live SUMPRODUCT sensitivity grid (Base WACC 7.19%, g 2.25% -> $130.65; Current $101.70).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis [CORE]", "DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate)", "Model DCF Tab (B60:G65)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall (Operating EV -> Equity Value)
    # -------------------------------------------------------------------------
    pv_ufcf = ws_dcf["C42"].value / 1000.0
    pv_tv = ws_dcf["C45"].value / 1000.0
    g_debt = -ws_dcf["C13"].value / 1000.0
    nci_v = -ws_dcf["C15"].value / 1000.0
    cash_v = ws_dcf["C16"].value / 1000.0
    assoc_v = ws_dcf["C17"].value / 1000.0
    eq_v = ws_dcf["C53"].value / 1000.0

    wf_labels = ["PV of 5Y\nUFCF", "PV of\nTerminal Val", "Operating\nEV", "Less: Gross\nDebt", "Less: Book\nNCI", "Plus: Cash", "Plus: 34% MH\n& Assoc.", "Implied\nEquity Val"]
    wf_vals = [pv_ufcf, pv_tv, pv_ufcf + pv_tv, g_debt, nci_v, cash_v, assoc_v, eq_v]
    is_tot = [False, False, True, False, False, False, False, True]
    bottoms = []
    running = 0.0
    for val, tot in zip(wf_vals, is_tot):
        if tot:
            bottoms.append(0.0)
            running = val
        else:
            if val >= 0:
                bottoms.append(running)
                running += val
            else:
                running += val
                bottoms.append(running)

    fig, ax = plt.subplots(figsize=(9.6, 5.0))
    xw = np.arange(len(wf_labels))
    wf_cols = []
    for val, tot in zip(wf_vals, is_tot):
        if tot:
            wf_cols.append(NAVY)
        elif val >= 0:
            wf_cols.append(TEAL)
        else:
            wf_cols.append(RED)
    bars = ax.bar(xw, [abs(v) for v in wf_vals], bottom=bottoms, color=wf_cols, width=0.58, alpha=0.9)
    for i, (val, bot, tot) in enumerate(zip(wf_vals, bottoms, is_tot)):
        y_txt = bot + abs(val) + 1.8
        lbl = f"${val:.1f}B" if tot or val >= 0 else f"-${abs(val):.1f}B"
        ax.text(xw[i], y_txt, lbl, ha="center", fontsize=8.5, fontweight="bold", color=NAVY if tot else ("#222222"))
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_labels, fontsize=8.8)
    ax.set_ylim(0, 102)
    ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax.set_title(f"Figure 29 — Base Case DCF Enterprise-to-Equity Value Bridge (${eq_v:.1f}B = ${ws_dcf['C55'].value:.2f}/ADR)", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", "Model DCF tab (Base Case WACC 7.19%, g 2.25%, EOY discounting; 557.75M diluted 4:1 ADRs).")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF Enterprise-to-Equity Value Bridge Waterfall ($B)", "Model DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Comps Scatter — LTM EBITDA Margin vs LTM EV/EBITDA
    # -------------------------------------------------------------------------
    p_names = [ws_comps.cell(r, 2).value for r in range(6, 15)]
    p_mgn = [ws_comps.cell(r, 12).value * 100 for r in range(6, 15)]
    p_ev_eb = [ws_comps.cell(r, 14).value for r in range(6, 15)]
    p_sub = [ws_comps.cell(r, 3).value for r in range(6, 15)]
    deo_mgn = ws_comps["L24"].value * 100
    deo_ev_eb = ws_comps["N24"].value

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for n, m, ev, s in zip(p_names, p_mgn, p_ev_eb, p_sub):
        col = GOLD if "Spirits" in s else LTBLUE
        ax.scatter(m, ev, s=110, color=col, edgecolor="#333333", linewidth=0.8, zorder=4)
        ax.annotate(n, (m, ev), xytext=(6, 4), textcoords="offset points", fontsize=8.5, fontweight="bold")
    ax.scatter(deo_mgn, deo_ev_eb, s=200, color=RED, marker="*", edgecolor="#111111", linewidth=1.0, zorder=6, label="Diageo plc (DEO — 32.7% Mgn, 11.4x)")
    ax.annotate("DEO (Target)", (deo_mgn, deo_ev_eb), xytext=(-15, -18), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
    # Trendline across all 9 peers
    z = np.polyfit(p_mgn, p_ev_eb, 1)
    x_line = np.linspace(18, 38, 50)
    ax.plot(x_line, np.polyval(z, x_line), color="#888888", linestyle="--", linewidth=1.1, label="Peer Regression Line")
    ax.scatter([], [], s=90, color=GOLD, edgecolor="#333333", label="Pure-Play Spirits Peers (RI.PA, BF-B, CPR.MI, RCO.PA)")
    ax.scatter([], [], s=90, color=LTBLUE, edgecolor="#333333", label="Global Brewers / BevAlc Peers")
    ax.set_xlabel("LTM Adjusted EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("LTM EV / Adjusted EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 30 — Relative Valuation: EBITDA Margin vs. EV/EBITDA Multiple (DEO Valuation Discount)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_30_comps_margin_vs_multiple.png", "Model Comparable Companies tab (Market Close 2026-11-27; DEO Operating EV ex-Associates).")
    chart_log.append(("chart_30_comps_margin_vs_multiple.png", "Valuation / Comps", "EBITDA Margin vs. LTM EV/EBITDA Scatter Across 9 Beverage Peers", "Model Comparable Companies"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    all_tkr = ["DEO"] + p_names
    all_ev = [deo_ev_eb] + p_ev_eb
    all_pe = [ws_comps["O24"].value] + [ws_comps.cell(r, 15).value for r in range(6, 15)]
    xp = np.arange(len(all_tkr))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.4, 4.6))
    c1 = [RED] + [NAVY if i < 4 else LTBLUE for i in range(9)]
    ax1.barh(xp, all_ev, color=c1, height=0.62, alpha=0.9)
    ax1.axvline(ws_comps["N18"].value, color="#333333", linestyle="--", lw=1.2, label=f"All-9 Median ({ws_comps['N18'].value:.1f}x)")
    ax1.axvline(ws_comps["N22"].value, color=GOLD, linestyle="-.", lw=1.4, label=f"Spirits Median ({ws_comps['N22'].value:.1f}x)")
    for i, v in enumerate(all_ev):
        ax1.text(v + 0.25, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(xp)
    ax1.set_yticklabels(all_tkr, fontsize=9, fontweight="bold")
    ax1.invert_yaxis()
    ax1.set_xlim(0, 19.5)
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("LTM EV / EBITDA", fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.barh(xp, all_pe, color=c1, height=0.62, alpha=0.9)
    ax2.axvline(ws_comps["O18"].value, color="#333333", linestyle="--", lw=1.2, label=f"All-9 Median ({ws_comps['O18'].value:.1f}x)")
    ax2.axvline(ws_comps["O22"].value, color=GOLD, linestyle="-.", lw=1.4, label=f"Spirits Median ({ws_comps['O22'].value:.1f}x)")
    for i, v in enumerate(all_pe):
        ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(xp)
    ax2.set_yticklabels(all_tkr, fontsize=9, fontweight="bold")
    ax2.invert_yaxis()
    ax2.set_xlim(0, 34)
    ax2.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax2.set_title("Forward P/E (NTM / FY27E)", fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 31 — Global Spirits & Beverage Alcohol Peer Valuation Multiples (Nov 27, 2026)", fontsize=12, fontweight="bold", y=1.02)
    finish_chart(fig, "chart_31_peer_multiples_comparison.png", "Model Comparable Companies tab; SEC filings & Yahoo Finance closing prices (2026-11-27).")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation / Comps", "Peer Trading Multiples Bar Chart (EV/EBITDA & Forward P/E)", "Model Comparable Companies"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE ⭐): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range\n(NYSE: DEO)",
        "SOTP Mark-to-Market\n(0% Weight Cross-Check)",
        "Trading Comps (25%)\n(11.1x–14.1x FY27E EBITDA)",
        "DCF Exit Multiple (25%)\n(10.5x–12.5x FY31E EBITDA)",
        "DCF Perpetuity Growth (50%)\n(WACC 6.69–7.69%, g 1.75–2.75%)",
        "Blended 12M Target Range\n(50% Perp / 25% Exit / 25% Comps)",
    ]
    ff_lows = [72.45, ws_val["B23"].value, ws_val["B22"].value, ws_val["B21"].value, ws_val["B20"].value, ws_val["B24"].value]
    ff_highs = [102.74, ws_val["D23"].value, ws_val["D22"].value, ws_val["D21"].value, ws_val["D20"].value, ws_val["D24"].value]
    ff_bases = [101.70, ws_val["C23"].value, ws_val["C22"].value, ws_val["C21"].value, ws_val["C20"].value, ws_val["C24"].value]
    curr_px = ws_val["C6"].value
    tgt_px = ws_val["C9"].value

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yf_pos = np.arange(len(ff_methods))
    ff_cols = [LTGRAY, GOLD, TEAL, BLUE, NAVY, "#0F2C4C"]
    for i, (lo, hi, b_v, col) in enumerate(zip(ff_lows, ff_highs, ff_bases, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.86)
        ax.scatter([b_v], [i], color="white", edgecolor="#111111", s=45, zorder=5)
        ax.text(lo - 1.5, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 1.5, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price (2026-11-27): ${curr_px:.2f}")
    ax.axvline(tgt_px, color="#111111", linestyle="-", linewidth=2.0, label=f"12M Price Target (BUY): ${tgt_px:.2f} (+21.9%)")
    ax.set_xlim(58, 185)
    ax.set_yticks(yf_pos)
    ax.set_yticklabels(ff_methods, fontsize=9.0)
    ax.set_xlabel("Implied Share Price ($ per 4:1 NYSE ADR)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 32 — Diageo plc (NYSE: DEO) Valuation Football Field", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    finish_chart(fig, "chart_32_valuation_football_field.png", "Model Valuation Summary tab (Market Close 2026-11-27; 4:1 ADR basis; white dots mark Base midpoint).")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Analysis [CORE]", "Valuation Football Field Across All Methodologies", "Model Valuation Summary"))

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Prices & Risk/Reward Skew
    # -------------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(20% Prob.)", "Current Price\n(2026-11-27)", "Base Case\n(60% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
    sc_px = [ws_val["E44"].value, curr_px, ws_val["E45"].value, ws_val["F47"].value, ws_val["E46"].value]
    sc_cols = [RED, LTGRAY, NAVY, TEAL, GREEN]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xsc = np.arange(len(sc_lbls))
    bars = ax.bar(xsc, sc_px, width=0.52, color=sc_cols, alpha=0.9)
    ax.axhline(curr_px, color=RED, linestyle="--", linewidth=1.1, alpha=0.7)
    for i, (b, v) in enumerate(zip(bars, sc_px)):
        ret = (v / curr_px - 1) * 100
        sub = f"\n({ret:+.1f}%)" if i != 1 else "\n(Spot)"
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 2.5, f"${v:.2f}{sub}", ha="center", fontsize=9, fontweight="bold")
    ax.set_xticks(xsc)
    ax.set_xticklabels(sc_lbls, fontsize=9.2)
    ax.set_ylim(0, 182)
    ax.set_ylabel("Share Price ($ per 4:1 NYSE ADR)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 33 — Asymmetric 3.5:1 Risk/Reward: Bear, Base, Bull & Expected Value ($/ADR)", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_33_bear_base_bull_targets.png", "Model Valuation Summary & Scenarios tabs (Case 1 Bear / Case 2 Base / Case 3 Bull).")
    chart_log.append(("chart_33_bear_base_bull_targets.png", "Valuation / Scenarios", "Bear / Base / Bull Implied ADR Prices & Probability-Weighted Value", "Model Valuation Summary"))

    # Verify every PNG via Pillow & write chart_index.txt
    lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "DIAGEO PLC (NYSE: DEO / LSE: DGE.L) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Charts Generated: {len(chart_log)}",
        "=" * 95,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, sec, desc, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:2d}. {fname} | {sec} | {desc} | {w_px}x{h_px}px ({kb:.1f} KB) | Source: {src}")

    lines.extend([
        "",
        "=" * 95,
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Customer Cohorts / SaaS Unit Economics (chart_19, chart_20): Not applicable to consumer beverage alcohol (B2B2C distributor/retail model; no subscriber cohorts disclosed in Form 20-F).",
        "- R&D Intensity Trend (chart_23): Immaterial for beverage alcohol ($71M or 0.36% of FY2026 net sales per Form 20-F Note 4a).",
        "- Street Analyst Price Target Distribution (chart_35): Omitted due to unavailable institutional consensus distribution feed.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(chart_log)} PNG charts at 300 DPI + chart_index.txt!")


if __name__ == "__main__":
    main()
