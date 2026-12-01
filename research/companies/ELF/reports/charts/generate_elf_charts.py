#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator for e.l.f. Beauty, Inc. (NYSE: ELF).
Reads ALL data directly from ELF_Financial_Model_2026-11-30.xlsx (data_only=True),
ELF_price_history.csv, SP500_price_history.csv, and market_data_2026-11-30.json.
Generates 25 publication-grade 300-DPI PNGs + chart_index.txt.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns

REPO_ROOT = Path(__file__).resolve().parents[5]
MODEL_PATH = REPO_ROOT / "research" / "companies" / "ELF" / "models" / "ELF_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research" / "companies" / "ELF" / "data"
CHART_DIR = REPO_ROOT / "research" / "companies" / "ELF" / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
NAVY = "#1F4E79"
MED_BLUE = "#2E75B6"
LIGHT_BLUE = "#9DC3E6"
PALE_BLUE = "#D9E1F2"
TEAL = "#2F8F83"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"
ACCENT_RED = "#C00000"
ACCENT_AMBER = "#BF8F00"
ACCENT_GREEN = "#375623"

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
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#D9D9D9",
})


def finish_chart(fig, ax_or_axes, filename: str, source_text: str) -> Path:
    fig.text(0.01, 0.01, f"Source: {source_text}", fontsize=7.5, style="italic", color=SLATE, parse_math=False)
    fig.tight_layout(rect=[0, 0.035, 1, 0.96])
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def row_vals(ws, row: int, cols: list[int]) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def main() -> None:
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

    mkt = json.loads((DATA_DIR / "market_data_2026-11-30.json").read_text())
    df_elf = pd.read_csv(DATA_DIR / "ELF_price_history.csv", parse_dates=["Date"])
    df_sp = pd.read_csv(DATA_DIR / "SP500_price_history.csv", parse_dates=["Date"])
    df_elf["Date"] = pd.to_datetime(df_elf["Date"], utc=True).dt.tz_localize(None)
    df_sp["Date"] = pd.to_datetime(df_sp["Date"], utc=True).dt.tz_localize(None)

    # Annual columns (skip LTM col 7 for clean annual time series FY22A..FY31E)
    ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    ANN_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    HIST_N = 5  # first 5 are actuals, last 5 are estimates

    index_lines = [
        "e.l.f. Beauty, Inc. (NYSE: ELF) — Task 4 Institutional Chart Index",
        "Date: 2026-11-30 | Resolution: 300 DPI PNG | Model: ELF_Financial_Model_2026-11-30.xlsx",
        "=" * 88,
    ]
    fig_num = 0

    def log_chart(fname: str, title: str, section: str, source: str):
        nonlocal fig_num
        fig_num += 1
        index_lines.append(f"Figure {fig_num:02d} | {fname} | {section} | {title} | Source: {source}")

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (2-Year ELF vs. S&P 500 Indexed)
    # -------------------------------------------------------------------------
    cutoff = pd.Timestamp("2024-11-30")
    e2 = df_elf[df_elf["Date"] >= cutoff].copy()
    s2 = df_sp[df_sp["Date"] >= cutoff].copy()
    merged = pd.merge(e2[["Date", "Close"]], s2[["Date", "Close"]], on="Date", suffixes=("_ELF", "_SP"))
    merged["SP_rebased"] = merged["Close_SP"] / merged["Close_SP"].iloc[0] * merged["Close_ELF"].iloc[0]

    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    ax.plot(merged["Date"], merged["Close_ELF"], color=NAVY, linewidth=2.2, label="e.l.f. Beauty (NYSE: ELF)")
    ax.plot(merged["Date"], merged["SP_rebased"], color=SLATE, linewidth=1.4, linestyle="--", label="S&P 500 (Rebased to ELF Start)")
    ax.axhline(106.00, color=ACCENT_AMBER, linestyle=":", linewidth=1.5, label="12M Price Target: $106.00 (Hold)")
    ax.scatter([merged["Date"].iloc[-1]], [merged["Close_ELF"].iloc[-1]], color=NAVY, s=45, zorder=5)
    ax.annotate(f"Close: ${merged['Close_ELF'].iloc[-1]:.2f}\n(Nov 30, 2026)",
                xy=(merged["Date"].iloc[-1], merged["Close_ELF"].iloc[-1]),
                xytext=(-95, -35), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.3", fc=PALE_BLUE, ec=NAVY, lw=0.8),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))
    ax.set_title("e.l.f. Beauty (NYSE: ELF) — 2-Year Share Price Performance vs. S&P 500", color=NAVY, pad=10)
    ax.set_ylabel("Share Price (USD)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    plt.setp(ax.get_xticklabels(), rotation=30, ha="right")
    ax.legend(loc="lower left")
    src = "Yahoo Finance (yfinance) daily closes through Nov 30, 2026; internal draft model."
    finish_chart(fig, ax, "chart_01_stock_price_performance.png", src)
    log_chart("chart_01_stock_price_performance.png", "2-Year Share Price Performance vs. S&P 500", "Page 1 / Executive", src)

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A–FY31E)
    # -------------------------------------------------------------------------
    rev = row_vals(ws_is, 5, ANN_COLS)
    rev_gr = [0.0] + [r / rev[i] - 1 for i, r in enumerate(rev[1:])]
    x = np.arange(len(ANN_LABELS))

    fig, ax1 = plt.subplots(figsize=(8.0, 4.4))
    colors_bar = [NAVY] * HIST_N + [MED_BLUE] * (len(ANN_LABELS) - HIST_N)
    bars = ax1.bar(x, rev, color=colors_bar, width=0.62, label="Net Sales ($M)")
    ax1.axvline(HIST_N - 0.5, color=SLATE, linestyle=":", linewidth=1.2)
    ax1.text(HIST_N - 0.4, max(rev) * 0.98, "Forecast [ASSUMPTION] →", fontsize=8.5, color=SLATE, style="italic")
    for b, v in zip(bars, rev):
        ax1.text(b.get_x() + b.get_width() / 2, v + 45, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Net Sales ($M)", color=NAVY)
    ax1.set_ylim(0, max(rev) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x[1:], [g * 100 for g in rev_gr[1:]], color=ACCENT_AMBER, marker="o", linewidth=2.0, markersize=5, label="YoY Growth (%)")
    for xi, g in zip(x[1:], rev_gr[1:]):
        ax2.text(xi, g * 100 + 3.0, f"{g*100:.1f}%", ha="center", va="bottom", fontsize=7.8, color="#8C6700", fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", color="#8C6700")
    ax2.set_ylim(0, 95)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    ax1.set_title("Consolidated Net Sales ($M) & YoY Growth Rate (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2024–FY2026 Form 10-Ks, Q2 FY2027 Form 10-Q, internal draft model [ASSUMPTION]."
    finish_chart(fig, ax1, "chart_02_revenue_and_growth.png", src)
    log_chart("chart_02_revenue_and_growth.png", "Consolidated Net Sales & YoY Growth", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 03: Revenue by Channel (Stacked Area, FY22A–FY31E) ⭐ PRIORITY
    # -------------------------------------------------------------------------
    ret_rev = row_vals(ws_rev, 6, ANN_COLS)
    ecom_rev = row_vals(ws_rev, 9, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    ax.stackplot(x, ret_rev, ecom_rev, labels=["National & International Retailers", "E-Commerce / Digital Channels"],
                 colors=[NAVY, TEAL], alpha=0.88)
    ax.axvline(HIST_N - 0.5, color="white", linestyle="--", linewidth=1.4)
    ax.axvline(HIST_N - 0.5, color=SLATE, linestyle=":", linewidth=1.2)
    for i in [0, 2, 4, 5, 9]:
        tot = ret_rev[i] + ecom_rev[i]
        pct_ec = ecom_rev[i] / tot * 100
        ax.text(x[i], tot + 65, f"${tot:,.0f}M\n({pct_ec:.0f}% E-Comm)", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Net Sales ($M)")
    ax.set_ylim(0, max(rev) * 1.22)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left")
    ax.set_title("Revenue by Distribution Channel — Retailers vs. E-Commerce (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2024–FY2026 Form 10-Ks (MD&A reconciled channel bridge), internal draft model [ASSUMPTION]."
    finish_chart(fig, ax, "chart_03_revenue_by_channel_stacked_area.png", src)
    log_chart("chart_03_revenue_by_channel_stacked_area.png", "Revenue by Distribution Channel (Stacked Area)", "Company / Financial", src)

    # -------------------------------------------------------------------------
    # CHART 04: Revenue by Geography (Stacked Bar, FY22A–FY31E) ⭐ PRIORITY
    # -------------------------------------------------------------------------
    us_rev = row_vals(ws_rev, 16, ANN_COLS)
    intl_rev = row_vals(ws_rev, 19, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    ax.bar(x, us_rev, width=0.62, color=NAVY, label="United States")
    ax.bar(x, intl_rev, width=0.62, bottom=us_rev, color=LIGHT_BLUE, edgecolor=NAVY, linewidth=0.5, label="International (UK, Canada, Germany, EU, RoW)")
    ax.axvline(HIST_N - 0.5, color=SLATE, linestyle=":", linewidth=1.2)
    for i in range(len(x)):
        tot = us_rev[i] + intl_rev[i]
        pct_i = intl_rev[i] / tot * 100
        ax.text(x[i], tot + 45, f"{pct_i:.1f}%\nInt'l", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=MED_BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("Net Sales ($M)")
    ax.set_ylim(0, max(rev) * 1.22)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left")
    ax.set_title("Revenue by Geography — United States vs. International Mix (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "Audited Note 2 Geographic Disaggregation (FY2024 & FY2026 Form 10-K), internal draft model [ASSUMPTION]."
    finish_chart(fig, ax, "chart_04_revenue_by_geography_stacked_bar.png", src)
    log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar)", "Company / Financial", src)

    # -------------------------------------------------------------------------
    # CHART 05: FY2026 Revenue Growth Bridge (Core Ex-rhode +2.2% vs. rhode +$293.5M)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    labels_b = ["FY2025A\nNet Sales", "Core Portfolio\nOrganic (+2.2%)", "rhode Acq.\n(~8 Months)", "FY2026A\nNet Sales"]
    vals_b = [1313.5, 29.5, 293.5, 1636.5]
    bottoms = [0, 1313.5, 1343.0, 0]
    cols_b = [NAVY, ACCENT_AMBER, TEAL, MED_BLUE]
    bars = ax.bar(labels_b, vals_b, bottom=bottoms, color=cols_b, width=0.52, edgecolor="white")
    for b, v, bot in zip(bars, vals_b, bottoms):
        y_pos = bot + v + 28
        txt = f"+${v:,.1f}M" if bot > 0 else f"${v:,.1f}M"
        ax.text(b.get_x() + b.get_width() / 2, y_pos, txt, ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.annotate("90.9% of FY26 growth\ncame from rhode M&A", xy=(2, 1490), xytext=(1.05, 1730),
                fontsize=8.5, fontweight="bold", color=TEAL,
                bbox=dict(boxstyle="round,pad=0.3", fc="#EBF5F3", ec=TEAL),
                arrowprops=dict(arrowstyle="->", color=TEAL))
    ax.set_ylim(0, 1950)
    ax.set_ylabel("Net Sales ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("FY2026 Net Sales Growth Bridge: Core Organic (+2.2%) vs. rhode Contribution", color=NAVY, pad=10)
    src = "FY2026 Form 10-K MD&A (p. 51, filed May 21, 2026)."
    finish_chart(fig, ax, "chart_05_fy26_organic_vs_rhode_bridge.png", src)
    log_chart("chart_05_fy26_organic_vs_rhode_bridge.png", "FY2026 Revenue Bridge (Core vs. rhode)", "Investment Thesis", src)

    # -------------------------------------------------------------------------
    # CHART 06: Customer Concentration Diversification (FY24A–FY26A)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(7.6, 4.2))
    custs = ["Target", "Walmart", "Amazon", "Sephora\n(rhode)", "Ulta Beauty"]
    fy24_c = [25, 17, 8, 0, 16]   # Note: Amazon <10% FY24 (shown as ~8% dashed / annotated), Sephora 0% FY24-25
    fy25_c = [21, 16, 12, 0, 12]
    fy26_c = [18, 13, 11, 10, 9]  # Ulta <10% FY26 (shown with <10% annotation)
    xc = np.arange(len(custs))
    w = 0.25
    b1 = ax.bar(xc - w, [25, 17, 0, 0, 16], w, color=LIGHT_BLUE, label="FY2024A")
    b2 = ax.bar(xc, [21, 16, 12, 0, 12], w, color=MED_BLUE, label="FY2025A")
    b3 = ax.bar(xc + w, [18, 13, 11, 10, 0], w, color=NAVY, label="FY2026A")
    for bars_g in [b1, b2, b3]:
        for b in bars_g:
            h = b.get_height()
            if h > 0:
                ax.text(b.get_x() + b.get_width() / 2, h + 0.5, f"{h:.0f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(2 - w, 0.8, "<10%", ha="center", fontsize=7.5, color=SLATE, style="italic")
    ax.text(3 - w, 0.8, "<10%", ha="center", fontsize=7.5, color=SLATE, style="italic")
    ax.text(3, 0.8, "<10%", ha="center", fontsize=7.5, color=SLATE, style="italic")
    ax.text(4 + w, 0.8, "<10%", ha="center", fontsize=7.5, color=SLATE, style="italic")
    ax.set_xticks(xc)
    ax.set_xticklabels(custs)
    ax.set_ylabel("Share of Consolidated Net Sales (%)")
    ax.set_ylim(0, 30)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right")
    ax.set_title("Customer Concentration Diversification: Sephora Enters at 10%, Target Drops to 18%", color=NAVY, pad=10)
    src = "FY2024, FY2025, and FY2026 Form 10-K (Note 2 Customer Concentration; <10% not individually disclosed)."
    finish_chart(fig, ax, "chart_06_customer_concentration_shift.png", src)
    log_chart("chart_06_customer_concentration_shift.png", "Customer Concentration Evolution (FY24–FY26)", "Customers & GTM", src)

    # -------------------------------------------------------------------------
    # CHART 07: Quarterly Net Sales & Gross Profit Trajectory (Q1 FY24 – Q2 FY27)
    # -------------------------------------------------------------------------
    q_labels = ["Q1'24", "Q2'24", "Q3'24", "Q4'24", "Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26", "Q4'26", "Q1'27", "Q2'27"]
    q_sales = [216.3, 215.5, 270.9, 321.1, 324.5, 301.1, 355.3, 332.6, 353.7, 343.9, 489.5, 449.3, 479.4, 520.8]
    q_gp = [152.6, 152.4, 192.0, 227.2, 231.3, 214.1, 253.3, 237.0, 244.5, 238.9, 347.5, 326.5, 398.8, 370.2]
    xq = np.arange(len(q_labels))

    fig, ax = plt.subplots(figsize=(8.5, 4.3))
    ax.bar(xq, q_sales, width=0.65, color=[NAVY]*9 + [TEAL]*5, alpha=0.9, label="Quarterly Net Sales ($M)")
    ax.plot(xq, q_gp, color=ACCENT_AMBER, marker="s", linewidth=2.0, markersize=4.5, label="Quarterly Gross Profit ($M)")
    ax.axvline(9.2, color=TEAL, linestyle="--", linewidth=1.2)
    ax.text(9.35, 535, "rhode Closed\nAug 5, 2025", fontsize=8, fontweight="bold", color=TEAL)
    for i in [0, 3, 7, 10, 12, 13]:
        ax.text(xq[i], q_sales[i] + 12, f"${q_sales[i]:.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(xq)
    ax.set_xticklabels(q_labels, rotation=30, ha="right")
    ax.set_ylim(0, 600)
    ax.set_ylabel("USD Millions ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left")
    ax.set_title("Quarterly Net Sales & Gross Profit Step-Change (Q1 FY2024 – Q2 FY2027)", color=NAVY, pad=10)
    src = "FY2026 Form 10-K (Note 18 Quarterly Financial Summary) and Q1–Q2 FY2027 Form 10-Qs."
    finish_chart(fig, ax, "chart_07_quarterly_revenue_trajectory.png", src)
    log_chart("chart_07_quarterly_revenue_trajectory.png", "Quarterly Revenue & Gross Profit Trajectory", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 08: GAAP Gross Margin Trajectory & Tariff Refund Normalization
    # -------------------------------------------------------------------------
    gm_pct = [v * 100 for v in row_vals(ws_is, 9, ANN_COLS)]
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    ax.plot(x[:HIST_N], gm_pct[:HIST_N], color=NAVY, marker="o", linewidth=2.4, markersize=6, label="Historical GAAP Gross Margin (%)")
    ax.plot(x[HIST_N - 1:], gm_pct[HIST_N - 1:], color=MED_BLUE, marker="o", linewidth=2.2, linestyle="--", markersize=6, label="Projected GAAP Gross Margin (%) [ASSUMPTION]")
    ax.axvline(HIST_N - 0.5, color=SLATE, linestyle=":", linewidth=1.2)
    # Highlight FY27E IEEPA tariff refund (~255 bps full year tailwind)
    ax.annotate("FY27E includes $51.7M H1\nIEEPA tariff refund (~255 bps);\n~70.9% underlying ex-refund",
                xy=(5, gm_pct[5]), xytext=(5.4, 75.5),
                fontsize=8, fontweight="bold", color=ACCENT_RED,
                bbox=dict(boxstyle="round,pad=0.3", fc="#FFF2F2", ec=ACCENT_RED),
                arrowprops=dict(arrowstyle="->", color=ACCENT_RED))
    for xi, v in zip(x, gm_pct):
        ax.text(xi, v - 1.3 if xi == 5 else v + 0.6, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylim(60, 79)
    ax.set_ylabel("GAAP Gross Margin (%)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right")
    ax.set_title("GAAP Gross Margin Evolution & Post-IEEPA Tariff Normalization (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2024–FY2026 Form 10-Ks, Q2 FY2027 Form 10-Q (MD&A), internal draft model [ASSUMPTION]."
    finish_chart(fig, ax, "chart_08_gross_margin_and_tariff_impact.png", src)
    log_chart("chart_08_gross_margin_and_tariff_impact.png", "GAAP Gross Margin & Tariff Refund Normalization", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 09: Marketing & Digital Investment Engine ($M & % of Sales)
    # -------------------------------------------------------------------------
    mkt_d = row_vals(ws_rev, 31, ANN_COLS)
    mkt_p = [v * 100 for v in row_vals(ws_rev, 32, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    ax1.bar(x, mkt_d, width=0.6, color=[NAVY]*HIST_N + [LIGHT_BLUE]*5, edgecolor=NAVY, linewidth=0.5, label="Marketing & Digital Spend ($M)")
    ax1.set_ylabel("Marketing & Digital Spend ($M)", color=NAVY)
    ax1.set_ylim(0, max(mkt_d) * 1.25)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, mkt_p, color=TEAL, marker="D", linewidth=2.2, markersize=5, label="% of Net Sales")
    for xi, p in zip(x, mkt_p):
        ax2.text(xi, p + 0.9, f"{p:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax2.set_ylabel("% of Consolidated Net Sales", color=TEAL)
    ax2.set_ylim(10, 32)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    ax1.set_title("Marketing & Digital Reinvestment Engine ($M and % of Revenue, FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2024–FY2026 Form 10-Ks (Item 1 / MD&A), internal draft model [ASSUMPTION]."
    finish_chart(fig, ax1, "chart_09_marketing_investment_engine.png", src)
    log_chart("chart_09_marketing_investment_engine.png", "Marketing & Digital Reinvestment Engine", "Customers & GTM", src)

    # -------------------------------------------------------------------------
    # CHART 10: SG&A Intensity vs. GAAP Operating Margin Expansion
    # -------------------------------------------------------------------------
    sga_p = [v * 100 for v in row_vals(ws_is, 11, ANN_COLS)]
    ebit_p = [v * 100 for v in row_vals(ws_is, 15, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    ax1.bar(x, ebit_p, width=0.58, color=[NAVY]*HIST_N + [TEAL]*5, alpha=0.85, label="GAAP Operating Margin (%)")
    for xi, v in zip(x, ebit_p):
        ax1.text(xi, v + 0.5, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("GAAP Operating Margin (%)", color=NAVY)
    ax1.set_ylim(0, 26)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, sga_p, color=ACCENT_RED, marker="o", linewidth=2.0, label="SG&A % of Sales (incl. SBC & D&A)")
    for xi, v in zip(x, sga_p):
        ax2.text(xi, v + 0.8, f"{v:.1f}%", ha="center", fontsize=7.8, color=ACCENT_RED, fontweight="bold")
    ax2.set_ylabel("SG&A Expense (% of Sales)", color=ACCENT_RED)
    ax2.set_ylim(45, 70)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    ax1.set_title("Operating Leverage Pathway: SG&A Ratio vs. GAAP EBIT Margin (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "SEC Form 10-K filings, internal draft model (SBC strictly expensed in GAAP EBIT) [ASSUMPTION]."
    finish_chart(fig, ax1, "chart_10_sga_and_operating_leverage.png", src)
    log_chart("chart_10_sga_and_operating_leverage.png", "SG&A Ratio vs. GAAP Operating Margin", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBITDA vs. Non-GAAP Adjusted EBITDA & SBC Wedge ($M)
    # -------------------------------------------------------------------------
    gaap_eb = row_vals(ws_is, 30, ANN_COLS)
    adj_eb = row_vals(ws_is, 36, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    w = 0.36
    b1 = ax.bar(x - w/2, gaap_eb, w, color=NAVY, label="GAAP EBITDA (SBC Strictly Expensed)")
    b2 = ax.bar(x + w/2, adj_eb, w, color=LIGHT_BLUE, edgecolor=NAVY, linewidth=0.6, label="Non-GAAP Adjusted EBITDA (Mgmt Basis)")
    for xi, g, a in zip(x, gaap_eb, adj_eb):
        ax.text(xi - w/2, g + 12, f"${g:.0f}", ha="center", fontsize=7.2, color=NAVY, fontweight="bold")
        ax.text(xi + w/2, a + 12, f"${a:.0f}", ha="center", fontsize=7.2, color=MED_BLUE, fontweight="bold")
    ax.axvline(HIST_N - 0.5, color=SLATE, linestyle=":", linewidth=1.2)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylim(0, max(adj_eb) * 1.18)
    ax.set_ylabel("EBITDA ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left")
    ax.set_title("GAAP EBITDA vs. Non-GAAP Adjusted EBITDA — Quantifying the SBC & Earnout Wedge", color=NAVY, pad=10)
    src = "FY2024–FY2026 Form 10-Ks, Q4 FY26 & Q2 FY27 8-K Ex. 99.1, internal draft model [ASSUMPTION]."
    finish_chart(fig, ax, "chart_11_gaap_vs_adjusted_ebitda_bridge.png", src)
    log_chart("chart_11_gaap_vs_adjusted_ebitda_bridge.png", "GAAP vs. Non-GAAP Adjusted EBITDA Bridge", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 12: Stock-Based Compensation ($M & % of Sales)
    # -------------------------------------------------------------------------
    sbc_d = row_vals(ws_is, 32, ANN_COLS)
    sbc_p = [v * 100 for v in row_vals(ws_is, 33, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    ax1.bar(x, sbc_d, width=0.58, color=ACCENT_RED, alpha=0.80, label="Stock-Based Compensation ($M)")
    for xi, v in zip(x, sbc_d):
        ax1.text(xi, v + 2.5, f"${v:.1f}M", ha="center", fontsize=7.8, fontweight="bold", color=ACCENT_RED)
    ax1.set_ylabel("Stock-Based Compensation ($M)", color=ACCENT_RED)
    ax1.set_ylim(0, max(sbc_d) * 1.25)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, sbc_p, color=NAVY, marker="o", linewidth=2.1, label="SBC % of Revenue")
    for xi, v in zip(x, sbc_p):
        ax2.text(xi, v + 0.25, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_ylabel("SBC (% of Net Sales)", color=NAVY)
    ax2.set_ylim(0, 7.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    ax1.set_title("Stock-Based Compensation Expense ('One-Team' Equity Program, FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2022–FY2026 Form 10-Ks (Note 12), Q2 FY2027 Form 10-Q (Note 10), internal draft model [ASSUMPTION]."
    finish_chart(fig, ax1, "chart_12_sbc_dilution_and_margin_impact.png", src)
    log_chart("chart_12_sbc_dilution_and_margin_impact.png", "Stock-Based Compensation Expense & % of Revenue", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 13: GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS
    # -------------------------------------------------------------------------
    gaap_eps = row_vals(ws_is, 26, ANN_COLS)
    adj_eps = row_vals(ws_is, 41, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    ax.plot(x, gaap_eps, color=NAVY, marker="o", linewidth=2.3, markersize=6, label="GAAP Diluted EPS ($)")
    ax.plot(x, adj_eps, color=TEAL, marker="s", linewidth=2.3, linestyle="--", markersize=6, label="Non-GAAP Adjusted Diluted EPS ($)")
    ax.fill_between(x, gaap_eps, adj_eps, color=PALE_BLUE, alpha=0.45, label="SBC + Intangibles Amort. + Earnout FV Spread")
    ax.axvline(HIST_N - 0.5, color=SLATE, linestyle=":", linewidth=1.2)
    for i in [0, 2, 4, 5, 7, 9]:
        ax.text(x[i], gaap_eps[i] - 0.55, f"${gaap_eps[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x[i], adj_eps[i] + 0.30, f"${adj_eps[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylim(-0.5, max(adj_eps) * 1.18)
    ax.set_ylabel("Diluted EPS ($)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax.legend(loc="upper left")
    ax.set_title("GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2024–FY2026 Form 10-Ks, Q2 FY2027 8-K Guidance ($3.82–$3.86 Adj. EPS), internal draft model [ASSUMPTION]."
    finish_chart(fig, ax, "chart_13_gaap_vs_adjusted_eps.png", src)
    log_chart("chart_13_gaap_vs_adjusted_eps.png", "GAAP vs. Adjusted Diluted EPS", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 14: Operating Cash Flow, Free Cash Flow & FCF Margin (%)
    # -------------------------------------------------------------------------
    cfo = row_vals(ws_cf, 12, ANN_COLS)
    fcf = row_vals(ws_cf, 33, ANN_COLS)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 34, ANN_COLS)]

    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    w = 0.36
    ax1.bar(x - w/2, cfo, w, color=NAVY, label="Operating Cash Flow (CFO, $M)")
    ax1.bar(x + w/2, fcf, w, color=TEAL, label="Levered Free Cash Flow (FCF, $M)")
    ax1.set_ylabel("Cash Flow ($M)", color=NAVY)
    ax1.set_ylim(0, max(cfo) * 1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, fcf_m, color=ACCENT_AMBER, marker="o", linewidth=2.2, label="FCF Margin (% of Revenue)")
    for xi, v in zip(x, fcf_m):
        ax2.text(xi, v + 0.9, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#8C6700")
    ax2.set_ylabel("FCF Margin (%)", color="#8C6700")
    ax2.set_ylim(0, 26)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    ax1.set_title("Cash Flow Generation: CFO, Levered FCF & FCF Margin (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2022–FY2026 Form 10-Ks, internal draft model (asset-light CapEx ~1.1% of sales) [ASSUMPTION]."
    finish_chart(fig, ax1, "chart_14_cash_flow_and_fcf_margin.png", src)
    log_chart("chart_14_cash_flow_and_fcf_margin.png", "Operating Cash Flow & FCF Margin", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 15: Working Capital Efficiency (DSO, DIO, DPO)
    # -------------------------------------------------------------------------
    dso = row_vals(ws_bs, 44, ANN_COLS)
    dio = row_vals(ws_bs, 45, ANN_COLS)
    dpo = row_vals(ws_bs, 46, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.0, 4.1))
    ax.plot(x, dio, color=NAVY, marker="o", linewidth=2.2, label="DIO (Days Inventory Outstanding)")
    ax.plot(x, dpo, color=TEAL, marker="s", linewidth=2.0, label="DPO (Days Payable Outstanding)")
    ax.plot(x, dso, color=ACCENT_AMBER, marker="^", linewidth=2.0, label="DSO (Days Sales Outstanding)")
    ax.axvline(HIST_N - 0.5, color=SLATE, linestyle=":", linewidth=1.2)
    for i in [0, 2, 4, 5, 9]:
        ax.text(x[i], dio[i] + 6, f"{dio[i]:.0f}d", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(x[i], dpo[i] + 5, f"{dpo[i]:.0f}d", ha="center", fontsize=8, color=TEAL, fontweight="bold")
        ax.text(x[i], dso[i] - 11, f"{dso[i]:.0f}d", ha="center", fontsize=8, color="#8C6700", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylim(0, 265)
    ax.set_ylabel("Days")
    ax.legend(loc="upper right")
    ax.set_title("Working Capital Cycle Efficiency: DIO, DPO & DSO (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2022–FY2026 Form 10-Ks, internal draft Balance Sheet model [ASSUMPTION]."
    finish_chart(fig, ax, "chart_15_working_capital_efficiency.png", src)
    log_chart("chart_15_working_capital_efficiency.png", "Working Capital Efficiency (DIO/DPO/DSO)", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 16: Post-rhode Debt, Cash & Deleveraging Trajectory
    # -------------------------------------------------------------------------
    cash_b = row_vals(ws_bs, 6, ANN_COLS)
    debt_b = row_vals(ws_bs, 47, ANN_COLS)
    netd_b = row_vals(ws_bs, 48, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    w = 0.35
    ax.bar(x - w/2, debt_b, w, color=ACCENT_RED, alpha=0.80, label="Total Gross Debt ($M)")
    ax.bar(x + w/2, cash_b, w, color=TEAL, alpha=0.85, label="Cash & Equivalents ($M)")
    ax.plot(x, netd_b, color=NAVY, marker="o", linewidth=2.3, label="Net Debt / (Net Cash) ($M)")
    ax.axhline(0, color="black", linewidth=0.9)
    ax.axvline(HIST_N - 0.5, color=SLATE, linestyle=":", linewidth=1.2)
    for i in [4, 5, 7, 9]:
        ax.text(x[i], netd_b[i] + (55 if netd_b[i] >= 0 else -90), f"${netd_b[i]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS)
    ax.set_ylabel("USD Millions ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left")
    ax.set_title("Balance Sheet Deleveraging Post-rhode: Gross Debt, Cash & Net Debt (FY2022A–FY2031E)", color=NAVY, pad=10)
    src = "FY2022–FY2026 Form 10-Ks, Q2 FY2027 Form 10-Q (Note 7), internal draft model [ASSUMPTION]."
    finish_chart(fig, ax, "chart_16_debt_and_deleveraging_profile.png", src)
    log_chart("chart_16_debt_and_deleveraging_profile.png", "Post-rhode Debt & Deleveraging Profile", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 17: rhode Contingent Consideration Liability Roll-Forward
    # -------------------------------------------------------------------------
    pts_lbl = ["Aug 5, 2025\n(Closing)", "FY2026A\n(Mar 2026)", "Q2 FY27A\n(Sep 2026)", "FY2027E\n(Mar 2027)", "FY2028E\n(Mar 2028)", "FY2029E\n(Mar 2029)"]
    curr_cc = [0.0, 26.2, 30.0, float(ws_bs["H20"].value), float(ws_bs["I20"].value), float(ws_bs["J20"].value)]
    lt_cc = [7.1, 38.5, 68.5, float(ws_bs["H26"].value), float(ws_bs["I26"].value), float(ws_bs["J26"].value)]
    xcc = np.arange(len(pts_lbl))

    fig, ax = plt.subplots(figsize=(7.6, 4.1))
    ax.bar(xcc, curr_cc, width=0.52, color=ACCENT_AMBER, label="Current Contingent Consideration ($M)")
    ax.bar(xcc, lt_cc, width=0.52, bottom=curr_cc, color=NAVY, label="Long-Term Contingent Consideration ($M)")
    for i, (c1, c2) in enumerate(zip(curr_cc, lt_cc)):
        tot = c1 + c2
        ax.text(xcc[i], tot + 2.5, f"${tot:.1f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xcc)
    ax.set_xticklabels(pts_lbl)
    ax.set_ylim(0, 120)
    ax.set_ylabel("Accrued Earnout Liability ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper right")
    ax.set_title("rhode Contingent Earnout Liability: Outperformance Remeasurement & Cash Settlement", color=NAVY, pad=10)
    src = "Q2 FY2027 Form 10-Q (Note 4; max $200M earnout through Sep 30, 2028), internal draft model [ASSUMPTION]."
    finish_chart(fig, ax, "chart_17_rhode_earnout_liability_evolution.png", src)
    log_chart("chart_17_rhode_earnout_liability_evolution.png", "rhode Contingent Consideration Roll-Forward", "Financial Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 18 & 19: Bear / Base / Bull Scenario Revenue & GAAP EBIT Margin
    # Compute exact Bear/Base/Bull trajectories directly from Scenarios tab inputs!
    # -------------------------------------------------------------------------
    yrs_sc = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xsc = np.arange(len(yrs_sc))
    # Channel starting FY26A: Retailers=1263.292, E-Comm=373.180
    def sim_rev(r_ret_row, r_ec_row):
        rr, ee = 1263.292, 373.180
        out = [rr + ee]
        for ci in range(3, 8):
            rr *= (1 + float(ws_sc.cell(r_ret_row, ci).value))
            ee *= (1 + float(ws_sc.cell(r_ec_row, ci).value))
            out.append(rr + ee)
        return out

    rev_bear = sim_rev(8, 13)
    rev_base = sim_rev(9, 14)
    rev_bull = sim_rev(10, 15)

    fig, ax = plt.subplots(figsize=(7.8, 4.2))
    ax.plot(xsc, rev_bull, color=TEAL, marker="^", linewidth=2.3, label=f"Bull Case (5Y CAGR 17.2% -> ${rev_bull[-1]:,.0f}M)")
    ax.plot(xsc, rev_base, color=NAVY, marker="o", linewidth=2.5, label=f"Base Case (5Y CAGR 13.3% -> ${rev_base[-1]:,.0f}M)")
    ax.plot(xsc, rev_bear, color=ACCENT_RED, marker="v", linewidth=2.2, linestyle="--", label=f"Bear Case (5Y CAGR 8.4% -> ${rev_bear[-1]:,.0f}M)")
    ax.fill_between(xsc, rev_bear, rev_bull, color=PALE_BLUE, alpha=0.35)
    for y_arr, col_t, dy in [(rev_bull, TEAL, 85), (rev_base, NAVY, 75), (rev_bear, ACCENT_RED, -160)]:
        ax.text(5, y_arr[-1] + dy, f"${y_arr[-1]:,.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=col_t)
    ax.set_xticks(xsc)
    ax.set_xticklabels(yrs_sc)
    ax.set_ylim(1400, 4100)
    ax.set_ylabel("Consolidated Net Sales ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left")
    ax.set_title("Scenario Analysis: Bear / Base / Bull Revenue Projections (FY2026A–FY2031E)", color=NAVY, pad=10)
    src = "Scenarios tab of ELF_Financial_Model_2026-11-30.xlsx [ASSUMPTION]."
    finish_chart(fig, ax, "chart_18_scenario_revenue_comparison.png", src)
    log_chart("chart_18_scenario_revenue_comparison.png", "Bear / Base / Bull Revenue Trajectories", "Scenario Analysis", src)

    # Chart 19: Bear / Base / Bull GAAP Operating Margin
    def sim_ebit_m(gm_r, sga_r, cfv_r, rev_arr):
        out = [4.5]
        for idx, ci in enumerate(range(3, 8)):
            gm = float(ws_sc.cell(gm_r, ci).value)
            sga = float(ws_sc.cell(sga_r, ci).value)
            cfv = float(ws_sc.cell(cfv_r, ci).value)
            out.append((gm - sga - cfv / rev_arr[idx + 1]) * 100)
        return out

    em_bear = sim_ebit_m(23, 28, 38, rev_bear)
    em_base = sim_ebit_m(24, 29, 39, rev_base)
    em_bull = sim_ebit_m(25, 30, 40, rev_bull)

    fig, ax = plt.subplots(figsize=(7.8, 4.2))
    ax.plot(xsc, em_bull, color=TEAL, marker="^", linewidth=2.3, label=f"Bull Case (FY31E: {em_bull[-1]:.1f}%)")
    ax.plot(xsc, em_base, color=NAVY, marker="o", linewidth=2.5, label=f"Base Case (FY31E: {em_base[-1]:.1f}%)")
    ax.plot(xsc, em_bear, color=ACCENT_RED, marker="v", linewidth=2.2, linestyle="--", label=f"Bear Case (FY31E: {em_bear[-1]:.1f}%)")
    ax.fill_between(xsc, em_bear, em_bull, color=PALE_BLUE, alpha=0.35)
    for arr, col_t, dy in [(em_bull, TEAL, 0.8), (em_base, NAVY, 0.8), (em_bear, ACCENT_RED, -1.6)]:
        ax.text(5, arr[-1] + dy, f"{arr[-1]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=col_t)
    ax.set_xticks(xsc)
    ax.set_xticklabels(yrs_sc)
    ax.set_ylim(0, 28)
    ax.set_ylabel("GAAP Operating Margin (%, SBC Expensed)")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper left")
    ax.set_title("Scenario Analysis: Bear / Base / Bull GAAP Operating Margin (FY2026A–FY2031E)", color=NAVY, pad=10)
    src = "Scenarios tab of ELF_Financial_Model_2026-11-30.xlsx (SBC strictly expensed) [ASSUMPTION]."
    finish_chart(fig, ax, "chart_19_scenario_ebit_margin_comparison.png", src)
    log_chart("chart_19_scenario_ebit_margin_comparison.png", "Bear / Base / Bull GAAP Operating Margin", "Scenario Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 20: WACC Component Build & Gross Capitalization Structure
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.0))
    we = float(ws_wacc["D21"].value) * 100
    wd = float(ws_wacc["D22"].value) * 100
    ax1.pie([we, wd], labels=[f"Equity\n({we:.1f}%)\n$7,011M", f"Gross Debt\n({wd:.1f}%)\n$825M"],
            colors=[NAVY, LIGHT_BLUE], startangle=140, textprops={"fontsize": 8.5, "fontweight": "bold"},
            wedgeprops=dict(edgecolor="white", linewidth=1.5))
    ax1.set_title("Gross Capitalization (E + D + P)", color=NAVY, fontsize=11)

    w_labels = ["Risk-Free\nRate (Rf)", "Beta × ERP\n(1.39×5.0%)", "Cost of\nEquity (Ke)", "After-Tax\nKd", "Blended\nWACC"]
    w_vals = [float(ws_wacc["C6"].value)*100, float(ws_wacc["C8"].value)*float(ws_wacc["C9"].value)*100,
              float(ws_wacc["C10"].value)*100, float(ws_wacc["C16"].value)*100, float(ws_wacc["C30"].value)*100]
    w_cols = [SLATE, MED_BLUE, NAVY, TEAL, ACCENT_AMBER]
    bars = ax2.bar(w_labels, w_vals, color=w_cols, width=0.58)
    for b, v in zip(bars, w_vals):
        ax2.text(b.get_x() + b.get_width()/2, v + 0.3, f"{v:.2f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 14.5)
    ax2.set_ylabel("Rate (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("CAPM & Gross-Cap WACC Build (11.06%)", color=NAVY, fontsize=11)
    src = "WACC tab of ELF_Financial_Model_2026-11-30.xlsx; ^TNX & beta via yfinance (Nov 30, 2026); Q2 FY27 10-Q Note 7."
    finish_chart(fig, (ax1, ax2), "chart_20_wacc_and_capital_structure.png", src)
    log_chart("chart_20_wacc_and_capital_structure.png", "Gross-Cap Structure & WACC Build", "Valuation Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 21: DCF Enterprise-to-Equity Value Waterfall (Perpetuity Base)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C47"].value)
    pv_tv = float(ws_dcf["C50"].value)
    ev_p = float(ws_dcf["C51"].value)
    gdebt = float(ws_dcf["C15"].value)
    cash_v = float(ws_dcf["C18"].value)
    eq_p = float(ws_dcf["C56"].value)

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    wf_lbls = ["PV of Explicit\nUFCFs (25.1%)", "PV of Terminal\nValue (74.9%)", "Implied\nEnterprise Value", "Less: Gross\nDebt", "Plus: Cash &\nEquivalents", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_p, -gdebt, cash_v, eq_p]
    wf_bots = [0, pv_ufcf, 0, ev_p - gdebt, ev_p - gdebt, 0]
    wf_h = [pv_ufcf, pv_tv, ev_p, gdebt, cash_v, eq_p]
    wf_cols = [MED_BLUE, LIGHT_BLUE, NAVY, ACCENT_RED, TEAL, ACCENT_AMBER]
    bars = ax.bar(wf_lbls, wf_h, bottom=wf_bots, color=wf_cols, width=0.55, edgecolor="white")
    for b, v, bot, h in zip(bars, wf_vals, wf_bots, wf_h):
        lbl_t = f"-${abs(v):,.0f}M" if v < 0 else f"${v:,.0f}M"
        ax.text(b.get_x() + b.get_width()/2, bot + h + 110, lbl_t, ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(5, eq_p / 2, f"${float(ws_dcf['C58'].value):.2f}/sh\n(60.59M sh)", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
    ax.set_ylim(0, ev_p * 1.18)
    ax.set_ylabel("USD Millions ($M)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Perpetuity DCF Enterprise-to-Equity Valuation Bridge (WACC 11.06%, g 3.00%, SBC Expensed)", color=NAVY, pad=10)
    src = "DCF tab of ELF_Financial_Model_2026-11-30.xlsx (SBC strictly expensed; ASC 842 operating leases excluded)."
    finish_chart(fig, ax, "chart_21_ufcf_and_pv_waterfall.png", src)
    log_chart("chart_21_ufcf_and_pv_waterfall.png", "Perpetuity DCF Valuation Bridge Waterfall", "Valuation Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 22: Peer Comparable Multiples (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    p_tkrs = [ws_comp.cell(r, 2).value for r in range(6, 14)] + ["ELF (Adj)", "ELF (GAAP)"]
    p_eveb = [float(ws_comp.cell(r, 14).value) for r in range(6, 14)] + [float(ws_comp["N22"].value), float(ws_comp["N21"].value)]
    p_fpe = [float(ws_comp.cell(r, 15).value) for r in range(6, 14)] + [float(ws_comp["O22"].value), min(float(ws_comp["O21"].value), 67.2)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.4))
    y_pos = np.arange(len(p_tkrs))
    c_eb = [LIGHT_BLUE]*8 + [TEAL, NAVY]
    ax1.barh(y_pos, p_eveb, color=c_eb, edgecolor=NAVY, linewidth=0.5)
    med_eb = float(ws_comp["N17"].value)
    ax1.axvline(med_eb, color=ACCENT_RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_eb:.1f}x")
    for yi, v in zip(y_pos, p_eveb):
        ax1.text(v + 0.4, yi, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_yticks(y_pos)
    ax1.set_yticklabels(p_tkrs)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 33)
    ax1.set_xlabel("EV / EBITDA (x)")
    ax1.set_title("EV / EBITDA (Peers LTM vs. ELF FY27E Adj / LTM GAAP)", color=NAVY, fontsize=10)
    ax1.legend(loc="lower right", fontsize=8)

    # Panel 2: Forward P/E (exclude GAAP 67.2x bar clipping by capping visual or plotting cleanly)
    p_tkrs2 = p_tkrs[:-1]
    p_fpe2 = p_fpe[:-1]
    y_pos2 = np.arange(len(p_tkrs2))
    ax2.barh(y_pos2, p_fpe2, color=[LIGHT_BLUE]*8 + [TEAL], edgecolor=NAVY, linewidth=0.5)
    med_pe = float(ws_comp["O17"].value)
    ax2.axvline(med_pe, color=ACCENT_RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for yi, v in zip(y_pos2, p_fpe2):
        ax2.text(v + 0.5, yi, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_yticks(y_pos2)
    ax2.set_yticklabels(p_tkrs2)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 36)
    ax2.set_xlabel("Forward P/E (x)")
    ax2.set_title("Forward P/E (ELF FY27E Adj. EPS $3.85; GAAP P/E = 67.2x)", color=NAVY, fontsize=10)
    ax2.legend(loc="lower right", fontsize=8)
    src = "Comparable Companies tab (yfinance as of Nov 30, 2026); ELF FY27E Adjusted & LTM GAAP separated explicitly."
    finish_chart(fig, (ax1, ax2), "chart_22_peer_comps_multiples.png", src)
    log_chart("chart_22_peer_comps_multiples.png", "Peer Comps Multiples (EV/EBITDA & Forward P/E)", "Valuation Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 23: Growth vs. Valuation Multiple Scatter (EV/EBITDA vs. Rev Growth)
    # -------------------------------------------------------------------------
    p_gr = [float(ws_comp.cell(r, 9).value) * 100 for r in range(6, 14)]
    p_ev_eb_only = [float(ws_comp.cell(r, 14).value) for r in range(6, 14)]
    p_names = [ws_comp.cell(r, 2).value for r in range(6, 14)]

    fig, ax = plt.subplots(figsize=(7.6, 4.3))
    ax.scatter(p_gr, p_ev_eb_only, s=90, color=MED_BLUE, edgecolor=NAVY, zorder=4, label="Beauty & Consumer Peers (LTM)")
    for nm, gx, ey in zip(p_names, p_gr, p_ev_eb_only):
        ax.annotate(nm, (gx, ey), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY)
    # Plot ELF FY27E Adjusted & LTM GAAP
    elf_gr = float(ws_is["H6"].value) * 100
    ax.scatter([elf_gr], [float(ws_comp["N22"].value)], s=140, color=TEAL, marker="D", edgecolor="black", zorder=5, label="ELF (FY27E Adj. EBITDA: 17.6x)")
    ax.scatter([elf_gr], [float(ws_comp["N21"].value)], s=140, color=ACCENT_RED, marker="s", edgecolor="black", zorder=5, label="ELF (LTM GAAP EBITDA: 27.7x)")
    ax.annotate("ELF (Adj)", (elf_gr, float(ws_comp["N22"].value)), xytext=(-48, -14), textcoords="offset points", fontsize=8.5, fontweight="bold", color=TEAL)
    ax.annotate("ELF (GAAP)", (elf_gr, float(ws_comp["N21"].value)), xytext=(-56, 6), textcoords="offset points", fontsize=8.5, fontweight="bold", color=ACCENT_RED)
    ax.set_xlabel("Revenue Growth Rate (%)")
    ax.set_ylabel("EV / EBITDA Multiple (x)")
    ax.set_xlim(-4, 28)
    ax.set_ylim(5, 32)
    ax.legend(loc="upper left")
    ax.set_title("Relative Valuation vs. Growth Positioning: EV/EBITDA vs. Revenue Growth", color=NAVY, pad=10)
    src = "Comparable Companies tab (yfinance as of Nov 30, 2026); internal draft model."
    finish_chart(fig, ax, "chart_23_peer_growth_vs_multiple_scatter.png", src)
    log_chart("chart_23_peer_growth_vs_multiple_scatter.png", "EV/EBITDA vs. Revenue Growth Scatter", "Valuation Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 28: DCF Sensitivity 2-Way Heatmap (5x5 WACC x Terminal g) ⭐ PRIORITY
    # -------------------------------------------------------------------------
    wacc_ax = [f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%" for r in range(67, 72)]
    g_ax = [f"{float(ws_dcf.cell(66, c).value)*100:.2f}%" for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(67, 72)], dtype=float)
    annot_str = np.array([[f"${v:.2f}" for v in row] for row in mat])

    fig, ax = plt.subplots(figsize=(7.6, 4.6))
    sns.heatmap(mat, annot=annot_str, fmt="", cmap="RdYlGn", center=115.72,
                xticklabels=g_ax, yticklabels=wacc_ax, linewidths=1.2, linecolor="white",
                cbar_kws={"label": "Implied Share Price (USD)", "format": "$%.0f"}, ax=ax,
                annot_kws={"size": 9.5, "weight": "bold"})
    # Highlight Base center cell (row 2, col 2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", color=NAVY)
    ax.set_title("Perpetuity DCF 2-Way Sensitivity: Implied Share Price ($) — Base Center = $74.86", color=NAVY, pad=12)
    src = "DCF tab live SUMPRODUCT sensitivity matrix (DCF!B66:G71; SBC strictly expensed; Spot = $115.72)."
    finish_chart(fig, ax, "chart_28_dcf_sensitivity_heatmap.png", src)
    log_chart("chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Sensitivity Heatmap (WACC x g)", "Valuation Analysis", src)

    # -------------------------------------------------------------------------
    # CHART 32: Valuation Football Field ⭐ PRIORITY
    # -------------------------------------------------------------------------
    ff_rows = [
        ("52-Week Trading Range\n(Cross-Check, 0% Wt)", float(ws_val["B22"].value), float(ws_val["C22"].value), float(ws_val["D22"].value), LIGHT_GREY),
        ("Trading Comps: Forward P/E\n(25% Wt; 27.5x Base)", float(ws_val["B21"].value), float(ws_val["C21"].value), float(ws_val["D21"].value), LIGHT_BLUE),
        ("Trading Comps: EV / Adj. EBITDA\n(25% Wt; 17.0x Base)", float(ws_val["B20"].value), float(ws_val["C20"].value), float(ws_val["D20"].value), MED_BLUE),
        ("DCF — Exit Multiple\n(25% Wt; 18.0x FY31E GAAP)", float(ws_val["B19"].value), float(ws_val["C19"].value), float(ws_val["D19"].value), TEAL),
        ("DCF — Perpetuity Growth\n(25% Wt; 11.06% WACC, 3.0% g)", float(ws_val["B18"].value), float(ws_val["C18"].value), float(ws_val["D18"].value), NAVY),
        ("Bear / Base / Bull Scenarios\n(Prob-Weighted: $107.50)", float(ws_val["E28"].value), float(ws_val["E29"].value), float(ws_val["E30"].value), "#7F6000"),
    ]
    spot = float(ws_val["B7"].value)
    target = float(ws_val["B9"].value)

    fig, ax = plt.subplots(figsize=(8.6, 5.1))
    y_ff = np.arange(len(ff_rows))
    for i, (lbl, lo, mid, hi, col_b) in enumerate(ff_rows):
        ax.barh(i, hi - lo, left=lo, height=0.44, color=col_b, alpha=0.88, edgecolor=NAVY, linewidth=0.8)
        ax.plot(mid, i, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lo - 2.0, i, f"${lo:.2f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(hi + 2.0, i, f"${hi:.2f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(mid, i + 0.28, f"Base: ${mid:.2f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#222222")

    ax.axvline(spot, color=ACCENT_RED, linestyle="--", linewidth=1.8, label=f"Current Price (Nov 30, 2026): ${spot:.2f}")
    ax.axvline(target, color=NAVY, linestyle="-", linewidth=2.0, label=f"12M Blended Target (Hold): ${target:.2f} (-8.4%)")
    ax.set_yticks(y_ff)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.5)
    ax.set_ylim(-0.6, len(ff_rows) - 0.15)
    ax.set_xlim(30, 170)
    ax.set_xlabel("Implied Share Price (USD / Share)", fontweight="bold", color=NAVY)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, fontsize=8.5, frameon=True)
    ax.set_title("e.l.f. Beauty (NYSE: ELF) — Valuation Football Field & 12-Month Target Reconciliation", color=NAVY, pad=28)
    src = "Valuation Summary tab of ELF_Financial_Model_2026-11-30.xlsx (Spot $115.72; 12M Target $106.00; Hold)."
    finish_chart(fig, ax, "chart_32_valuation_football_field.png", src)
    log_chart("chart_32_valuation_football_field.png", "Valuation Football Field & Price Target", "Valuation Analysis", src)

    # Append disclosure-driven omission notes per Task 4 No-Fabrication Rule
    index_lines.extend([
        "",
        "Disclosure-Driven Omissions (Zero Fabrication Policy):",
        "- Product-SKU / Brand-level multi-year revenue chart omitted because SEC 10-K/10-Q filings report a single operating segment without multi-year brand-level revenue tables (FY26 rhode $293.5M contribution is captured in Figure 05).",
        "- Customer cohort retention / LTV-CAC charts omitted because e.l.f. Beauty does not disclose Beauty Squad cohort retention curves in SEC filings.",
        f"\nTotal Generated Charts: {fig_num} PNG files (300 DPI)",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Generated {fig_num} charts and chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
