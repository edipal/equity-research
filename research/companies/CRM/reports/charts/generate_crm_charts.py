#!/usr/bin/env python3
"""
Task 4: Generate 20 institutional-grade 300 DPI PNG charts for Salesforce, Inc. (NYSE: CRM)
Reads directly from the LibreOffice-recalculated Excel workbook (data_only=True),
model_snapshot.json, and verified 5Y market price history CSVs.
Outputs to: research/companies/CRM/reports/charts/ + chart_index.txt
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
import matplotlib.dates as mdates
import seaborn as sns

ROOT = Path("research/companies/CRM")
MODEL_PATH = ROOT / "models" / "CRM_Financial_Model_2026-11-30.xlsx"
SNAP_PATH = ROOT / "data" / "model_snapshot.json"
OUT_DIR = ROOT / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#7FAADC"
PALE_BLUE = "#BDD7EE"
TEAL = "#008080"
AMBER = "#C55A11"
RED = "#C00000"
GREEN = "#38761D"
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
    "text.parse_math": False,
})


def add_footer(fig, source: str) -> None:
    fig.text(0.01, 0.01, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color=SLATE, style="italic")


def save_fig(fig, filename: str) -> None:
    fig.savefig(OUT_DIR / filename, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads(SNAP_PATH.read_text())
    base = snap["base"]
    bear = snap["bear"]
    bull = snap["bull"]

    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual years (skip Col F = LTM so x-axis is clean FY23A..FY31E)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    years = ["FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    x = np.arange(len(years))

    def row_vals(ws, r, cols=ann_cols, scale=1.0):
        return np.array([float(ws.cell(r, c).value or 0.0) / scale for c in cols])

    index_entries: list[tuple[str, str, str]] = []

    # ── CHART 01: 2-Year Stock Price Performance vs S&P 500 (Page 1 Figure 1) ──
    crm_df = pd.read_csv(ROOT / "data" / "crm_price_history_5y.csv", index_col=0, parse_dates=True)
    sp_df = pd.read_csv(ROOT / "data" / "sp500_price_history_5y.csv", index_col=0, parse_dates=True)
    crm_df.index = pd.to_datetime(crm_df.index, utc=True).tz_convert(None)
    sp_df.index = pd.to_datetime(sp_df.index, utc=True).tz_convert(None)
    cutoff = pd.Timestamp("2024-11-27")
    end_dt = pd.Timestamp("2026-11-27")
    c2 = crm_df.loc[(crm_df.index >= cutoff) & (crm_df.index <= end_dt), "Close"].dropna()
    s2 = sp_df.loc[(sp_df.index >= cutoff) & (sp_df.index <= end_dt), "Close"].dropna()
    common = c2.index.intersection(s2.index)
    c2, s2 = c2.loc[common], s2.loc[common]
    sp_rebased = s2 / s2.iloc[0] * c2.iloc[0]

    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    ax.plot(c2.index, c2.values, color=NAVY, lw=2.2, label="Salesforce (CRM) Price ($)")
    ax.plot(sp_rebased.index, sp_rebased.values, color=AMBER, lw=1.6, ls="--", label="S&P 500 (Rebased to CRM)")
    ax.axhline(base["target_rounded"], color=GREEN, lw=1.4, ls=":", label=f"12M Target Price: ${base['target_rounded']:.0f} (+27.1%)")
    ax.scatter([c2.index[-1]], [198.21], color=NAVY, s=45, zorder=5)
    ax.annotate(f"Close: $198.21\n(2026-11-27)", xy=(c2.index[-1], 198.21), xytext=(-95, -35),
                textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
                bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, alpha=0.9))
    ax.set_title("Salesforce, Inc. (NYSE: CRM) — 2-Year Share Price vs. S&P 500 & 12M Target", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax.set_ylabel("Price per Share ($ USD)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    add_footer(fig, "Yahoo Finance market close through 2026-11-27; Equity Research Harness Target ($252.00)")
    save_fig(fig, "chart_01_stock_price_performance.png")
    index_entries.append(("chart_01_stock_price_performance.png", "Figure 1: 2-Year Share Price vs. S&P 500 & 12M Target ($252.00)", "Page 1 Tear Sheet / Executive Summary"))

    # ── CHART 02: Total Revenue ($B) & YoY Growth % ────────────────────────────
    rev = row_vals(ws_is, 8, scale=1000.0)
    rev_gr = np.array([np.nan] + [(rev[i] / rev[i - 1] - 1) * 100 for i in range(1, len(rev))])
    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    colors = [NAVY] * 4 + [BLUE] * 5
    bars = ax1.bar(x, rev, color=colors, width=0.58, label="Total Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.0, f"${rev[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x[1:], rev_gr[1:], color=AMBER, marker="o", lw=2.2, ms=6, label="YoY Growth %")
    for i in range(1, len(x)):
        ax2.text(x[i], rev_gr[i] + 0.7, f"{rev_gr[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=AMBER, fontweight="bold")
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.2)
    ax1.text(3.58, 63, "Forecast [ASSUMPTION] ->", fontsize=8, color=SLATE, style="italic")
    ax1.set_xticks(x); ax1.set_xticklabels(years, fontsize=9)
    ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax1.set_ylim(0, 74); ax2.set_ylim(0, 18)
    ax1.set_title("Salesforce Total Revenue ($B) & YoY Growth Trajectory (FY23A–FY31E Base Case)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5)
    add_footer(fig, "SEC Form 10-K (FY24, FY26), Q2 FY27 Form 10-Q, Base Case Model [ASSUMPTION]")
    save_fig(fig, "chart_02_total_revenue_and_growth.png")
    index_entries.append(("chart_02_total_revenue_and_growth.png", "Total Revenue ($B) & YoY Growth % (FY23A–FY31E)", "Financial Projections"))

    # ── CHART 03 (CORE PRIORITY): Revenue by 5 Clouds + PS (Stacked Area) ─────
    c_sales = row_vals(ws_rev, 6, scale=1000.0)
    c_serv  = row_vals(ws_rev, 7, scale=1000.0)
    c_plat  = row_vals(ws_rev, 8, scale=1000.0)
    c_mktg  = row_vals(ws_rev, 9, scale=1000.0)
    c_integ = row_vals(ws_rev, 10, scale=1000.0)
    c_ps    = row_vals(ws_rev, 13, scale=1000.0)

    fig, ax = plt.subplots(figsize=(9.8, 5.0))
    ax.stackplot(
        x, c_serv, c_sales, c_plat, c_integ, c_mktg, c_ps,
        labels=["Agentforce Service", "Agentforce Sales", "Agentforce 360 Platform, Slack & Data 360",
                "Integration & Analytics (MuleSoft/Tableau/INFA)", "Marketing & Commerce", "Professional Services"],
        colors=[NAVY, BLUE, TEAL, AMBER, LT_BLUE, LIGHT_GREY], alpha=0.92
    )
    ax.axvline(3, color="white", ls="--", lw=1.4)
    ax.text(3.08, 60, "FY27E–FY31E\nForecast", fontsize=8, color=SLATE, fontweight="bold")
    for idx_i in [0, 3, 4, 8]:
        ax.text(idx_i, rev[idx_i] + 1.2, f"${rev[idx_i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 74)
    ax.set_title("Salesforce Disaggregated Revenue by Cloud Offering (FY23A–FY31E, $B)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8, ncol=2, frameon=True)
    add_footer(fig, "FY24 & FY26 Form 10-K Note 1; FY27E–FY31E Base Case Model [ASSUMPTION]")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "CORE PRIORITY: Revenue by Cloud Offering Stacked Area (FY23A–FY31E)", "Business / Revenue Model"))

    # ── CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar) ──────────
    g_am = row_vals(ws_rev, 28, scale=1000.0)
    g_eu = row_vals(ws_rev, 29, scale=1000.0)
    g_ap = row_vals(ws_rev, 30, scale=1000.0)

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.bar(x, g_am, color=NAVY, width=0.58, label="Americas (65.5% FY26)")
    ax.bar(x, g_eu, bottom=g_am, color=BLUE, width=0.58, label="Europe (24.1% FY26)")
    ax.bar(x, g_ap, bottom=g_am + g_eu, color=TEAL, width=0.58, label="Asia Pacific (10.4% FY26)")
    for i in range(len(x)):
        ax.text(x[i], rev[i] + 0.9, f"${rev[i]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x[i], g_am[i] / 2, f"{g_am[i]/rev[i]*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.2)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 74)
    ax.set_title("Salesforce Revenue by Geographic Region (FY23A–FY31E, $B)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5)
    add_footer(fig, "FY24 & FY26 Form 10-K Geographic Footnote; FY27E–FY31E Base Case Model [ASSUMPTION]")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "CORE PRIORITY: Revenue by Geography Stacked Bar (FY23A–FY31E)", "Geographic Mix"))

    # ── CHART 05: AI & Data Mix Shift (FY23A vs FY26A vs FY31E) ───────────────
    ai_data_pct = (c_plat + c_integ) / (rev - c_ps) * 100
    seat_pct    = (c_sales + c_serv) / (rev - c_ps) * 100
    mktg_pct    = c_mktg / (rev - c_ps) * 100
    pts = [0, 3, 8]
    lbls = ["FY2023A", "FY2026A", "FY2031E (Base)"]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    w = 0.25
    xp = np.arange(3)
    b1 = ax.bar(xp - w, [seat_pct[i] for i in pts], width=w, color=NAVY, label="Core Seat Clouds (Sales + Service)")
    b2 = ax.bar(xp,     [ai_data_pct[i] for i in pts], width=w, color=TEAL, label="AI, Platform & Data (Platform/Data 360 + Integration/INFA)")
    b3 = ax.bar(xp + w, [mktg_pct[i] for i in pts], width=w, color=LT_BLUE, label="Marketing & Commerce (ex-Braze)")
    for bars_grp in (b1, b2, b3):
        for b in bars_grp:
            ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.8, f"{b.get_height():.1f}%", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xp); ax.set_xticklabels(lbls, fontsize=10, fontweight="bold")
    ax.set_ylabel("% of Subscription & Support Revenue", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 62)
    ax.set_title("Structural Revenue Mix Pivot: AI/Data Platform Surpasses 50% of Subscription Mix by FY31E", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5)
    add_footer(fig, "FY24 & FY26 Form 10-K; Base Case Model Projections [ASSUMPTION]")
    save_fig(fig, "chart_05_cloud_mix_shift_ai_pivot.png")
    index_entries.append(("chart_05_cloud_mix_shift_ai_pivot.png", "AI & Data Mix Shift vs. Core Seat Clouds (FY23A–FY31E)", "Investment Thesis / AI Pivot"))

    # ── CHART 06: RPO & cRPO Contracted Backlog ───────────────────────────────
    crpo = row_vals(ws_rev, 40, cols=[2, 3, 4, 5, 6, 7, 8, 9, 10, 11], scale=1000.0)
    trpo = row_vals(ws_rev, 41, cols=[2, 3, 4, 5, 6, 7, 8, 9, 10, 11], scale=1000.0)
    rpo_lbls = ["FY23A", "FY24A", "FY25A", "FY26A", "Q2 FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xr = np.arange(len(rpo_lbls))
    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    ax.bar(xr, crpo, width=0.55, color=NAVY, label="Current RPO (cRPO — Next 12 Months)")
    ax.bar(xr, trpo - crpo, bottom=crpo, width=0.55, color=LT_BLUE, label="Non-Current RPO (>12 Months)")
    for i in range(len(xr)):
        ax.text(xr[i], trpo[i] + 1.5, f"${trpo[i]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xr[i], crpo[i]/2, f"${crpo[i]:.1f}B", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.axvline(4.5, color=SLATE, ls=":", lw=1.2)
    ax.set_xticks(xr); ax.set_xticklabels(rpo_lbls, fontsize=8.5)
    ax.set_ylabel("Remaining Performance Obligation ($B)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 128)
    ax.set_title("Contracted Revenue Visibility: Current & Total RPO ($B, FY23A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5)
    add_footer(fig, "FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q ($66.3B RPO / $33.5B cRPO, +14% YoY); Base Case [ASSUMPTION]")
    save_fig(fig, "chart_06_rpo_and_crpo_backlog.png")
    index_entries.append(("chart_06_rpo_and_crpo_backlog.png", "Current & Total Remaining Performance Obligation (RPO/cRPO)", "Revenue Visibility"))

    # ── CHART 07: Gross Profit & Gross Margin % ───────────────────────────────
    gp = row_vals(ws_is, 13, scale=1000.0)
    gm = row_vals(ws_is, 14, scale=0.01)
    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    ax1.bar(x, gp, color=[NAVY]*4 + [BLUE]*5, width=0.55, label="GAAP Gross Profit ($B)")
    for i in range(len(x)):
        ax1.text(x[i], gp[i] + 0.8, f"${gp[i]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, gm, color=TEAL, marker="s", lw=2.2, ms=6, label="GAAP Gross Margin %")
    for i in range(len(x)):
        ax2.text(x[i], gm[i] + 0.35, f"{gm[i]:.1f}%", ha="center", fontsize=8, color=TEAL, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(years, fontsize=9)
    ax1.set_ylabel("GAAP Gross Profit ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("GAAP Gross Margin (%)", fontsize=9.5, fontweight="bold", color=TEAL)
    ax1.set_ylim(0, 62); ax2.set_ylim(70, 84)
    ax1.set_title("GAAP Gross Profit ($B) & Gross Margin Trajectory (FY23A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5)
    add_footer(fig, "SEC Form 10-K (FY24, FY26), Base Case Financial Model [ASSUMPTION]")
    save_fig(fig, "chart_07_gross_profit_and_margin.png")
    index_entries.append(("chart_07_gross_profit_and_margin.png", "GAAP Gross Profit ($B) & Gross Margin % (FY23A–FY31E)", "Profitability"))

    # ── CHART 08: GAAP Operating Expense % of Revenue Leverage ────────────────
    rd_p = row_vals(ws_is, 15) / row_vals(ws_is, 8) * 100
    sm_p = row_vals(ws_is, 16) / row_vals(ws_is, 8) * 100
    ga_p = row_vals(ws_is, 17) / row_vals(ws_is, 8) * 100
    rs_p = row_vals(ws_is, 18) / row_vals(ws_is, 8) * 100
    tot_op = rd_p + sm_p + ga_p + rs_p
    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.bar(x, sm_p, width=0.58, color=NAVY, label="Sales & Marketing %")
    ax.bar(x, rd_p, bottom=sm_p, width=0.58, color=BLUE, label="Research & Development %")
    ax.bar(x, ga_p, bottom=sm_p + rd_p, width=0.58, color=TEAL, label="General & Administrative %")
    ax.bar(x, rs_p, bottom=sm_p + rd_p + ga_p, width=0.58, color=AMBER, label="Restructuring %")
    for i in range(len(x)):
        ax.text(x[i], tot_op[i] + 1.0, f"{tot_op[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.2)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Operating Expenses (% of Revenue)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 82)
    ax.set_title("Operating Expense Leverage: GAAP OpEx Drops from 70.0% (FY23A) to 52.0% (FY31E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5, ncol=2)
    add_footer(fig, "SEC Form 10-K (FY24, FY26) GAAP OpEx (inclusive of SBC & D&A); Base Case [ASSUMPTION]")
    save_fig(fig, "chart_08_opex_structure_leverage.png")
    index_entries.append(("chart_08_opex_structure_leverage.png", "GAAP Operating Expense % of Revenue Structure & Leverage", "Operating Leverage"))

    # ── CHART 09: GAAP vs Non-GAAP Operating Margin & SBC Gap ─────────────────
    gaap_m = row_vals(ws_is, 21, scale=0.01)
    ng_m   = row_vals(ws_is, 44, scale=0.01)
    sbc_m  = row_vals(ws_is, 41, scale=0.01)
    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    ax.plot(x, ng_m, color=BLUE, marker="s", lw=2.3, ms=6, label="Non-GAAP Operating Margin % (Excl. SBC, Intang. Amort., Restr.)")
    ax.plot(x, gaap_m, color=NAVY, marker="o", lw=2.5, ms=6, label="GAAP Operating Margin % (SBC & D&A Strictly Expensed)")
    ax.fill_between(x, gaap_m, ng_m, color=PALE_BLUE, alpha=0.45, label="GAAP-to-Non-GAAP Spread (SBC + Intangibles + Restructuring)")
    ax.plot(x, sbc_m, color=RED, marker="^", ls="--", lw=1.8, ms=5, label="Stock-Based Compensation % of Revenue")
    for i in [0, 3, 4, 8]:
        ax.text(x[i], ng_m[i] + 1.0, f"{ng_m[i]:.1f}%", ha="center", fontsize=8, color=BLUE, fontweight="bold")
        ax.text(x[i], gaap_m[i] - 2.3, f"{gaap_m[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Margin / Expense (% of Revenue)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 44)
    ax.set_title("GAAP vs. Non-GAAP Operating Margin Convergence & SBC Discipline (FY23A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8, frameon=True)
    add_footer(fig, "FY24 & FY26 Form 10-K, Q2 FY27 ER Guidance (20.1% GAAP / 34.3% Non-GAAP FY27E), Base Case [ASSUMPTION]")
    save_fig(fig, "chart_09_gaap_vs_nongaap_margin_bridge.png")
    index_entries.append(("chart_09_gaap_vs_nongaap_margin_bridge.png", "GAAP vs. Non-GAAP Operating Margin & SBC Burden", "Earnings Quality / SBC Rigor"))

    # ── CHART 10: GAAP EBITDA & GAAP EBIT Trajectory ──────────────────────────
    ebitda = row_vals(ws_is, 38, scale=1000.0)
    ebit   = row_vals(ws_is, 20, scale=1000.0)
    ebitda_m = row_vals(ws_is, 39, scale=0.01)
    fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
    w = 0.36
    ax1.bar(x - w/2, ebitda, width=w, color=BLUE, label="GAAP EBITDA ($B, SBC Expensed)")
    ax1.bar(x + w/2, ebit,   width=w, color=NAVY, label="GAAP EBIT ($B, SBC Expensed)")
    for i in [0, 3, 4, 8]:
        ax1.text(x[i] - w/2, ebitda[i] + 0.4, f"${ebitda[i]:.1f}B", ha="center", fontsize=7.5, color=BLUE, fontweight="bold")
        ax1.text(x[i] + w/2, ebit[i] + 0.4, f"${ebit[i]:.1f}B", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, ebitda_m, color=AMBER, marker="o", lw=2.0, label="GAAP EBITDA Margin %")
    ax1.set_xticks(x); ax1.set_xticklabels(years, fontsize=9)
    ax1.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("GAAP EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax1.set_ylim(0, 26); ax2.set_ylim(10, 40)
    ax1.set_title("GAAP EBITDA & GAAP Operating Income Expansion (FY23A–FY31E, SBC Expensed)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5)
    add_footer(fig, "SEC Form 10-K (FY24, FY26), Base Case Financial Model [ASSUMPTION]")
    save_fig(fig, "chart_10_ebitda_and_ebit_trajectory.png")
    index_entries.append(("chart_10_ebitda_and_ebit_trajectory.png", "GAAP EBITDA & GAAP EBIT Expansion (FY23A–FY31E)", "Profitability"))

    # ── CHART 11: GAAP vs Non-GAAP Diluted EPS ────────────────────────────────
    eps_cols = [3, 4, 5, 7, 8, 9, 10, 11]
    eps_yrs  = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xe = np.arange(len(eps_yrs))
    g_eps  = row_vals(ws_is, 34, cols=eps_cols)
    ng_eps = row_vals(ws_is, 45, cols=eps_cols)
    fig, ax = plt.subplots(figsize=(9.5, 4.6))
    w = 0.36
    ax.bar(xe - w/2, g_eps,  width=w, color=NAVY, label="GAAP Diluted EPS ($)")
    ax.bar(xe + w/2, ng_eps, width=w, color=TEAL, label="Non-GAAP Diluted EPS ($)")
    for i in range(len(xe)):
        ax.text(xe[i] - w/2, g_eps[i] + 0.4, f"${g_eps[i]:.2f}", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
        ax.text(xe[i] + w/2, ng_eps[i] + 0.4, f"${ng_eps[i]:.2f}", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
    ax.axvline(2.5, color=SLATE, ls=":", lw=1.2)
    ax.set_xticks(xe); ax.set_xticklabels(eps_yrs, fontsize=9)
    ax.set_ylabel("Diluted EPS ($ / Share)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 28)
    ax.set_title("Diluted EPS Growth: GAAP vs. Non-GAAP (FY24A–FY31E; FY27E Reflects H1 Strat. Inv. Gains)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5)
    add_footer(fig, "FY26 Form 10-K, Q2 FY27 Form 10-Q/ER, Base Case Financial Model [ASSUMPTION]")
    save_fig(fig, "chart_11_eps_gaap_vs_nongaap.png")
    index_entries.append(("chart_11_eps_gaap_vs_nongaap.png", "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY24A–FY31E)", "Earnings / Share Accretion"))

    # ── CHART 12: Levered FCF vs SBC-Adjusted Economic FCF ────────────────────
    lfcf = row_vals(ws_cf, 40, scale=1000.0)
    efcf = row_vals(ws_cf, 43, scale=1000.0)
    sbc_b = row_vals(ws_cf, 9, scale=1000.0)
    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    w = 0.36
    ax.bar(x - w/2, lfcf, width=w, color=BLUE, label="Levered FCF (CFO - CapEx; Mgmt Basis)")
    ax.bar(x + w/2, efcf, width=w, color=NAVY, label="SBC-Adjusted Economic FCF (Levered FCF - SBC)")
    ax.plot(x, sbc_b, color=RED, marker="o", ls="--", lw=1.8, label="Annual SBC Expense ($B)")
    for i in [0, 3, 4, 8]:
        ax.text(x[i] - w/2, lfcf[i] + 0.4, f"${lfcf[i]:.1f}B", ha="center", fontsize=7.5, color=BLUE, fontweight="bold")
        ax.text(x[i] + w/2, efcf[i] + 0.4, f"${efcf[i]:.1f}B", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 27)
    ax.set_title("Cash Flow Quality: Levered FCF vs. SBC-Adjusted True Economic FCF (FY23A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8.5)
    add_footer(fig, "FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q; DCF UFCF strictly expenses 100% of SBC [ASSUMPTION]")
    save_fig(fig, "chart_12_fcf_vs_sbc_adjusted_fcf.png")
    index_entries.append(("chart_12_fcf_vs_sbc_adjusted_fcf.png", "Levered FCF vs. SBC-Adjusted Economic FCF & SBC Burden", "Cash Flow Quality"))

    # ── CHART 13: Cumulative Capital Allocation (FY23A–H1 FY27A) ──────────────
    # Exact SEC CF sums FY23+FY24+FY25+FY26+6M FY27:
    # Buybacks: 4000+7620+7829+12596+27332 = 59,377 ($59.4B)
    # M&A: 439+82+2734+9268+1504 = 14,027 ($14.0B)
    # Strategic Inv (net): 195+388+413+1774+689 = 3,459 ($3.5B)
    # Dividends: 0+0+1537+1587+729 = 3,853 ($3.9B)
    # CapEx: 798+736+658+594+316 = 3,102 ($3.1B)
    cats = ["Share Repurchases\n(incl. $25B ASR)", "Acquisitions\n(incl. Informatica)", "Cash Dividends\n(Initiated FY25)", "Strategic Inv.\n(Net Ventures)", "Capital\nExpenditures"]
    vals_ca = [59.4, 14.0, 3.9, 3.5, 3.1]
    fig, ax = plt.subplots(figsize=(9.2, 4.5))
    bars = ax.barh(cats[::-1], vals_ca[::-1], color=[LIGHT_GREY, LT_BLUE, TEAL, AMBER, NAVY], height=0.58)
    for b in bars:
        ax.text(b.get_width() + 0.8, b.get_y() + b.get_height()/2, f"${b.get_width():.1f}B", va="center", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlabel("Cumulative Capital Deployed ($ Billions, FY2023A – H1 FY2027A)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(0, 68)
    ax.set_title("Salesforce Cumulative Capital Deployment: $83.9B Deployed Since FY2023 (71% to Buybacks)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    add_footer(fig, "SEC Form 10-K (FY24, FY26) & Q2 FY27 Form 10-Q Cash Flow Statements (4.5-year cumulative actuals)")
    save_fig(fig, "chart_13_capital_allocation_waterfall.png")
    index_entries.append(("chart_13_capital_allocation_waterfall.png", "Cumulative Capital Allocation Breakdown (FY23A–H1 FY27A)", "Capital Allocation"))

    # ── CHART 14: Debt, Cash & Net Debt / EBITDA Deleveraging Path ────────────
    bs_cols_plot = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    bs_lbls_plot = ["FY23A", "FY24A", "FY25A", "FY26A", "Q2 FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xb = np.arange(len(bs_lbls_plot))
    debt_b = row_vals(ws_bs, 41, cols=bs_cols_plot, scale=1000.0)
    cash_b = row_vals(ws_bs, 42, cols=bs_cols_plot, scale=1000.0)
    nd_eb  = row_vals(ws_bs, 45, cols=bs_cols_plot)
    fig, ax1 = plt.subplots(figsize=(9.6, 4.7))
    w = 0.36
    ax1.bar(xb - w/2, debt_b, width=w, color=AMBER, label="Gross Financial Debt ($B, Excl. Op. Leases)")
    ax1.bar(xb + w/2, cash_b, width=w, color=TEAL,  label="Cash & Marketable Securities ($B)")
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(xb, nd_eb, color=NAVY, marker="o", lw=2.2, ms=6, label="Net Financial Debt / GAAP EBITDA (x)")
    ax2.axhline(0, color=SLATE, lw=0.8)
    for i in [3, 4, 5, 7, 9]:
        ax2.text(xb[i], nd_eb[i] + 0.18, f"{nd_eb[i]:.1f}x", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_xticks(xb); ax1.set_xticklabels(bs_lbls_plot, fontsize=8.5)
    ax1.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("Net Financial Debt / GAAP EBITDA (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 56); ax2.set_ylim(-1.8, 3.4)
    ax1.set_title("Balance Sheet Recapitalization & Organic Deleveraging Path (FY23A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8)
    add_footer(fig, "FY26 10-K, Q2 FY27 10-Q (excl. $2.46B ASC 842 operating leases), Base Case Model [ASSUMPTION]")
    save_fig(fig, "chart_14_debt_maturity_and_deleveraging.png")
    index_entries.append(("chart_14_debt_maturity_and_deleveraging.png", "Gross Debt, Cash & Net Debt/EBITDA Deleveraging Path", "Balance Sheet & Credit"))

    # ── CHART 15: Diluted Share Count Compression ─────────────────────────────
    sh = row_vals(ws_is, 32)
    fig, ax = plt.subplots(figsize=(9.0, 4.4))
    ax.plot(x, sh, color=NAVY, marker="o", lw=2.5, ms=7)
    ax.fill_between(x, 700, sh, color=PALE_BLUE, alpha=0.45)
    for i in range(len(x)):
        ax.text(x[i], sh[i] + 8, f"{sh[i]:.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("$25B ASR + Open-Market\nBuybacks (-12.3% YoY)", xy=(4, sh[4]), xytext=(4.3, 935),
                fontsize=8.5, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2))
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Weighted-Average Diluted Shares (Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(700, 1050)
    ax.set_title("Aggressive Share Count Shrinkage: -24% Cumulative Diluted Share Reduction (FY23A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    add_footer(fig, "FY24 & FY26 Form 10-K, Q2 FY27 ER Guidance (838M FY27E), Base Case Buybacks [ASSUMPTION]")
    save_fig(fig, "chart_15_share_count_compression.png")
    index_entries.append(("chart_15_share_count_compression.png", "Weighted-Average Diluted Share Count Trajectory (FY23A–FY31E)", "Capital Return / EPS Torque"))

    # ── CHART 16: Bear / Base / Bull Revenue & GAAP EBIT Margin Comparison ────
    fy_scen = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xs = np.arange(len(fy_scen))
    s_idx = [3, 5, 6, 7, 8, 9]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.5))
    for d, col_c, lbl in [(bull, GREEN, "Bull ($349 | 12.3% CAGR)"), (base, NAVY, "Base ($252 | 9.1% CAGR)"), (bear, RED, "Bear ($159 | 4.5% CAGR)")]:
        ax1.plot(xs, [d["rev_fy23_31"][i]/1000 for i in s_idx], color=col_c, marker="o", lw=2.2, label=lbl)
        ax2.plot(xs, [d["ebit_m_fy23_31"][i] for i in s_idx], color=col_c, marker="s", lw=2.2, label=lbl.split(" |")[0])
    ax1.set_xticks(xs); ax1.set_xticklabels(fy_scen, fontsize=8.5)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Revenue Trajectory by Scenario ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=8)
    ax2.set_xticks(xs); ax2.set_xticklabels(fy_scen, fontsize=8.5)
    ax2.set_ylabel("GAAP Operating Margin (%)", fontsize=9.5, fontweight="bold")
    ax2.set_title("GAAP EBIT Margin by Scenario (%)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", fontsize=8)
    fig.suptitle("Salesforce Scenario Analysis: Agentforce Inflection vs. Seat Compression (FY26A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    add_footer(fig, "CRM_Financial_Model_2026-11-30.xlsx (Scenarios Tab: Case 1 Bear / Case 2 Base / Case 3 Bull) [ASSUMPTION]")
    save_fig(fig, "chart_16_scenario_comparison_rev_ebit.png")
    index_entries.append(("chart_16_scenario_comparison_rev_ebit.png", "Bear / Base / Bull Revenue & GAAP EBIT Margin Trajectories", "Scenario Analysis"))

    # ── CHART 17: Peer Rule of 40 vs EV/NTM EBITDA Scatter ───────────────────
    p_names, p_r40, p_ev_eb, p_pe = [], [], [], []
    for r in range(6, 14):
        p_names.append(ws_comps.cell(r, 1).value.split("(")[1].replace(")", ""))
        p_r40.append(float(ws_comps.cell(r, 14).value) * 100)
        p_ev_eb.append(float(ws_comps.cell(r + 18, 8).value))
        p_pe.append(float(ws_comps.cell(r + 18, 9).value))
    crm_r40 = 45.9  # FY27E YoY rev gr 11.4% + LTM FCF margin 34.5%
    crm_ev_eb = float(ws_comps.cell(38, 8).value)
    crm_pe = float(ws_comps.cell(38, 9).value)

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.scatter(p_r40, p_ev_eb, s=90, color=BLUE, edgecolors=NAVY, lw=1.0, zorder=4, label="Enterprise Software Peers")
    ax.scatter([crm_r40], [crm_ev_eb], s=150, color=AMBER, edgecolors=NAVY, lw=1.5, marker="D", zorder=5, label="Salesforce (CRM) — Discounted vs. Quality")
    for nm, rx, ey in zip(p_names, p_r40, p_ev_eb):
        dy = 0.6 if nm not in ("INTU", "ORCL") else -1.1
        ax.annotate(nm, (rx, ey), xytext=(4, dy*5), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("CRM\n(45.9%, 13.6x)", (crm_r40, crm_ev_eb), xytext=(8, -18), textcoords="offset points",
                fontsize=9, fontweight="bold", color=AMBER, bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=AMBER))
    ax.axhline(base["peer_med_ev_ntm_ebitda"], color=SLATE, ls="--", lw=1.1, label=f"Peer Median EV/NTM EBITDA: {base['peer_med_ev_ntm_ebitda']:.1f}x")
    ax.axvline(41.9, color=SLATE, ls=":", lw=1.0, label="Peer Median Rule of 40: 41.9%")
    ax.set_xlabel("Rule of 40 (NTM Revenue Growth % + LTM FCF Margin %)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("EV / NTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(28, 67); ax.set_ylim(5, 25)
    ax.set_title("Peer Valuation vs. Operating Quality: CRM Trades Below Median Despite 45.9% Rule of 40", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8)
    add_footer(fig, "Yahoo Finance market data as of 2026-11-27 (SAP EUR converted @ 1.0884); CRM_Financial_Model_2026-11-30.xlsx")
    save_fig(fig, "chart_17_peer_rule_of_40_vs_multiple.png")
    index_entries.append(("chart_17_peer_rule_of_40_vs_multiple.png", "Enterprise Software Peers: Rule of 40 vs. EV/NTM EBITDA", "Comparable Companies"))

    # ── CHART 18: Peer Multiples Bar Comparison (EV/NTM EBITDA & Fwd P/E) ─────
    all_tks = p_names + ["CRM"]
    all_eb  = p_ev_eb + [crm_ev_eb]
    all_pe  = p_pe + [crm_pe]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.6))
    bar_c = [BLUE]*len(p_names) + [AMBER]
    order1 = np.argsort(all_eb)
    ax1.barh([all_tks[i] for i in order1], [all_eb[i] for i in order1], color=[bar_c[i] for i in order1], height=0.6)
    ax1.axvline(base["peer_med_ev_ntm_ebitda"], color=NAVY, ls="--", lw=1.3, label=f"Median: {base['peer_med_ev_ntm_ebitda']:.1f}x")
    for idx_i, i in enumerate(order1):
        ax1.text(all_eb[i] + 0.3, idx_i, f"{all_eb[i]:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax1.set_title("EV / NTM EBITDA (x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xlim(0, 25); ax1.legend(loc="lower right", fontsize=8)

    order2 = np.argsort(all_pe)
    ax2.barh([all_tks[i] for i in order2], [all_pe[i] for i in order2], color=[bar_c[i] for i in order2], height=0.6)
    ax2.axvline(base["peer_med_fwd_pe"], color=NAVY, ls="--", lw=1.3, label=f"Median: {base['peer_med_fwd_pe']:.1f}x")
    for idx_i, i in enumerate(order2):
        ax2.text(all_pe[i] + 0.3, idx_i, f"{all_pe[i]:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax2.set_title("Forward Non-GAAP P/E (x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_xlim(0, 26); ax2.legend(loc="lower right", fontsize=8)

    fig.suptitle("Relative Valuation Benchmarking vs. Enterprise Cloud Software Peers (2026-11-27)", fontsize=12, fontweight="bold", color=NAVY, y=1.02)
    add_footer(fig, "Yahoo Finance consensus & closing prices as of 2026-11-27; CRM Base Case Model")
    save_fig(fig, "chart_18_peer_valuation_multiples.png")
    index_entries.append(("chart_18_peer_valuation_multiples.png", "Peer Multiples Comparison: EV/NTM EBITDA & Forward P/E", "Comparable Companies"))

    # ── CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (fmt='.2f') ────
    g_vals = [float(ws_dcf.cell(69, c).value) * 100 for c in range(3, 8)]
    w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(70, 75)]
    grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(70, 75)])
    fig, ax = plt.subplots(figsize=(8.6, 5.2))
    sns.heatmap(
        grid, annot=True, fmt=".2f", cmap="YlGnBu", ax=ax,
        xticklabels=[f"{v:.2f}%" for v in g_vals],
        yticklabels=[f"{v:.2f}%" for v in w_vals],
        linewidths=0.8, linecolor="white",
        cbar_kws={"label": "Implied Share Price ($ USD)"},
        annot_kws={"size": 9.5, "weight": "bold"}
    )
    # Highlight center Base Case cell (row 2, col 2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=AMBER, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_title("DCF Implied Share Price Sensitivity: WACC vs. Terminal Growth Rate (SBC Expensed)\nBase Center: $261.52 (WACC 9.27%, g 2.75%) | All 25 Cells > $198.21 Current Price", fontsize=11, fontweight="bold", color=NAVY, pad=12)
    add_footer(fig, "CRM_Financial_Model_2026-11-30.xlsx (DCF Tab Live SUMPRODUCT Grid; EOY t=1.0..5.0; SBC Strictly Expensed)")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "CORE PRIORITY: 5×5 DCF Sensitivity Heatmap (WACC × Terminal g)", "Valuation Sensitivity"))

    # ── CHART 32 (CORE PRIORITY): Valuation Football Field ───────────────────
    ff_rows = [
        ("DCF — Perpetuity Growth (50% Wt)",      float(ws_val["B13"].value), float(ws_val["C13"].value), float(ws_val["D13"].value), NAVY),
        ("DCF — Exit EV/EBITDA 13.5x (25% Wt)",   float(ws_val["B14"].value), float(ws_val["C14"].value), float(ws_val["D14"].value), BLUE),
        ("Comps — EV/FY27E EBITDA (25% Wt)",      float(ws_val["B15"].value), float(ws_val["C15"].value), float(ws_val["D15"].value), TEAL),
        ("Comps — Fwd Non-GAAP P/E (0% X-Check)", float(ws_val["B16"].value), float(ws_val["C16"].value), float(ws_val["D16"].value), LT_BLUE),
        ("Precedent Software M&A (0% X-Check)",   float(ws_val["B18"].value), float(ws_val["C18"].value), float(ws_val["D18"].value), SLATE),
        ("52-Week Trading Range (Reference)",     float(ws_val["B17"].value), float(ws_val["C17"].value), float(ws_val["D17"].value), LIGHT_GREY),
        ("Bear / Base / Bull Scenarios",          bear["target_rounded"],     base["target_rounded"],     bull["target_rounded"],     AMBER),
    ]
    fig, ax = plt.subplots(figsize=(10.0, 5.2))
    y_pos = np.arange(len(ff_rows))[::-1]
    for idx_r, (lbl, lo, mid, hi, col_c) in enumerate(ff_rows):
        yp = y_pos[idx_r]
        ax.barh(yp, hi - lo, left=lo, height=0.52, color=col_c, alpha=0.85, edgecolor=NAVY, lw=0.7)
        ax.plot([mid, mid], [yp - 0.26, yp + 0.26], color="white", lw=2.2)
        ax.text(lo - 4, yp, f"${lo:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(hi + 4, yp, f"${hi:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(mid, yp, f"${mid:.0f}", ha="center", va="center", fontsize=8, fontweight="bold", color="white" if col_c not in (LIGHT_GREY, LT_BLUE) else NAVY)
    ax.axvline(198.21, color=RED, ls="--", lw=1.8, label="Current Price: $198.21 (2026-11-27)")
    ax.axvline(252.00, color=GREEN, ls="-", lw=2.0, label="12M Price Target: $252.00 (+27.1% | BUY)")
    ax.set_yticks(y_pos); ax.set_yticklabels([r[0] for r in ff_rows], fontsize=9, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($ USD)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(105, 395)
    ax.set_title("Salesforce, Inc. (NYSE: CRM) — Multi-Methodology Valuation Football Field ($/Share)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    add_footer(fig, "CRM_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab) | Current Price $198.21 (2026-11-27) | Target $252.00")
    save_fig(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "CORE PRIORITY: Multi-Methodology Valuation Football Field", "Valuation Summary"))

    # Write chart_index.txt
    lines = [
        "SALESFORCE, INC. (NYSE: CRM) — CHART INDEX (300 DPI PNGs)",
        "Report Date: 2026-11-30 | Valuation Date: 2026-11-27 ($198.21) | 12M Target: $252.00 (BUY)",
        f"Total Charts Generated: {len(index_entries)} (including all 4 core priority charts: chart_03, chart_04, chart_28, chart_32)",
        "Omission Log (No-Fabrication Rule): Undisclosed SaaS cohort retention curves, private funding rounds, and customer-size ACV buckets are omitted because Salesforce does not report quantitative cohort tables in Form 10-K/10-Q filings.",
        "=" * 96,
        "",
    ]
    for i, (fn, title, sec) in enumerate(index_entries, 1):
        lines.append(f"{i:02d}. {fn:<46s} | {title} [{sec}]")
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"Generated {len(index_entries)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
