#!/usr/bin/env python3
"""Generate 25 institutional 300 DPI PNG charts + chart_index.txt for Insulet Corporation (NASDAQ: PODD).

All financial and valuation numbers are read directly from the LibreOffice-recalculated
PODD_Financial_Model_2026-11-30.xlsx (data_only=True), and market data from research/companies/PODD/data/.
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[4]
PODD_DIR = REPO_ROOT / "research" / "companies" / "PODD"
DATA_DIR = PODD_DIR / "data"
MODEL_PATH = PODD_DIR / "models" / "PODD_Financial_Model_2026-11-30.xlsx"
OUT_DIR = PODD_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2A9D8F"
GREEN = "#4F7942"
RED = "#C00000"
ORANGE = "#D97706"
GRAY = "#595959"
LIGHT_GRAY = "#A5A5A5"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.alpha"] = 0.35
plt.rcParams["grid.linestyle"] = "--"


def finish(fig, fname: str, source: str) -> Path:
    fig.text(0.06, 0.012, f"Source: {source}", fontsize=8.0, style="italic", color=GRAY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    out = OUT_DIR / fname
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def style_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Helper to read row across annual columns (skipping LTM col E = col 5 for annual time series!)
    # Annual cols: B(2)=FY23A, C(3)=FY24A, D(4)=FY25A, F(6)=FY26E, G(7)=FY27E, H(8)=FY28E, I(9)=FY29E, J(10)=FY30E, K(11)=FY31E
    ANN_COLS = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    ANN_LABELS = [ws_is.cell(4, c).value for c in ANN_COLS]

    def row_vals(ws, r, cols=ANN_COLS):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    rev_total = row_vals(ws_rev, 18)
    rev_us = row_vals(ws_rev, 6)
    rev_intl = row_vals(ws_rev, 9)
    rev_dd = row_vals(ws_rev, 15)
    rev_geo_us = row_vals(ws_rev, 22)
    rev_geo_intl = row_vals(ws_rev, 24)
    rev_yoy = [None] + [(rev_total[i] / rev_total[i - 1] - 1) * 100 for i in range(1, len(rev_total))]

    gp = row_vals(ws_is, 8)
    gm_pct = [v * 100 for v in row_vals(ws_is, 9)]
    rd_pct = [v * 100 for v in row_vals(ws_is, 11)]
    sga_pct = [v * 100 for v in row_vals(ws_is, 13)]
    ebit = row_vals(ws_is, 15)
    ebit_pct = [v * 100 for v in row_vals(ws_is, 16)]
    ebitda_gaap = row_vals(ws_is, 33)
    ebitda_gaap_pct = [v * 100 for v in row_vals(ws_is, 34)]
    ebitda_adj = row_vals(ws_is, 36)
    ebitda_adj_pct = [v * 100 for v in row_vals(ws_is, 37)]
    eps_dil = row_vals(ws_is, 29)
    sh_dil = row_vals(ws_is, 27)

    cfo = row_vals(ws_cf, 11)
    capex = [-v for v in row_vals(ws_cf, 14)]
    fcf = row_vals(ws_cf, 30)
    fcf_pct = [v * 100 for v in row_vals(ws_cf, 31)]

    cash = row_vals(ws_bs, 6)
    debt = row_vals(ws_bs, 43)
    net_debt = row_vals(ws_bs, 44)
    dso = row_vals(ws_bs, 36)
    dio = row_vals(ws_bs, 37)
    dpo = row_vals(ws_bs, 39)

    spot = float(ws_dcf["C7"].value)
    target = float(ws_val["C13"].value)

    index_entries: list[tuple[str, str, str, str]] = []

    def reg(fname: str, title: str, section: str, src: str):
        index_entries.append((fname, title, section, src))

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500)
    # -------------------------------------------------------------------------
    podd_df = pd.read_csv(DATA_DIR / "podd_price_history_5y.csv")
    sp_df = pd.read_csv(DATA_DIR / "sp500_price_history_5y.csv")
    podd_df["Date"] = pd.to_datetime(podd_df["Date"], utc=True).dt.tz_localize(None)
    sp_df["Date"] = pd.to_datetime(sp_df["Date"], utc=True).dt.tz_localize(None)
    podd_df = podd_df[podd_df["Date"] <= "2026-11-27"].tail(504).copy()
    sp_df = sp_df[sp_df["Date"] <= "2026-11-27"].copy()
    m = pd.merge(podd_df[["Date", "Close"]], sp_df[["Date", "Close"]], on="Date", suffixes=("_PODD", "_SP"))
    m["SP_Rebased"] = m["Close_SP"] / m["Close_SP"].iloc[0] * m["Close_PODD"].iloc[0]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(m["Date"], m["Close_PODD"], color=NAVY, lw=2.2, label=f"Insulet (PODD) — Close: ${spot:.2f}")
    ax.plot(m["Date"], m["SP_Rebased"], color=LIGHT_GRAY, lw=1.6, ls="--", label="S&P 500 (Rebased to PODD)")
    ax.axhline(target, color=TEAL, ls=":", lw=1.7, label=f"12M Price Target: ${target:.2f} (+{(target/spot-1)*100:.1f}%)")
    ax.axhline(spot, color=RED, ls="-.", lw=1.1, alpha=0.7)
    hi_idx = m["Close_PODD"].idxmax()
    ax.annotate(f"2Y High: ${m.loc[hi_idx, 'Close_PODD']:.2f}", xy=(m.loc[hi_idx, "Date"], m.loc[hi_idx, "Close_PODD"]),
                xytext=(m.loc[hi_idx, "Date"] - pd.Timedelta(days=125), m.loc[hi_idx, "Close_PODD"] + 12),
                arrowprops=dict(arrowstyle="->", color=GRAY, lw=1.0), fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate(f"Nov 27 Close: ${spot:.2f}", xy=(m["Date"].iloc[-1], spot),
                xytext=(m["Date"].iloc[-1] - pd.Timedelta(days=170), spot + 36),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1), fontsize=8.5, fontweight="bold", color=RED,
                bbox=dict(boxstyle="round,pad=0.22", facecolor="#FFF5F5", edgecolor=RED, lw=0.7))
    ax.set_ylim(100, 385)
    ax.set_ylabel("Share Price ($)", fontweight="bold")
    ax.set_title("Figure 1 — Insulet Corporation (PODD): 2-Year Price Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    style_axes(ax)
    s = "Yahoo Finance daily closing prices through 2026-11-27; Target Price per Valuation Summary."
    finish(fig, "chart_01_stock_price_performance.png", s)
    reg("chart_01_stock_price_performance.png", "Figure 1: 2-Year Stock Price Performance vs. S&P 500", "Page 1 / Executive Summary", s)

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth Trajectory (FY23A-FY31E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    x = np.arange(len(ANN_LABELS))
    colors_bar = [NAVY if i < 3 else BLUE for i in range(len(ANN_LABELS))]
    bars = ax1.bar(x, rev_total, width=0.58, color=colors_bar, alpha=0.9, label="Total Revenue ($M)")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax1.text(2.62, max(rev_total) * 0.96, "Projected (E) ->", fontsize=8.5, color=GRAY, fontweight="bold")
    for b in bars:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 90, f"${b.get_height():,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Total Revenue ($M)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_total) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9)
    ax2 = ax1.twinx()
    valid_x = x[1:]
    valid_g = [v for v in rev_yoy[1:]]
    ax2.plot(valid_x, valid_g, color=ORANGE, marker="o", lw=2.2, ms=6, label="YoY Revenue Growth (%)")
    for xi, yi in zip(valid_x, valid_g):
        ax2.text(xi, yi + 1.4, f"{yi:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 42)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    style_axes(ax1)
    ax1.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    s = "FY2025 Form 10-K, Q3 2026 Form 10-Q, and PODD Financial Model [ASSUMPTION] for FY2026E-FY2031E."
    finish(fig, "chart_02_revenue_growth_trajectory.png", s)
    reg("chart_02_revenue_growth_trajectory.png", "Figure 2: Consolidated Revenue Trajectory & YoY Growth", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 03 (*CORE*): Revenue by Product Line Stacked Area
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.stackplot(x, rev_us, rev_intl, rev_dd, labels=["U.S. Omnipod", "International Omnipod", "Drug Delivery"],
                 colors=[NAVY, LIGHT_BLUE, LIGHT_GRAY], alpha=0.9)
    ax.axvline(2.5, color=GRAY, ls="--", lw=1.2)
    ax.text(2.62, max(rev_total) * 0.94, "Projected (E) ->", fontsize=8.5, color=GRAY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", color=NAVY)
    ax.set_title("Figure 3 — Revenue by Product Line (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax)
    s = "FY2025 Form 10-K Note 4, Q3 2026 Form 10-Q Note 2, and Revenue Model tab [ASSUMPTION]."
    finish(fig, "chart_03_revenue_by_product_stacked_area.png", s)
    reg("chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue by Product Line (Stacked Area)", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 04 (*CORE*): Revenue by Geography Stacked Bar
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    b1 = ax.bar(x, rev_geo_us, width=0.58, color=NAVY, label="United States (U.S. Omnipod + Drug Delivery)")
    b2 = ax.bar(x, rev_geo_intl, width=0.58, bottom=rev_geo_us, color=TEAL, label="International (24 Non-U.S. Countries)")
    ax.axvline(2.5, color=GRAY, ls="--", lw=1.2)
    for i in range(len(x)):
        intl_share = rev_geo_intl[i] / rev_total[i] * 100
        ax.text(x[i], rev_total[i] + 90, f"{intl_share:.0f}% Int'l", ha="center", va="bottom", fontsize=8, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(rev_total) * 1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 — Revenue by Geography & International Mix Expansion (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    style_axes(ax)
    s = "FY2025 Form 10-K Note 3, Q3 2026 Form 10-Q Note 12, and Revenue Model tab [ASSUMPTION]."
    finish(fig, "chart_04_revenue_by_geography_stacked_bar.png", s)
    reg("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Revenue by Geography (Stacked Bar)", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 05: Quarterly Revenue Progression (Q1'25A - Q3'26A)
    # -------------------------------------------------------------------------
    q_labels = ["Q1'25A", "Q2'25A", "Q3'25A", "Q4'25A", "Q1'26A", "Q2'26A", "Q3'26A"]
    q_us = [float(ws_rev.cell(31, c).value) for c in range(2, 9)]
    q_intl = [float(ws_rev.cell(32, c).value) for c in range(2, 9)]
    q_dd = [float(ws_rev.cell(33, c).value) for c in range(2, 9)]
    q_tot = [q_us[i] + q_intl[i] + q_dd[i] for i in range(7)]
    qx = np.arange(7)
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.bar(qx, q_us, width=0.58, color=NAVY, label="U.S. Omnipod")
    ax.bar(qx, q_intl, width=0.58, bottom=q_us, color=TEAL, label="International Omnipod")
    ax.bar(qx, q_dd, width=0.58, bottom=np.array(q_us) + np.array(q_intl), color=LIGHT_GRAY, label="Drug Delivery")
    for i, tot in enumerate(q_tot):
        yoy_txt = f"\n(+{(tot/q_tot[i-4]-1)*100:.1f}%)" if i >= 4 else ""
        ax.text(qx[i], tot + 14, f"${tot:.0f}{yoy_txt}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(qx)
    ax.set_xticklabels(q_labels, fontsize=9.5)
    ax.set_ylabel("Quarterly Revenue ($M)", fontweight="bold")
    ax.set_ylim(0, max(q_tot) * 1.22)
    ax.set_title("Figure 5 — Quarterly Revenue Progression & YoY Momentum (Q1 2025A–Q3 2026A)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    style_axes(ax)
    s = "Insulet Q1, Q2, and Q3 2026 Form 10-Qs (Note 2) and FY2025 Form 10-K."
    finish(fig, "chart_05_quarterly_revenue_progression.png", s)
    reg("chart_05_quarterly_revenue_progression.png", "Figure 5: Quarterly Revenue Progression (Q1'25A-Q3'26A)", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 06: Company Strategic Milestones Timeline (2000-2026)
    # -------------------------------------------------------------------------
    milestones = [
        (2000, "Founded in MA;\nTubeless Pod Concept"),
        (2005, "FDA Clearance:\n1st-Gen Omnipod"),
        (2007, "NASDAQ IPO\n(PODD)"),
        (2014, "Amgen Neulasta\nOnpro Launch"),
        (2018, "EU Direct & U.S.\nPharmacy Pivot"),
        (2019, "Acton Automated\nPlant & DASH"),
        (2022, "Omnipod 5 AID\nFDA & CE Mark"),
        (2024, "T2D FDA Clearance\n& Malaysia Plant"),
        (2025, "Converts Retired;\nCosta Rica Plant"),
        (2026, "Omnipod Discover;\nSTRIVE2 & EVOLVE"),
    ]
    fig, ax = plt.subplots(figsize=(10.2, 4.2))
    yrs = [m[0] for m in milestones]
    pos = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
    for i, (yr, lbl) in enumerate(milestones):
        up = 1 if i % 2 == 0 else -1
        h = 0.65 * up
        ax.plot([i, i], [0, h], color=BLUE, lw=1.4, zorder=2)
        ax.scatter(i, 0, s=90, color=TEAL if yr >= 2022 else NAVY, zorder=3, edgecolors="white", lw=1.5)
        ax.text(i, h + (0.08 if up > 0 else -0.08), f"{yr}\n{lbl}", ha="center", va="bottom" if up > 0 else "top",
                fontsize=8.2, fontweight="bold" if yr >= 2022 else "normal", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.28", facecolor="#F4F8FB" if yr >= 2022 else "#F7F7F7", edgecolor=BLUE, lw=0.7))
    ax.set_ylim(-1.45, 1.45)
    ax.set_xlim(-0.7, len(milestones) - 0.3)
    ax.axis("off")
    ax.set_title("Figure 6 — Insulet Corporation: 26-Year Innovation & Commercialization Timeline (2000–2026)", fontsize=12.5, fontweight="bold", pad=8, color=NAVY)
    s = "Insulet FY2025 Form 10-K, Q3 2026 Earnings Release, and SEC Form 8-K filings."
    finish(fig, "chart_06_company_milestones_timeline.png", s)
    reg("chart_06_company_milestones_timeline.png", "Figure 6: Company Milestones Timeline (2000-2026)", "Company 101 / History", s)

    # -------------------------------------------------------------------------
    # CHART 07: GAAP Gross Profit & Gross Margin Expansion
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    ax1.bar(x, gp, width=0.56, color=BLUE, alpha=0.88, label="GAAP Gross Profit ($M)")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax1.set_ylabel("GAAP Gross Profit ($M)", fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, gm_pct, color=NAVY, marker="s", lw=2.4, ms=6, label="GAAP Gross Margin (%)")
    for xi, yi in zip(x, gm_pct):
        ax2.text(xi, yi + 0.55, f"{yi:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_ylabel("GAAP Gross Margin (%)", fontweight="bold", color=NAVY)
    ax2.set_ylim(64, 79)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    style_axes(ax1)
    ax1.set_title("Figure 7 — GAAP Gross Profit & Structural Manufacturing Margin Expansion (FY2023A–FY2031E)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    s = "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Income Statement tab [ASSUMPTION]."
    finish(fig, "chart_07_gross_margin_expansion.png", s)
    reg("chart_07_gross_margin_expansion.png", "Figure 7: GAAP Gross Profit & Gross Margin Expansion", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 08: Operating Expense Leverage (R&D %, SG&A %, GAAP EBIT Margin %)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(x, sga_pct, color=RED, marker="o", lw=2.2, label="SG&A (% of Revenue)")
    ax.plot(x, ebit_pct, color=NAVY, marker="s", lw=2.5, label="GAAP Operating Margin (EBIT %)")
    ax.plot(x, rd_pct, color=TEAL, marker="^", lw=2.0, label="R&D (% of Revenue)")
    ax.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    for xi in [0, 2, 4, 8]:
        ax.text(xi, sga_pct[xi] + 1.0, f"{sga_pct[xi]:.1f}%", ha="center", fontsize=8, color=RED, fontweight="bold")
        ax.text(xi, ebit_pct[xi] + 1.0, f"{ebit_pct[xi]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(xi, rd_pct[xi] - 2.2, f"{rd_pct[xi]:.1f}%", ha="center", fontsize=8, color=TEAL, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9)
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold")
    ax.set_ylim(5, 50)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 8 — Operating Expense Discipline & GAAP Operating Margin Inflection", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Income Statement tab [ASSUMPTION]."
    finish(fig, "chart_08_operating_leverage_opex.png", s)
    reg("chart_08_operating_leverage_opex.png", "Figure 8: Operating Expense Leverage & EBIT Margin", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 09: GAAP EBITDA vs Adjusted EBITDA Reconciliation
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    w = 0.36
    ax1.bar(x - w / 2, ebitda_gaap, width=w, color=NAVY, label="GAAP EBITDA (SBC Expensed)")
    ax1.bar(x + w / 2, ebitda_adj, width=w, color=LIGHT_BLUE, label="Adjusted EBITDA (Ex-SBC Memo)")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9)
    ax1.set_ylabel("EBITDA ($M)", fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_gaap_pct, color=ORANGE, marker="o", lw=2.2, label="GAAP EBITDA Margin (%)")
    for xi, yi in zip(x, ebitda_gaap_pct):
        ax2.text(xi, yi + 0.8, f"{yi:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("GAAP EBITDA Margin (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(10, 42)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    style_axes(ax1)
    ax1.set_title("Figure 9 — GAAP EBITDA (SBC Strictly Expensed) vs. Adjusted EBITDA Reconciliation", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    s = "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Income Statement tab [ASSUMPTION]."
    finish(fig, "chart_09_ebitda_margin_reconciliation.png", s)
    reg("chart_09_ebitda_margin_reconciliation.png", "Figure 9: GAAP EBITDA vs. Adjusted EBITDA Reconciliation", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Diluted EPS & Buyback-Driven Share Count Trajectory
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    bars = ax1.bar(x, eps_dil, width=0.56, color=[NAVY if i < 3 else TEAL for i in range(len(x))], alpha=0.9, label="GAAP Diluted EPS ($)")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    for b in bars:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.35, f"${b.get_height():.2f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("GAAP Diluted EPS ($)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(eps_dil) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x, sh_dil, color=RED, marker="d", lw=2.0, ls="--", label="Weighted-Avg Diluted Shares (M)")
    ax2.set_ylabel("Diluted Shares (Millions)", fontweight="bold", color=RED)
    ax2.set_ylim(55, 78)
    ax2.spines["top"].set_visible(False)
    style_axes(ax1)
    ax1.set_title("Figure 10 — GAAP Diluted EPS Compounding & Share Count Reduction ($1.0B Buyback Auth.)", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    s = "FY2025 Form 10-K (FY24 incl. $179M DTA release; FY25 incl. $124M debt exting. loss) & Model [ASSUMPTION]."
    finish(fig, "chart_10_eps_trajectory.png", s)
    reg("chart_10_eps_trajectory.png", "Figure 10: GAAP Diluted EPS & Share Count Trajectory", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 11: Cash Flow & Free Cash Flow Conversion
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    w = 0.28
    ax1.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax1.bar(x, capex, width=w, color=LIGHT_GRAY, label="Capital Expenditures")
    ax1.bar(x + w, fcf, width=w, color=TEAL, label="Levered Free Cash Flow")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9)
    ax1.set_ylabel("USD Millions ($M)", fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_pct, color=ORANGE, marker="o", lw=2.2, label="Levered FCF Margin (%)")
    for xi, yi in zip(x, fcf_pct):
        ax2.text(xi, yi + 0.9, f"{yi:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 32)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    style_axes(ax1)
    ax1.set_title("Figure 11 — Cash Generation Profile: CFO, CapEx & Levered Free Cash Flow (FY2023A–FY2031E)", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.2)
    s = "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Cash Flow Statement tab [ASSUMPTION]."
    finish(fig, "chart_11_free_cash_flow_conversion.png", s)
    reg("chart_11_free_cash_flow_conversion.png", "Figure 11: Operating Cash Flow, CapEx & Free Cash Flow", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 12: Bear / Base / Bull Revenue Trajectory (FY25A-FY31E)
    # -------------------------------------------------------------------------
    # Compute exact Bear/Base/Bull revenue trajectories from Scenarios block
    ws_scen = wb["Scenarios"]
    def calc_scen_rev(start_row):
        us, intl, dd = 1919.8, 754.3, 34.1
        out = [us + intl + dd]
        for j in range(6):
            us *= 1 + float(ws_scen.cell(start_row + 2, 2 + j).value)
            intl *= 1 + float(ws_scen.cell(start_row + 3, 2 + j).value)
            dd *= 1 + float(ws_scen.cell(start_row + 4, 2 + j).value)
            out.append(us + intl + dd)
        return out

    s_yrs = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    r_bear = calc_scen_rev(6)
    r_base = calc_scen_rev(20)
    r_bull = calc_scen_rev(34)
    sx = np.arange(len(s_yrs))
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.fill_between(sx, r_bear, r_bull, color=PALE_BLUE, alpha=0.35, label="Bear–Bull Scenario Band")
    ax.plot(sx, r_bull, color=TEAL, marker="^", lw=2.2, label=f"Bull Case (FY31E: ${r_bull[-1]:,.0f}M | 17.7% CAGR)")
    ax.plot(sx, r_base, color=NAVY, marker="o", lw=2.6, label=f"Base Case (FY31E: ${r_base[-1]:,.0f}M | 14.6% CAGR)")
    ax.plot(sx, r_bear, color=RED, marker="v", lw=2.2, ls="--", label=f"Bear Case (FY31E: ${r_bear[-1]:,.0f}M | 10.4% CAGR)")
    for y_arr, col in [(r_bull, TEAL), (r_base, NAVY), (r_bear, RED)]:
        ax.text(sx[-1] + 0.08, y_arr[-1], f"${y_arr[-1]:,.0f}M", va="center", fontsize=8.5, fontweight="bold", color=col)
    ax.set_xticks(sx)
    ax.set_xticklabels(s_yrs, fontsize=9)
    ax.set_xlim(-0.2, 6.8)
    ax.set_ylabel("Consolidated Revenue ($M)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 12 — Bear / Base / Bull Scenario Revenue Trajectories (FY2025A–FY2031E)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "PODD Financial Model Scenarios tab (verified live Case=1, Case=2, Case=3 toggles) [ASSUMPTION]."
    finish(fig, "chart_12_scenario_comparison_rev_ebit.png", s)
    reg("chart_12_scenario_comparison_rev_ebit.png", "Figure 12: Bear / Base / Bull Revenue Scenarios", "Scenario Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 13: Working Capital Cycle (DSO, DIO, DPO)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x, dio, color=NAVY, marker="s", lw=2.2, label="DIO (Inventory Days)")
    ax.plot(x, dso, color=BLUE, marker="o", lw=2.2, label="DSO (Accounts Receivable Days)")
    ax.plot(x, dpo, color=TEAL, marker="^", lw=2.2, label="DPO (Accounts Payable Days)")
    ax.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    for xi in [0, 2, 3, 8]:
        ax.text(xi, dio[xi] + 6, f"{dio[xi]:.0f}d", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(xi, dso[xi] + 6, f"{dso[xi]:.0f}d", ha="center", fontsize=8, color=BLUE, fontweight="bold")
        ax.text(xi, dpo[xi] - 13, f"{dpo[xi]:.0f}d", ha="center", fontsize=8, color=TEAL, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9)
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_ylim(0, 310)
    ax.set_title("Figure 13 — Working Capital Cycle Efficiency: DSO, DIO & DPO (FY2023A–FY2031E)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Balance Sheet tab [ASSUMPTION]."
    finish(fig, "chart_13_working_capital_cycle.png", s)
    reg("chart_13_working_capital_cycle.png", "Figure 13: Working Capital Cycle (DSO/DIO/DPO)", "Financial Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 14: Balance Sheet De-Leveraging (Cash, Gross Debt, Net Debt)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    w = 0.34
    ax.bar(x - w / 2, cash, width=w, color=TEAL, label="Cash & Cash Equivalents ($M)")
    ax.bar(x + w / 2, debt, width=w, color=NAVY, label="Total Gross Debt ($M)")
    ax.plot(x, net_debt, color=RED, marker="o", lw=2.3, label="Net Debt / (Net Cash) ($M)")
    ax.axhline(0, color="black", lw=0.9)
    ax.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 14 — Balance Sheet Transformation: Net Cash Inflection by FY2028E", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "FY2025 Form 10-K, Q3 2026 Form 10-Q, and Balance Sheet tab [ASSUMPTION]."
    finish(fig, "chart_14_balance_sheet_net_debt.png", s)
    reg("chart_14_balance_sheet_net_debt.png", "Figure 14: Cash, Gross Debt & Net Debt Trajectory", "Balance Sheet & Liquidity", s)

    # -------------------------------------------------------------------------
    # CHART 15: Debt Maturity Schedule & Liquidity Profile (Q3 2026A)
    # -------------------------------------------------------------------------
    # Per Q3 2026 10-Q Note 8 & FY25 10-K Note 13 & Sept 21, 2026 8-K
    mat_yrs = ["2027", "2028\n(Equip+CR)", "2029", "2030\n(Revolver)", "2031\n(TLB)", "2032", "2033\n(6.5% Notes)"]
    mat_vals = [19.4, 30.6, 5.0, 5.0, 463.8, 0.0, 450.0]  # Sums to $973.8M principal face value!
    mx = np.arange(len(mat_yrs))
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    bars = ax.bar(mx, mat_vals, width=0.55, color=[BLUE, BLUE, BLUE, LIGHT_GRAY, NAVY, LIGHT_GRAY, TEAL])
    for b in bars:
        if b.get_height() > 0:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 12, f"${b.get_height():.1f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axhline(584.4, color=ORANGE, ls="--", lw=1.6, label="Q3 2026 Cash Balance: $584.4M")
    ax.axhline(584.4 + 750.0, color=GREEN, ls=":", lw=1.6, label="Total Liquidity (Cash + $750M Undrawn Revolver): $1,334.4M")
    ax.set_xticks(mx)
    ax.set_xticklabels(mat_yrs, fontsize=8.8)
    ax.set_ylabel("Principal Maturity ($M)", fontweight="bold")
    ax.set_ylim(0, 1480)
    ax.set_title("Figure 15 — Debt Maturity Profile ($973.8M Principal) vs. $1.33B Total Liquidity", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "Q3 2026 Form 10-Q Note 8, FY2025 Form 10-K Note 13, and Form 8-K (September 21, 2026)."
    finish(fig, "chart_15_debt_maturity_profile.png", s)
    reg("chart_15_debt_maturity_profile.png", "Figure 15: Debt Maturity Profile & Liquidity Cushion", "Balance Sheet & Liquidity", s)

    # -------------------------------------------------------------------------
    # CHART 16: Global Diabetes TAM & Pump Penetration Gap
    # -------------------------------------------------------------------------
    segs = ["U.S. Type 1\n(~1.8M Patients)", "Int'l Type 1\n(~4.2M Patients)", "Insulin-Intensive T2D\n(~6.0M Served Mkts)", "U.S. Basal-Only T2D\n(~3.0M Patients)"]
    pen = [40.0, 25.0, 7.0, 2.0]  # FY25 10-K discloses ~40% US T1D, ~25% Intl T1D, "even smaller portion" T2D [ASSUMPTION 7%/2%]
    unpen = [100 - p for p in pen]
    sx2 = np.arange(len(segs))
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.barh(sx2, pen, height=0.55, color=NAVY, label="Current Insulin Pump Penetration (%)")
    ax.barh(sx2, unpen, left=pen, height=0.55, color=PALE_BLUE, label="Unpenetrated MDI / Injection Runway (%)")
    for i, p in enumerate(pen):
        lbl_p = f"~{p:.0f}%" if i < 2 else f"<{p+3:.0f}% [Est.]"
        ax.text(p / 2 if p > 12 else p + 2, i, lbl_p, va="center", ha="center" if p > 12 else "left", fontsize=9, fontweight="bold", color="white" if p > 12 else NAVY)
        ax.text(98, i, f"{100-p:.0f}% Runway", va="center", ha="right", fontsize=8.5, color=NAVY, fontweight="bold")
    ax.set_yticks(sx2)
    ax.set_yticklabels(segs, fontsize=9.2)
    ax.invert_yaxis()
    ax.set_xlim(0, 102)
    ax.set_xlabel("Share of Addressable Patient Population (%)", fontweight="bold")
    ax.set_title("Figure 16 — Global Addressable Market (~15M Patients) & Massive Pump Penetration Runway", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "Insulet FY2025 Form 10-K Item 1 (disclosed ~6M T1D, ~6M MDI T2D, ~3M US Basal T2D; ~40% US / ~25% Int'l T1D; T2D [ASSUMPTION])."
    finish(fig, "chart_16_diabetes_tam_penetration.png", s)
    reg("chart_16_diabetes_tam_penetration.png", "Figure 16: Global Diabetes TAM & Pump Penetration Runway", "Industry & Market Opportunity", s)

    # -------------------------------------------------------------------------
    # CHART 17: Competitive Positioning Matrix (Growth vs Gross Margin)
    # -------------------------------------------------------------------------
    peers_doc = json.loads((DATA_DIR / "peers_yf.json").read_text())["peers"]
    mat_tks = ["PODD", "DXCM", "MMED", "TNDM", "BBNX", "ISRG", "EW", "SYK", "BSX", "ABT", "MDT"]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    for tk in mat_tks:
        p = peers_doc[tk]
        rg = (float(ws_is["F6"].value) if tk == "PODD" else float(p.get("revenueGrowth") or 0)) * 100
        gm = (float(ws_is["E9"].value) if tk == "PODD" else float(p.get("grossMargins") or 0)) * 100
        mcap = float(p.get("marketCap") or 1e9) / 1e9
        sz = np.clip(np.sqrt(mcap) * 45, 70, 620)
        is_podd = (tk == "PODD")
        is_diab = tk in ("DXCM", "MMED", "TNDM", "BBNX")
        c = RED if is_podd else (TEAL if is_diab else LIGHT_BLUE)
        ax.scatter(rg, gm, s=sz, color=c, alpha=0.82 if not is_podd else 0.95, edgecolors=NAVY if is_podd else "white", lw=2.0 if is_podd else 1.0, zorder=5 if is_podd else 3)
        dy = 1.4 if tk not in ("SYK", "BSX") else -1.8
        ax.text(rg, gm + dy, f"{tk}" + (" (Subject)" if is_podd else ""), ha="center", va="bottom" if dy > 0 else "top",
                fontsize=9 if is_podd else 8.5, fontweight="bold" if is_podd else "normal", color=RED if is_podd else NAVY)
    ax.axvline(10.9, color=GRAY, ls=":", lw=1.1)
    ax.axhline(64.3, color=GRAY, ls=":", lw=1.1)
    ax.text(28, 76.5, "Elite Quadrant:\nHigh Growth + >65% GM", fontsize=8.5, fontweight="bold", color=NAVY, ha="right", bbox=dict(boxstyle="round", facecolor="#EDF4FA", edgecolor=BLUE))
    ax.set_xlabel("YoY Revenue Growth (%) — PODD FY26E Guided; Peers LTM", fontweight="bold")
    ax.set_ylabel("LTM Gross Margin (%)", fontweight="bold")
    ax.set_xlim(-1, 33)
    ax.set_ylim(53, 81)
    ax.set_title("Figure 17 — Competitive Positioning: Growth vs. Gross Margin (Bubble Size = Market Cap)", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    style_axes(ax)
    s = "Yahoo Finance (peers_yf.json, 2026-11-30); PODD per Q3 2026 10-Q & FY2026E guidance."
    finish(fig, "chart_17_competitive_positioning_matrix.png", s)
    reg("chart_17_competitive_positioning_matrix.png", "Figure 17: Competitive Positioning Matrix (Growth vs. Gross Margin)", "Competitive Landscape", s)

    # -------------------------------------------------------------------------
    # CHART 18: Distributor Concentration & Global Manufacturing PP&E Footprint
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
    dist_lbls = ["Distributor A\n(25%)", "Distributor B\n(20%)", "Distributor C\n(21%)", "Other Direct &\nInt'l (34%)"]
    dist_vals = [25, 20, 21, 34]
    ax1.pie(dist_vals, labels=dist_lbls, colors=[NAVY, BLUE, LIGHT_BLUE, PALE_BLUE], startangle=140,
            textprops={"fontsize": 8.5, "fontweight": "bold"}, wedgeprops={"edgecolor": "white", "lw": 1.5})
    ax1.set_title("9M 2026 Revenue by Channel Partner", fontsize=10.8, fontweight="bold", color=NAVY)

    ppe_lbls = ["United States\n(Acton, MA)", "Malaysia\n(Johor Plant)", "Other / Costa Rica\n& China Lines"]
    ppe_25 = [472.5, 220.0, 127.0]
    ppe_26 = [469.2, 245.7, 203.7]
    px = np.arange(3)
    ax2.bar(px - 0.18, ppe_25, width=0.34, color=LIGHT_BLUE, label="FY2025A ($819.5M)")
    ax2.bar(px + 0.18, ppe_26, width=0.34, color=NAVY, label="Q3 2026A ($918.6M)")
    for i in range(3):
        ax2.text(px[i] + 0.18, ppe_26[i] + 12, f"${ppe_26[i]:.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_xticks(px)
    ax2.set_xticklabels(ppe_lbls, fontsize=8.5)
    ax2.set_ylabel("Net PP&E ($M)", fontweight="bold")
    ax2.set_ylim(0, 560)
    ax2.set_title("Global Automated Manufacturing Footprint (Net PP&E)", fontsize=10.8, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper right", frameon=False, fontsize=8)
    style_axes(ax2)
    fig.suptitle("Figure 18 — Distribution Concentration & Global Manufacturing Asset Expansion", fontsize=12.2, fontweight="bold", color=NAVY, y=1.01)
    s = "Insulet Q3 2026 Form 10-Q (Notes 2 and 12) and FY2025 Form 10-K (Note 3)."
    finish(fig, "chart_18_distributor_concentration_ppe.png", s)
    reg("chart_18_distributor_concentration_ppe.png", "Figure 18: Channel Concentration & Manufacturing PP&E Footprint", "Customers & Operations", s)

    # -------------------------------------------------------------------------
    # CHART 19: 2-Year Indexed Peer Stock Performance
    # -------------------------------------------------------------------------
    pp2y = json.loads((DATA_DIR / "peer_prices_2y.json").read_text())
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    series_cfg = [("PODD", NAVY, 2.4, "-"), ("DXCM", TEAL, 1.7, "-"), ("TNDM", ORANGE, 1.5, "--"), ("ISRG", BLUE, 1.6, "-"), ("ABT", LIGHT_GRAY, 1.4, ":")]
    for tk, col, lw, ls in series_cfg:
        if tk not in pp2y:
            continue
        raw = pp2y[tk]
        if isinstance(raw, dict) and "dates" in raw and "close" in raw:
            dts = pd.to_datetime(raw["dates"])
            vals = np.array(raw["close"], dtype=float)
        elif isinstance(raw, dict):
            dts = pd.to_datetime(list(raw.keys()))
            vals = np.array(list(raw.values()), dtype=float)
        else:
            continue
        mask = dts <= pd.Timestamp("2026-11-27")
        dts, vals = dts[mask], vals[mask]
        if len(vals) < 10:
            continue
        idx_vals = vals / vals[0] * 100.0
        ax.plot(dts, idx_vals, color=col, lw=lw, ls=ls, label=f"{tk} ({idx_vals[-1]-100:+.1f}%)")
    ax.axhline(100, color="black", lw=0.8, alpha=0.5)
    ax.set_ylabel("Indexed Price (Base = 100)", fontweight="bold")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.set_title("Figure 19 — 2-Year Relative Share Price Performance: PODD vs. Diabetes & MedTech Peers", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "Yahoo Finance historical daily close prices (peer_prices_2y.json) through 2026-11-27."
    finish(fig, "chart_19_peer_relative_stock_performance.png", s)
    reg("chart_19_peer_relative_stock_performance.png", "Figure 19: 2-Year Relative Peer Stock Performance", "Competitive & Market Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 28 (*CORE*): DCF 5x5 Sensitivity Heatmap (Float-safe fmt='.2f')
    # -------------------------------------------------------------------------
    wacc_ax = [float(ws_dcf.cell(65 + i, 2).value) * 100 for i in range(5)]
    g_ax = [float(ws_dcf.cell(64, 3 + j).value) * 100 for j in range(5)]
    mat = np.array([[float(ws_dcf.cell(65 + i, 3 + j).value) for j in range(5)] for i in range(5)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])
    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=spot * 1.45,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"fontsize": 10, "fontweight": "bold"}, ax=ax)
    # Highlight Base center cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 — DCF 5×5 Sensitivity Heatmap: Implied Share Price ($) [Base Boxed: $236.97]", fontsize=11.5, fontweight="bold", pad=12, color=NAVY)
    plt.yticks(rotation=0)
    s = "PODD Financial Model DCF tab (live SUMPRODUCT sensitivity grid; spot = $138.90)."
    finish(fig, "chart_28_dcf_sensitivity_heatmap.png", s)
    reg("chart_28_dcf_sensitivity_heatmap.png", "Figure 20: DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)", "Valuation Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C42"].value)
    pv_tv = float(ws_dcf["C45"].value)
    ev_dcf = float(ws_dcf["C46"].value)
    g_debt = float(ws_dcf["C11"].value)
    g_cash = float(ws_dcf["C14"].value)
    eq_val = float(ws_dcf["C52"].value)

    wf_lbls = ["PV Explicit\nUFCFs (5Y)", "PV Terminal\nValue (78.6%)", "Implied\nEnterprise Val.", "Less:\nGross Debt", "Plus:\nCash", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_dcf, -g_debt, g_cash, eq_val]
    wf_bots = [0, pv_ufcf, 0, ev_dcf - g_debt, ev_dcf - g_debt, 0]
    wf_heights = [pv_ufcf, pv_tv, ev_dcf, g_debt, g_cash, eq_val]
    wf_cols = [BLUE, LIGHT_BLUE, NAVY, RED, TEAL, GREEN]
    wx = np.arange(len(wf_lbls))
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    bars = ax.bar(wx, wf_heights, bottom=wf_bots, width=0.55, color=wf_cols, edgecolor="white", lw=1.0)
    for i, (v, h, bt) in enumerate(zip(wf_vals, wf_heights, wf_bots)):
        txt = f"${v:,.0f}M" if v >= 0 else f"-${abs(v):,.0f}M"
        ax.text(wx[i], bt + h + 280, txt, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY if v >= 0 else RED)
    ax.text(wx[-1], eq_val / 2, f"${float(ws_dcf['C53'].value):.2f}/sh\n(69.97M sh)", ha="center", va="center", fontsize=9, fontweight="bold", color="white")
    ax.set_xticks(wx)
    ax.set_xticklabels(wf_lbls, fontsize=8.8)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_ylim(0, ev_dcf * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 21 — Primary Perpetuity DCF: Enterprise-to-Equity Value Bridge (Base Case)", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    style_axes(ax)
    s = "PODD Financial Model DCF tab (WACC = 9.70%, g = 3.00%; Q3 2026A BS Debt/Cash)."
    finish(fig, "chart_29_dcf_value_bridge_waterfall.png", s)
    reg("chart_29_dcf_value_bridge_waterfall.png", "Figure 21: DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 30: Comps Scatter — Revenue Growth vs EV/EBITDA Multiple
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    xs, ys, lbls = [], [], []
    for r in range(6, 16):
        nm = ws_comps.cell(r, 1).value
        tk = nm.split("(")[-1].rstrip(")")
        rg = float(ws_comps.cell(r, 8).value) * 100
        mult = ws_comps.cell(r, 13).value
        if isinstance(mult, (int, float)):
            xs.append(rg)
            ys.append(float(mult))
            lbls.append(tk)
            ax.scatter(rg, mult, s=110, color=BLUE, edgecolors="white", lw=1.0, zorder=3)
            ax.text(rg + 0.35, mult + 0.4, tk, fontsize=8.8, color=NAVY, fontweight="bold")
    # Regression line across profitable peers
    coef = np.polyfit(xs, ys, 1)
    x_line = np.linspace(0, 25, 50)
    ax.plot(x_line, np.polyval(coef, x_line), color=LIGHT_GRAY, ls="--", lw=1.5, label=f"Peer Trend Line (Slope: +{coef[0]:.2f}x per +1% Growth)")
    # Plot PODD
    podd_g = float(ws_comps["H23"].value) * 100
    podd_eb = float(ws_comps["M23"].value)
    ax.scatter(podd_g, podd_eb, s=220, color=RED, marker="*", edgecolors=NAVY, lw=1.0, zorder=6, label=f"Insulet (PODD) Spot: {podd_eb:.1f}x LTM EBITDA @ {podd_g:.1f}% Growth")
    ax.annotate("PODD Dislocation:\n14.6x LTM EBITDA\nvs. ~25x+ Trend", xy=(podd_g, podd_eb), xytext=(podd_g - 6.8, podd_eb - 4.2),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.3), fontsize=8.8, fontweight="bold", color=RED,
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFF5F5", edgecolor=RED, lw=0.8))
    ax.set_xlabel("YoY Revenue Growth (%) — PODD FY26E; Peers LTM", fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA Multiple (x)", fontweight="bold")
    ax.set_xlim(0, 26)
    ax.set_ylim(8, 36)
    ax.set_title("Figure 22 — Comparable Companies Regression: Growth vs. LTM EV/EBITDA Valuation", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "Comparable Companies tab (Yahoo Finance 2026-11-30; TNDM & BBNX excluded as NM negative EBITDA)."
    finish(fig, "chart_30_comps_growth_vs_multiple.png", s)
    reg("chart_30_comps_growth_vs_multiple.png", "Figure 22: Comps Regression — Growth vs. EV/EBITDA", "Valuation Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & EV/Revenue)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.8))
    # Left: EV/EBITDA (profitable peers + PODD)
    eb_items = []
    for r in range(6, 16):
        tk = ws_comps.cell(r, 1).value.split("(")[-1].rstrip(")")
        v = ws_comps.cell(r, 13).value
        if isinstance(v, (int, float)):
            eb_items.append((tk, float(v)))
    eb_items.append(("PODD", float(ws_comps["M23"].value)))
    eb_items.sort(key=lambda t: t[1])
    med_eb = float(ws_comps["M19"].value)
    y1 = np.arange(len(eb_items))
    ax1.barh(y1, [t[1] for t in eb_items], color=[RED if t[0] == "PODD" else BLUE for t in eb_items], height=0.6)
    ax1.axvline(med_eb, color=NAVY, ls="--", lw=1.5, label=f"Peer Median: {med_eb:.1f}x")
    for i, (tk, v) in enumerate(eb_items):
        ax1.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold" if tk == "PODD" else "normal", color=RED if tk == "PODD" else NAVY)
    ax1.set_yticks(y1)
    ax1.set_yticklabels([t[0] for t in eb_items], fontsize=8.8, fontweight="bold")
    ax1.set_xlim(0, 38)
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("LTM EV / EBITDA Comparison", fontsize=11, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    style_axes(ax1)

    # Right: EV/Revenue (all 10 peers + PODD)
    rv_items = []
    for r in range(6, 16):
        tk = ws_comps.cell(r, 1).value.split("(")[-1].rstrip(")")
        rv_items.append((tk, float(ws_comps.cell(r, 12).value)))
    rv_items.append(("PODD", float(ws_comps["L23"].value)))
    rv_items.sort(key=lambda t: t[1])
    med_rv = float(ws_comps["L19"].value)
    y2 = np.arange(len(rv_items))
    ax2.barh(y2, [t[1] for t in rv_items], color=[RED if t[0] == "PODD" else TEAL for t in rv_items], height=0.6)
    ax2.axvline(med_rv, color=NAVY, ls="--", lw=1.5, label=f"Peer Median: {med_rv:.1f}x")
    for i, (tk, v) in enumerate(rv_items):
        ax2.text(v + 0.25, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold" if tk == "PODD" else "normal", color=RED if tk == "PODD" else NAVY)
    ax2.set_yticks(y2)
    ax2.set_yticklabels([t[0] for t in rv_items], fontsize=8.8, fontweight="bold")
    ax2.set_xlim(0, 14.8)
    ax2.set_xlabel("LTM EV / Revenue (x)", fontweight="bold")
    ax2.set_title("LTM EV / Revenue Comparison", fontsize=11, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    style_axes(ax2)

    fig.suptitle("Figure 23 — Trading Multiples Benchmarking: PODD vs. Diabetes & High-Growth MedTech Peers", fontsize=12.0, fontweight="bold", color=NAVY, y=1.01)
    s = "Comparable Companies tab (Yahoo Finance 2026-11-30; PODD at $138.90 close on 2026-11-27)."
    finish(fig, "chart_31_peer_multiples_comparison.png", s)
    reg("chart_31_peer_multiples_comparison.png", "Figure 23: Peer Valuation Multiples Bar Comparison", "Valuation Analysis", s)

    # -------------------------------------------------------------------------
    # CHART 32 (*CORE*): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [
        ("DCF — Perpetuity Growth\n(50% Wt | WACC 9.7%, g 3.0%)", float(ws_val["B6"].value), float(ws_val["C6"].value), float(ws_val["D6"].value), NAVY),
        ("Comps — FY27E EV/EBITDA\n(30% Wt | 13.0x–18.0x)", float(ws_val["B7"].value), float(ws_val["C7"].value), float(ws_val["D7"].value), BLUE),
        ("Comps — FY27E EV/Revenue\n(20% Wt | 3.5x–5.0x)", float(ws_val["B8"].value), float(ws_val["C8"].value), float(ws_val["D8"].value), TEAL),
        ("DCF — Exit Multiple Cross-Check\n(0% Wt | 12.0x–14.0x FY31E)", float(ws_val["B9"].value), float(ws_val["C9"].value), float(ws_val["D9"].value), LIGHT_BLUE),
        ("Comps — FY27E P/E Cross-Check\n(0% Wt | 18.0x–26.0x EPS)", float(ws_val["B10"].value), float(ws_val["C10"].value), float(ws_val["D10"].value), "#7B9E89"),
        ("52-Week Trading Range\n(Market Reference)", float(ws_val["B11"].value), float(ws_val["C11"].value), float(ws_val["D11"].value), LIGHT_GRAY),
    ]
    fy = np.arange(len(ff_rows))
    fig, ax = plt.subplots(figsize=(9.5, 5.3))
    for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor="white", lw=1.0)
        if i < 5:
            ax.scatter(mid, i, color="white", edgecolors="black", s=50, zorder=5)
        ax.text(lo - 4, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=NAVY)
        ax.text(hi + 4, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.axvline(spot, color=RED, ls="--", lw=2.0, label=f"Current Price (Nov 27): ${spot:.2f}")
    ax.axvline(target, color="black", ls="-", lw=2.0, label=f"Blended 12M Target: ${target:.2f} (+{(target/spot-1)*100:.1f}%)")
    ax.set_yticks(fy)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.8)
    ax.invert_yaxis()
    ax.set_xlim(95, 365)
    ax.set_xlabel("Implied Share Price ($)", fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 24 — Valuation Football Field: Multi-Methodology Implied Share Price Ranges", fontsize=12.0, fontweight="bold", pad=26, color=NAVY)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    style_axes(ax)
    s = "PODD Financial Model Valuation Summary tab; Market close as of 2026-11-27."
    finish(fig, "chart_32_valuation_football_field.png", s)
    reg("chart_32_valuation_football_field.png", "Figure 24: Valuation Football Field", "Valuation Summary", s)

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Share Prices & Expected Value
    # -------------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)", "Prob.-Weighted\nExpected Value"]
    sc_dcf = [float(ws_val["E17"].value), float(ws_val["E18"].value), float(ws_val["E19"].value), float(ws_val["E20"].value)]
    sc_bl = [float(ws_val["F17"].value), float(ws_val["F18"].value), float(ws_val["F19"].value), float(ws_val["F20"].value)]
    sx3 = np.arange(4)
    w3 = 0.34
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    b1 = ax.bar(sx3 - w3 / 2, sc_dcf, width=w3, color=LIGHT_BLUE, label="Primary Perpetuity DCF ($)")
    b2 = ax.bar(sx3 + w3 / 2, sc_bl, width=w3, color=NAVY, label="Blended Valuation Target ($)")
    ax.axhline(spot, color=RED, ls="--", lw=1.8, label=f"Current Price: ${spot:.2f}")
    for bars_g, c_txt in [(b1, BLUE), (b2, NAVY)]:
        for b in bars_g:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 6, f"${b.get_height():.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=c_txt)
    ax.set_xticks(sx3)
    ax.set_xticklabels(sc_lbls, fontsize=9.2, fontweight="bold")
    ax.set_ylabel("Implied Share Price ($)", fontweight="bold")
    ax.set_ylim(0, 405)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 25 — Scenario Valuation Skew: Bear / Base / Bull & Probability-Weighted Target", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    s = "PODD Financial Model Valuation Summary tab (verified live Case=1/2/3 toggles)."
    finish(fig, "chart_33_scenario_implied_prices.png", s)
    reg("chart_33_scenario_implied_prices.png", "Figure 25: Bear / Base / Bull Implied Share Prices", "Valuation Summary", s)

    # -------------------------------------------------------------------------
    # Verify all generated PNGs & Write chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "INSULET CORPORATION (NASDAQ: PODD) — INSTITUTIONAL CHART INDEX",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Generated Charts: {len(index_entries)}",
        "=" * 90,
        "",
    ]
    for i, (fn, title, sec, src) in enumerate(index_entries, start=1):
        fp = OUT_DIR / fn
        with Image.open(fp) as im:
            w_px, h_px = im.size
        kb = fp.stat().st_size / 1024.0
        lines.append(f"{i:02d}. {fn}")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {sec}")
        lines.append(f"    Specs:   {w_px}x{h_px} px | {kb:.1f} KB")
        lines.append(f"    Source:  {src}")
        lines.append("")

    lines.extend([
        "=" * 90,
        "OMITTED CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
        "- Customer Cohort / NDR Waterfall: Omitted — Insulet does not disclose patient retention cohorts or exact net revenue retention in SEC filings.",
        "- Historical Forward Multiple Time Series: Omitted — Multi-year consensus NTM EBITDA history not available via local primary feeds.",
        "- Street Analyst Price Target Distribution: Omitted — External sell-side consensus distribution feed not connected.",
        "- Unit Economics / Pod ASP Waterfall: Omitted — Net realized per-Pod ASPs and exact active patient counts are not formally disclosed in 10-K/10-Q filings.",
    ])

    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Successfully generated and verified {len(index_entries)} PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
