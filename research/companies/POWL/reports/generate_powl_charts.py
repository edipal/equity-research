#!/usr/bin/env python3
"""
Task 4: Institutional 300 DPI Chart Suite Generator for Powell Industries, Inc. (NASDAQ: POWL)
Generates 22 institutional charts strictly sourced from POWL_Financial_Model_2026-11-30.xlsx,
model_snapshot.json, SEC Form 10-K filings, and live yfinance market data (as of 2026-11-30).
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/POWL/data"
MODEL_XLSX = REPO_ROOT / "research/companies/POWL/models/POWL_Financial_Model_2026-11-30.xlsx"
CHART_DIR = REPO_ROOT / "research/companies/POWL/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2A9D8F"
GOLD = "#D99B26"
CORAL = "#C0504D"
SLATE = "#6C757D"
DARK_GREY = "#333333"
LIGHT_GREY = "#E8ECEF"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.facecolor": "white",
})


def load_data():
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    peers_raw = json.loads((DATA_DIR / "market_peers_raw.json").read_text())
    powl_px = pd.read_csv(DATA_DIR / "powl_price_history.csv", parse_dates=["Date"])
    sp_px = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"])
    xli_px = pd.read_csv(DATA_DIR / "xli_price_history.csv", parse_dates=["Date"])
    for df in (powl_px, sp_px, xli_px):
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_localize(None)
    return wb, snap, peers_raw, powl_px, sp_px, xli_px


def add_footer(fig, text: str):
    fig.text(0.01, -0.02, text, fontsize=7.5, color="#555555", style="italic")


def save_fig(fig, fname: str):
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18)
    plt.close(fig)
    return out


def main():
    wb, snap, peers_raw, powl_px, sp_px, xli_px = load_data()
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    years = [ws_is.cell(4, c).value for c in range(3, 13)]
    short_yrs = [y.replace("FY20", "FY") for y in years]
    x = np.arange(len(years))

    def row_vals(ws, r, c1=3, c2=12):
        return [float(ws.cell(r, c).value or 0.0) for c in range(c1, c2 + 1)]

    rev = row_vals(ws_is, 6)
    rev_gr = [None] + [float(ws_is.cell(7, c).value) * 100 for c in range(4, 13)]
    gp = row_vals(ws_is, 9)
    gm = [v * 100 for v in row_vals(ws_is, 10)]
    sga = row_vals(ws_is, 12)
    rd = row_vals(ws_is, 13)
    ebit = row_vals(ws_is, 16)
    ebit_m = [v * 100 for v in row_vals(ws_is, 17)]
    ni = row_vals(ws_is, 24)
    eps = row_vals(ws_is, 30)
    ebitda = row_vals(ws_is, 35)
    ebitda_m = [v * 100 for v in row_vals(ws_is, 36)]

    cfo = row_vals(ws_cf, 15)
    capex = [-v for v in row_vals(ws_cf, 19)]
    lfcf = row_vals(ws_cf, 35)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 36)]

    cash_sti = row_vals(ws_bs, 46)
    cont_liab = row_vals(ws_bs, 24)
    cont_asset = row_vals(ws_bs, 9)
    tot_assets = row_vals(ws_bs, 21)
    equity = row_vals(ws_bs, 40)
    ar = row_vals(ws_bs, 8)
    inv = row_vals(ws_bs, 10)
    ap = row_vals(ws_bs, 23)
    cogs = row_vals(ws_is, 8)

    # Segments & Geographies
    seg_names = ["Oil & Gas", "Electric Utility", "Comm. & Industrial (Data Centers)", "Petrochemical", "Light Rail", "All Others"]
    seg_data = [row_vals(ws_rev, 6 + i) for i in range(6)]
    geo_names = ["United States", "Canada", "Middle East & Africa", "Europe (UK)", "Asia/Pacific", "Latin America"]
    geo_data = [row_vals(ws_rev, 31 + i) for i in range(6)]

    bookings = row_vals(ws_rev, 49)
    backlog = row_vals(ws_rev, 52)
    b2b = row_vals(ws_rev, 53)

    index_entries = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance vs S&P 500 & XLI (2-Year Split-Adjusted)
    # -------------------------------------------------------------------------
    cutoff = pd.Timestamp("2024-11-30")
    p2 = powl_px[powl_px["Date"] >= cutoff].copy()
    s2 = sp_px[sp_px["Date"] >= cutoff].copy()
    x2 = xli_px[xli_px["Date"] >= cutoff].copy()
    m = p2[["Date", "Close"]].rename(columns={"Close": "POWL"}).merge(
        s2[["Date", "Close"]].rename(columns={"Close": "SP500"}), on="Date"
    ).merge(x2[["Date", "Close"]].rename(columns={"Close": "XLI"}), on="Date")
    m["SP_scaled"] = m["SP500"] / m["SP500"].iloc[0] * m["POWL"].iloc[0]
    m["XLI_scaled"] = m["XLI"] / m["XLI"].iloc[0] * m["POWL"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    ax.plot(m["Date"], m["POWL"], color=NAVY, lw=2.2, label="POWL (Split-Adj. Close)")
    ax.plot(m["Date"], m["XLI_scaled"], color=TEAL, lw=1.4, ls="--", label="XLI Industrials (Rebased)")
    ax.plot(m["Date"], m["SP_scaled"], color=SLATE, lw=1.3, ls=":", label="S&P 500 (Rebased)")
    ax.axhline(162.00, color=CORAL, lw=1.4, ls="-.", label="12M Target Price ($162.00 | HOLD)")
    # Peak callout
    pk_idx = m["POWL"].idxmax()
    ax.annotate(f"52W Peak: ${m.loc[pk_idx, 'POWL']:.2f}",
                xy=(m.loc[pk_idx, "Date"], m.loc[pk_idx, "POWL"]),
                xytext=(m.loc[pk_idx, "Date"] - pd.Timedelta(days=130), m.loc[pk_idx, "POWL"] - 18),
                arrowprops=dict(arrowstyle="->", color=DARK_GREY, lw=1.0),
                fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.scatter([m["Date"].iloc[-1]], [m["POWL"].iloc[-1]], color=NAVY, s=45, zorder=5)
    ax.annotate(f"Spot: $164.56\n(Nov 30, 2026)",
                xy=(m["Date"].iloc[-1], m["POWL"].iloc[-1]),
                xytext=(m["Date"].iloc[-1] - pd.Timedelta(days=115), 115),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
                fontsize=8.5, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.25", fc=PALE_BLUE, ec=NAVY, lw=0.7))
    ax.set_title("Powell Industries (NASDAQ: POWL) — 2-Year Price Performance vs. Benchmarks (3-for-1 Split-Adjusted)",
                 fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.set_ylabel("Share Price (USD, Rebased)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
    add_footer(fig, "Source: Yahoo Finance (yfinance) daily adjusted closes through Nov 30, 2026; 3-for-1 stock split effective Apr 6, 2026.")
    save_fig(fig, "chart_01_stock_price_performance.png")
    index_entries.append(("chart_01_stock_price_performance.png", "Figure 1: POWL 2-Year Split-Adjusted Stock Price vs. S&P 500 & XLI with $162.00 Target"))

    # -------------------------------------------------------------------------
    # CHART 02: Revenue Trajectory & YoY Growth (FY2022A-FY2031E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    colors_bar = [NAVY] * 5 + [LT_BLUE] * 5
    bars = ax1.bar(x, rev, color=colors_bar, width=0.58, edgecolor="white", zorder=3)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax1.text(4.58, max(rev) * 0.94, "Projections [ASSUMPTION] →", fontsize=8, color=SLATE, fontweight="bold")
    for b, v in zip(bars, rev):
        ax1.text(b.get_x() + b.get_width() / 2, v + 45, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_GREY)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_gr[1:], color=CORAL, marker="o", lw=2.0, markersize=5, label="YoY Revenue Growth (%)", zorder=4)
    for xi, g in zip(x[1:], rev_gr[1:]):
        ax2.text(xi, g + 2.5, f"{g:.1f}%", ha="center", va="bottom", fontsize=7.5, color=CORAL, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=8.5)
    ax1.set_ylabel("Total Revenue ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax1.set_ylim(0, 3200); ax2.set_ylim(-5, 62)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E Base Case)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    add_footer(fig, "Source: POWL FY2024 & FY2026 Form 10-K (FY22A–FY26A); POWL Financial Model Base Case [ASSUMPTION] (FY27E–FY31E).")
    save_fig(fig, "chart_02_revenue_trajectory_growth.png")
    index_entries.append(("chart_02_revenue_trajectory_growth.png", "Consolidated Revenue ($M) & YoY Growth % (FY2022A–FY2031E Base Case)"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by End Market Sector (Stacked Area)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    pal_seg = [NAVY, TEAL, GOLD, BLUE, SLATE, "#A5B8D0"]
    ax.stackplot(x, seg_data, labels=seg_names, colors=pal_seg, alpha=0.92, edgecolor="white", linewidth=0.5)
    ax.axvline(4, color=DARK_GREY, ls="--", lw=1.2)
    ax.text(4.1, 2550, "Forecast [ASSUMPTION] →", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=8.5)
    ax.set_ylabel("Revenue ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 2950)
    ax.set_title("Revenue by End Market Sector (FY2022A–FY2031E) — Data Center & Utility Transformation", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=2, fontsize=8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL FY2024 & FY2026 Form 10-K (Note E); POWL Financial Model Base Case [ASSUMPTION] (FY27E–FY31E).")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "[CORE] Revenue by End Market Sector — Stacked Area (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    pal_geo = [NAVY, BLUE, TEAL, GOLD, LT_BLUE, SLATE]
    bottom = np.zeros(len(years))
    for i, (gn, gd) in enumerate(zip(geo_names, geo_data)):
        ax.bar(x, gd, bottom=bottom, label=gn, color=pal_geo[i], width=0.60, edgecolor="white", linewidth=0.4)
        bottom += np.array(gd)
    ax.axvline(4.5, color=DARK_GREY, ls="--", lw=1.1)
    for xi, tot in zip(x, bottom):
        us_pct = geo_data[0][xi] / tot * 100
        ax.text(xi, tot + 45, f"${tot:,.0f}\n({us_pct:.0f}% US)", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=8.5)
    ax.set_ylabel("Revenue ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 3150)
    ax.set_title("Revenue by Geographic Destination (FY2022A–FY2031E) — ~82%–84% U.S. Core Footprint", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=3, fontsize=8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL FY2024 & FY2026 Form 10-K (Note E); POWL Financial Model Base Case [ASSUMPTION] (FY27E–FY31E).")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "[CORE] Revenue by Geography — Stacked Bar (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 05: End-Market Mix Structural Shift (FY22A vs FY26A vs FY26 Backlog vs FY31E)
    # -------------------------------------------------------------------------
    cats = ["FY2022A\nRevenue", "FY2026A\nRevenue", "FY2026A\n$2.7B Backlog", "FY2031E\nRevenue (Base)"]
    mix_og = [seg_data[0][0]/rev[0]*100, seg_data[0][4]/rev[4]*100, 32.0, seg_data[0][9]/rev[9]*100]
    mix_eu = [seg_data[1][0]/rev[0]*100, seg_data[1][4]/rev[4]*100, 23.0, seg_data[1][9]/rev[9]*100]
    mix_ci = [seg_data[2][0]/rev[0]*100, seg_data[2][4]/rev[4]*100, 35.0, seg_data[2][9]/rev[9]*100]
    mix_ot = [100 - (mix_og[k] + mix_eu[k] + mix_ci[k]) for k in range(4)]

    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    cx = np.arange(4)
    b0 = np.zeros(4)
    for vals, lbl, col in [
        (mix_ci, "Commercial & Other Industrial (Data Centers)", GOLD),
        (mix_eu, "Electric Utility", TEAL),
        (mix_og, "Oil & Gas (excl. Petrochem)", NAVY),
        (mix_ot, "Petrochemical, Light Rail & All Others", SLATE),
    ]:
        ax.bar(cx, vals, bottom=b0, width=0.52, label=lbl, color=col, edgecolor="white")
        for i, v in enumerate(vals):
            if v >= 9:
                ax.text(cx[i], b0[i] + v/2, f"{v:.1f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        b0 += np.array(vals)
    ax.set_xticks(cx); ax.set_xticklabels(cats, fontsize=9, fontweight="bold")
    ax.set_ylabel("Share of Total (%)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 112)
    ax.set_title("Structural Diversification: Secular Electrification (C&I + Utility) Reaches 58% of Backlog", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, fontsize=8, frameon=False)
    add_footer(fig, "Source: POWL FY2024 & FY2026 Form 10-K (Note E & Item 7 Backlog); FY2031E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_05_end_market_mix_shift.png")
    index_entries.append(("chart_05_end_market_mix_shift.png", "End-Market Revenue & Backlog Structural Mix Shift (FY22A -> FY26A -> Backlog -> FY31E)"))

    # -------------------------------------------------------------------------
    # CHART 06: Bookings, Ending Backlog & Book-to-Bill Ratio
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.4, 4.4))
    w = 0.36
    ax1.bar(x - w/2, bookings, width=w, color=BLUE, label="Net New Orders (Bookings, $M)", zorder=3)
    ax1.bar(x + w/2, backlog, width=w, color=NAVY, label="Ending Backlog (RPO, $M)", zorder=3)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for xi, bk in zip(x, backlog):
        ax1.text(xi + w/2, bk + 55, f"${bk/1000:.2f}B", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, b2b, color=GOLD, marker="s", lw=2.2, markersize=5.5, label="Book-to-Bill Ratio (x)", zorder=4)
    ax2.axhline(1.0, color=CORAL, ls=":", lw=1.1, label="1.0x Parity")
    for xi, b in zip(x, b2b):
        ax2.text(xi, b + 0.08, f"{b:.2f}x", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color="#9A6B00")
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=8.5)
    ax1.set_ylabel("Bookings & Ending Backlog ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Book-to-Bill Ratio (x)", fontsize=9.5, fontweight="bold", color="#9A6B00")
    ax1.set_ylim(0, 4100); ax2.set_ylim(0.5, 2.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.1fx"))
    ax2.grid(False)
    ax1.set_title("Record Commercial Inflection: $2.6B FY26 Bookings (2.07x B2B) Lifts Backlog to $2.7B", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=7.8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL FY2023–FY2026 Form 10-K Item 7 & Note E; FY2027E–FY2031E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_06_bookings_backlog_book_to_bill.png")
    index_entries.append(("chart_06_bookings_backlog_book_to_bill.png", "Bookings, Ending Backlog ($M) & Book-to-Bill Ratio (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 07: Quarterly Revenue & Gross Margin Momentum (Q1 FY25 - Q4 FY26)
    # -------------------------------------------------------------------------
    q_lbls = ["Q1\nFY25", "Q2\nFY25", "Q3\nFY25", "Q4\nFY25", "Q1\nFY26", "Q2\nFY26", "Q3\nFY26", "Q4\nFY26"]
    q_rev = [241.4, 278.6, 286.3, 298.0, 251.2, 296.6, 311.7, 396.7]
    q_gp  = [ 59.5,  83.4,  87.9,  93.5,  71.4,  87.9,  95.3, 138.3]
    q_gm  = [g / r * 100 for g, r in zip(q_gp, q_rev)]
    qx = np.arange(len(q_lbls))

    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    bars = ax1.bar(qx, q_rev, color=[LT_BLUE]*4 + [NAVY]*4, width=0.56, zorder=3)
    for b, r in zip(bars, q_rev):
        ax1.text(b.get_x() + b.get_width()/2, r + 8, f"${r:.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax2 = ax1.twinx()
    ax2.plot(qx, q_gm, color=TEAL, marker="o", lw=2.3, markersize=6, label="Quarterly Gross Margin (%)")
    for xi, m_val in zip(qx, q_gm):
        ax2.text(xi, m_val + 0.7, f"{m_val:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=TEAL)
    ax1.set_xticks(qx); ax1.set_xticklabels(q_lbls, fontsize=8.5, fontweight="bold")
    ax1.set_ylabel("Quarterly Revenue ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Gross Margin (%)", fontsize=9.5, fontweight="bold", color=TEAL)
    ax1.set_ylim(0, 470); ax2.set_ylim(20, 39)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Quarterly Momentum (FY2025–FY2026): Q4 FY26 Exit Run-Rate Hits $397M Rev / 34.9% GM", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    add_footer(fig, "Source: POWL FY2026 Form 10-K Note O (Quarterly Information, filed Nov 17, 2026). Q1 reflects seasonal holiday cadence.")
    save_fig(fig, "chart_07_quarterly_revenue_gm_momentum.png")
    index_entries.append(("chart_07_quarterly_revenue_gm_momentum.png", "Quarterly Revenue ($M) & Gross Margin % Momentum (Q1 FY2025–Q4 FY2026)"))

    # -------------------------------------------------------------------------
    # CHART 08: Gross Margin Expansion & Bear/Base/Bull Normalization
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    ax.plot(x[:5], snap["base"]["gms"][:5], color=NAVY, marker="o", lw=2.6, markersize=6, label="Historical Actuals (FY22A–FY26A)")
    ax.plot(x[4:], snap["bull"]["gms"][4:], color=TEAL, marker="^", lw=2.0, ls="--", label="Bull Case (31.0% Terminal GM)")
    ax.plot(x[4:], snap["base"]["gms"][4:], color=BLUE, marker="o", lw=2.4, label="Base Case (28.8% Terminal GM)")
    ax.plot(x[4:], snap["bear"]["gms"][4:], color=CORAL, marker="v", lw=2.0, ls=":", label="Bear Case (24.0% Cyclical Reversion)")
    ax.fill_between(x[4:], snap["bear"]["gms"][4:], snap["bull"]["gms"][4:], color=PALE_BLUE, alpha=0.25)
    ax.axvline(4, color=SLATE, ls="--", lw=1.0)
    for xi, v in zip(x[:5], snap["base"]["gms"][:5]):
        ax.text(xi, v + 0.8, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(9.08, snap["bull"]["gms"][-1], f"{snap['bull']['gms'][-1]:.1f}%", va="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax.text(9.08, snap["base"]["gms"][-1], f"{snap['base']['gms'][-1]:.1f}%", va="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax.text(9.08, snap["bear"]["gms"][-1], f"{snap['bear']['gms'][-1]:.1f}%", va="center", fontsize=8.5, fontweight="bold", color=CORAL)
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=8.5)
    ax.set_xlim(-0.4, 9.8); ax.set_ylim(13, 36.5)
    ax.set_ylabel("Gross Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Gross Margin Arc: +1,532 bps Expansion (FY22–FY26) & Scenario Normalization Stress Test", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL FY2024 & FY2026 Form 10-K; Bear/Base/Bull Projections from POWL Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_08_gross_margin_normalization.png")
    index_entries.append(("chart_08_gross_margin_normalization.png", "Gross Margin Expansion & Bear/Base/Bull Normalization (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 09: GAAP EBIT, GAAP EBITDA & Margin Trajectory
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    w = 0.36
    ax1.bar(x - w/2, ebit, width=w, color=LT_BLUE, label="GAAP EBIT ($M)", zorder=3)
    ax1.bar(x + w/2, ebitda, width=w, color=NAVY, label="GAAP EBITDA ($M, SBC Expensed)", zorder=3)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=GOLD, marker="o", lw=2.2, label="EBITDA Margin (%)")
    ax2.plot(x, ebit_m, color=TEAL, marker="s", lw=1.8, ls="--", label="EBIT Margin (%)")
    for xi, m_val in zip(x, ebitda_m):
        ax2.text(xi, m_val + 0.9, f"{m_val:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color="#9A6B00")
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=8.5)
    ax1.set_ylabel("EBIT & EBITDA ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Margin (%)", fontsize=9.5, fontweight="bold", color="#9A6B00")
    ax1.set_ylim(0, 640); ax2.set_ylim(0, 29)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Operating Profitability: GAAP EBIT & EBITDA Trajectory (FY2022A–FY2031E Base Case)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=7.8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL Form 10-K filings (FY22A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E). SBC strictly expensed.")
    save_fig(fig, "chart_09_ebit_ebitda_margins.png")
    index_entries.append(("chart_09_ebit_ebitda_margins.png", "GAAP EBIT, GAAP EBITDA ($M) & Margin Profile (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 10: Operating Expense Leverage (SG&A % & R&D % of Revenue)
    # -------------------------------------------------------------------------
    sga_pct = [s / r * 100 for s, r in zip(sga, rev)]
    rd_pct = [d / r * 100 for d, r in zip(rd, rev)]
    fig, ax = plt.subplots(figsize=(8.0, 4.1))
    ax.plot(x, sga_pct, color=NAVY, marker="o", lw=2.3, label="SG&A % of Revenue (incl. SBC)")
    ax.plot(x, rd_pct, color=TEAL, marker="s", lw=2.1, label="R&D % of Revenue")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for xi, s in zip(x, sga_pct):
        ax.text(xi, s + 0.45, f"{s:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    for xi, d in zip(x, rd_pct):
        ax.text(xi, d + 0.35, f"{d:.1f}%", ha="center", fontsize=7.5, color=TEAL)
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=8.5)
    ax.set_ylabel("% of Consolidated Revenue", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 16)
    ax.set_title("SG&A Operating Leverage & Sustained R&D Investment (FY2022A–FY2031E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL Form 10-K filings (FY22A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E).")
    save_fig(fig, "chart_10_opex_operating_leverage.png")
    index_entries.append(("chart_10_opex_operating_leverage.png", "Operating Expense Discipline: SG&A % & R&D % of Revenue (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 11: Net Income & Split-Adjusted Diluted EPS
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    bars = ax1.bar(x, ni, color=[NAVY]*5 + [LT_BLUE]*5, width=0.56, zorder=3, label="GAAP Net Income ($M)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax2 = ax1.twinx()
    ax2.plot(x, eps, color=GOLD, marker="o", lw=2.3, markersize=6, label="Diluted EPS ($/sh, 3:1 Split-Adj.)")
    for xi, e in zip(x, eps):
        ax2.text(xi, e + 0.45, f"${e:.2f}", ha="center", fontsize=8, fontweight="bold", color="#8A5E00")
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=8.5)
    ax1.set_ylabel("GAAP Net Income ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Diluted EPS ($/sh)", fontsize=9.5, fontweight="bold", color="#8A5E00")
    ax1.set_ylim(0, 560); ax2.set_ylim(0, 15.2)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax2.grid(False)
    ax1.set_title("Earnings Compounding: GAAP Net Income & 3-for-1 Split-Adjusted Diluted EPS", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL Form 10-K filings (retroactively adjusted for April 2026 3-for-1 split); Base Case Model [ASSUMPTION].")
    save_fig(fig, "chart_11_net_income_diluted_eps.png")
    index_entries.append(("chart_11_net_income_diluted_eps.png", "GAAP Net Income ($M) & Split-Adjusted Diluted EPS ($/sh) (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    w = 0.28
    ax1.bar(x - w, cfo, width=w, color=BLUE, label="Operating Cash Flow (CFO, $M)", zorder=3)
    ax1.bar(x, lfcf, width=w, color=TEAL, label="Levered Free Cash Flow ($M)", zorder=3)
    ax1.bar(x + w, capex, width=w, color=CORAL, label="Capital Expenditures ($M)", zorder=3)
    ax1.axhline(0, color=DARK_GREY, lw=0.8)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for xi, f in zip(x, lfcf):
        ax1.text(xi, f + (14 if f >= 0 else -26), f"${f:.0f}", ha="center", fontsize=7.5, fontweight="bold", color=TEAL)
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=8.5)
    ax1.set_ylabel("Cash Flow ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(-50, 560)
    ax1.set_title("Cash Generation & Capital-Light CapEx Profile (FY26 Boosted by +$284M Customer Advances)", fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
    ax1.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL Form 10-K Cash Flow Statements (FY22A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E).")
    save_fig(fig, "chart_12_cash_flow_fcf_conversion.png")
    index_entries.append(("chart_12_cash_flow_fcf_conversion.png", "Operating Cash Flow, CapEx & Levered FCF ($M) (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 13: Cash Fortress vs. Customer Advances (Contract Liabilities) — Base vs. Bear Unwind
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.1))
    # Left: Base Case Cash vs Contract Liabilities (FY22-FY31)
    ax1.bar(x - 0.19, cash_sti, width=0.38, color=NAVY, label="Cash & ST Investments ($M)")
    ax1.bar(x + 0.19, cont_liab, width=0.38, color=GOLD, label="Contract Liabilities / Advances ($M)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels([s.replace("FY", "'") for s in short_yrs], fontsize=8)
    ax1.set_ylabel("USD Millions ($M)", fontsize=9, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Base Case: Cash Pile vs. Customer Advance Float", fontsize=9.8, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", fontsize=7.5, frameon=True)

    # Right: Contract Liabilities Unwind Stress Test (Bear vs Base vs Bull, FY26-FY31)
    px6 = np.arange(6)
    yr6 = short_yrs[4:]
    ax2.plot(px6, snap["bull"]["cl"][4:], color=TEAL, marker="^", lw=2.2, label="Bull Advances ($1,171M FY31E)")
    ax2.plot(px6, snap["base"]["cl"][4:], color=BLUE, marker="o", lw=2.2, label="Base Advances ($758M FY31E)")
    ax2.plot(px6, snap["bear"]["cl"][4:], color=CORAL, marker="v", lw=2.2, ls="--", label="Bear Unwind ($291M | -$287M Cash!)")
    ax2.fill_between(px6, snap["bear"]["cl"][4:], snap["bull"]["cl"][4:], color=PALE_BLUE, alpha=0.22)
    ax2.set_xticks(px6); ax2.set_xticklabels(yr6, fontsize=8.5)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Customer Advance Float Risk: Bear Unwind Stress", fontsize=9.8, fontweight="bold", color=CORAL)
    ax2.legend(loc="upper left", fontsize=7.5, frameon=True)
    fig.suptitle("Fortress Cash Balance vs. Working Capital Customer-Advance Float Dynamics", fontsize=11, fontweight="bold", color=NAVY, y=1.02)
    add_footer(fig, "Source: POWL Form 10-K Balance Sheets (FY22A–FY26A); Bear/Base/Bull Model Scenarios [ASSUMPTION].")
    save_fig(fig, "chart_13_customer_advances_cash_bridge.png")
    index_entries.append(("chart_13_customer_advances_cash_bridge.png", "Cash & ST Investments vs. Contract Liabilities (Customer Advances) & Bear Unwind Stress"))

    # -------------------------------------------------------------------------
    # CHART 14: Working Capital Efficiency (DSO, DIO, DPO & Contract Liabilities %)
    # -------------------------------------------------------------------------
    dso = [a / r * 365 for a, r in zip(ar, rev)]
    dio = [iv / c * 365 for iv, c in zip(inv, cogs)]
    dpo = [p / c * 365 for p, c in zip(ap, cogs)]
    cl_pct = [cl / r * 100 for cl, r in zip(cont_liab, rev)]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.2))
    ax1.plot(x, dso, color=NAVY, marker="o", lw=2.1, label="AR DSO (Days)")
    ax1.plot(x, dio, color=TEAL, marker="s", lw=2.0, label="Inventory DIO (Days)")
    ax1.plot(x, dpo, color=SLATE, marker="^", lw=1.8, ls="--", label="AP DPO (Days)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax2 = ax1.twinx()
    ax2.bar(x, cl_pct, width=0.45, color=GOLD, alpha=0.28, label="Contract Liabilities % of Rev (Right)")
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=8.5)
    ax1.set_ylabel("Working Capital Days", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Contract Liabilities (% of Rev)", fontsize=9.5, fontweight="bold", color="#9A6B00")
    ax1.set_ylim(25, 125); ax2.set_ylim(0, 62)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax1.set_title("Working Capital Cycle: DSO/DIO/DPO & Customer Advance Float Normalization", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", fontsize=7.8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL Form 10-K Balance Sheets (FY22A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E).")
    save_fig(fig, "chart_14_working_capital_efficiency.png")
    index_entries.append(("chart_14_working_capital_efficiency.png", "Working Capital Days (DSO, DIO, DPO) & Contract Liabilities % of Revenue"))

    # -------------------------------------------------------------------------
    # CHART 15: Balance Sheet Fortress (Total Assets, Stockholders' Equity, Cash, Zero Debt)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    ax.plot(x, tot_assets, color=NAVY, marker="o", lw=2.3, label="Total Assets ($M)")
    ax.plot(x, equity, color=TEAL, marker="s", lw=2.2, label="Stockholders' Equity ($M)")
    ax.plot(x, cash_sti, color=BLUE, marker="^", lw=2.2, ls="--", label="Cash & Short-Term Investments ($M)")
    ax.axhline(0, color=CORAL, lw=1.5, ls=":", label="Total Funded Debt ($0.0M All Years)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for xi in [0, 4, 9]:
        ax.text(xi, cash_sti[xi] + 90, f"${cash_sti[xi]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=BLUE)
        ax.text(xi, equity[xi] - 180 if xi == 9 else equity[xi] + 90, f"${equity[xi]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=8.5)
    ax.set_ylabel("USD Millions ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Zero-Debt Balance Sheet Expansion: Assets, Equity & Cash Accumulation (FY22A–FY31E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL Form 10-K Balance Sheets (FY22A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E). Zero funded debt.")
    save_fig(fig, "chart_15_balance_sheet_cash_fortress.png")
    index_entries.append(("chart_15_balance_sheet_cash_fortress.png", "Zero-Debt Balance Sheet Fortress: Total Assets, Equity & Cash Growth (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 16: Return on Equity (ROE) & Operating Margin Quality
    # -------------------------------------------------------------------------
    roe = [ni[i] / equity[i] * 100 for i in range(len(years))]
    # Invested Capital = Equity - Cash&STI + Debt (note: in FY26 Cash > Equity due to customer advances -> negative IC! So show ROE & ROA!)
    roa = [ni[i] / tot_assets[i] * 100 for i in range(len(years))]
    fig, ax = plt.subplots(figsize=(8.0, 4.1))
    ax.plot(x, roe, color=NAVY, marker="o", lw=2.3, label="Return on Ending Equity (ROE %)")
    ax.plot(x, roa, color=TEAL, marker="s", lw=2.1, label="Return on Ending Assets (ROA %)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for xi, v in zip(x, roe):
        ax.text(xi, v + 1.0, f"{v:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    for xi, v in zip(x, roa):
        ax.text(xi, v - 2.4, f"{v:.1f}%", ha="center", fontsize=7.5, color=TEAL)
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=8.5)
    ax.set_ylabel("Return Metric (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 38)
    ax.set_title("Capital Efficiency: ROE & ROA Trajectory (Moderating as Unallocated Cash Builds)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL Form 10-K filings (FY22A–FY26A); Base Case Model [ASSUMPTION] (FY27E–FY31E). Excludes unmodeled buybacks.")
    save_fig(fig, "chart_16_roic_roe_returns.png")
    index_entries.append(("chart_16_roic_roe_returns.png", "Return on Equity (ROE) & Return on Assets (ROA) Trajectory (FY2022A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 17: Bear vs Base vs Bull Scenario Revenue & EBITDA Comparison
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.1))
    px6 = np.arange(6); yr6 = short_yrs[4:]
    for ax_i, key, ttl, ylab in [
        (ax1, "revs", "Scenario Revenue Trajectory ($M)", "Revenue ($M)"),
        (ax2, "ebitda", "Scenario GAAP EBITDA Trajectory ($M)", "GAAP EBITDA ($M)"),
    ]:
        ax_i.plot(px6, snap["bull"][key][4:], color=TEAL, marker="^", lw=2.3, label=f"Bull (${snap['bull'][key][-1]:,.0f}M FY31E)")
        ax_i.plot(px6, snap["base"][key][4:], color=NAVY, marker="o", lw=2.4, label=f"Base (${snap['base'][key][-1]:,.0f}M FY31E)")
        ax_i.plot(px6, snap["bear"][key][4:], color=CORAL, marker="v", lw=2.2, ls="--", label=f"Bear (${snap['bear'][key][-1]:,.0f}M FY31E)")
        ax_i.fill_between(px6, snap["bear"][key][4:], snap["bull"][key][4:], color=PALE_BLUE, alpha=0.22)
        ax_i.set_xticks(px6); ax_i.set_xticklabels(yr6, fontsize=8.5)
        ax_i.set_ylabel(ylab, fontsize=9, fontweight="bold")
        ax_i.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
        ax_i.set_title(ttl, fontsize=9.8, fontweight="bold", color=NAVY)
        ax_i.legend(loc="upper left", fontsize=7.6, frameon=True)
    fig.suptitle("Bear / Base / Bull Financial Scenario Dispersion (FY2026A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, y=1.02)
    add_footer(fig, "Source: POWL Financial Model Scenarios Tab (Cases 1, 2, 3) [ASSUMPTION].")
    save_fig(fig, "chart_17_scenario_revenue_ebitda_comparison.png")
    index_entries.append(("chart_17_scenario_revenue_ebitda_comparison.png", "Bear vs. Base vs. Bull Revenue & GAAP EBITDA Trajectories (FY2026A–FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 18: Peer Benchmarking Scatter — Revenue Growth % vs EBITDA Margin %
    # -------------------------------------------------------------------------
    p_syms, p_gr, p_em, p_eveb, p_fpe = [], [], [], [], []
    for r in range(7, 17):
        p_syms.append(ws_cmp.cell(r, 2).value)
        p_gr.append(float(ws_cmp.cell(r, 10).value) * 100)
        p_em.append(float(ws_cmp.cell(r, 13).value) * 100)
        p_eveb.append(float(ws_cmp.cell(r, 15).value))
        p_fpe.append(float(ws_cmp.cell(r, 16).value))
    powl_ltm_gr = float(ws_cmp["J25"].value) * 100
    powl_ltm_em = float(ws_cmp["M25"].value) * 100
    powl_ntm_gr = float(ws_cmp["J26"].value) * 100
    powl_ntm_em = float(ws_cmp["M26"].value) * 100

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.scatter(p_gr, p_em, s=90, color=LT_BLUE, edgecolor=NAVY, lw=1.0, zorder=3, label="Electrical & Infrastructure Peers")
    for s, g, em in zip(p_syms, p_gr, p_em):
        dx, dy = 1.0, 0.5
        if s == "NVT": dy = -1.3
        if s == "ETN": dy = 0.7
        ax.annotate(s, (g, em), xytext=(g + dx, em + dy), fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax.scatter([powl_ltm_gr], [powl_ltm_em], s=140, color=GOLD, marker="D", edgecolor=DARK_GREY, lw=1.2, zorder=5, label="POWL (FY26A LTM: 13.8% Gr, 21.8% EBITDA)")
    ax.scatter([powl_ntm_gr], [powl_ntm_em], s=160, color=CORAL, marker="*", edgecolor=DARK_GREY, lw=1.0, zorder=6, label="POWL (FY27E Base: 36.0% Gr, 22.8% EBITDA)")
    ax.annotate("", xy=(powl_ntm_gr, powl_ntm_em), xytext=(powl_ltm_gr, powl_ltm_em),
                arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.5, ls="--"))
    ax.axvline(np.median(p_gr), color=SLATE, ls=":", lw=1.0)
    ax.axhline(np.median(p_em), color=SLATE, ls=":", lw=1.0)
    ax.set_xlabel("Revenue Growth Rate (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlim(4, 68); ax.set_ylim(5, 28)
    ax.set_title("Peer Profitability vs. Growth Positioning — POWL Matches Tier-1 OEM Margins", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", fontsize=8, frameon=True, facecolor="white")
    add_footer(fig, "Source: Yahoo Finance (yfinance) LTM peer metrics as of Nov 30, 2026; POWL FY26A & FY27E Base Model [ASSUMPTION].")
    save_fig(fig, "chart_18_peer_margin_growth_scatter.png")
    index_entries.append(("chart_18_peer_margin_growth_scatter.png", "Peer Positioning Scatter: Revenue Growth % vs. EBITDA Margin % (10 Peers + POWL)"))

    # -------------------------------------------------------------------------
    # CHART 19: Comparable Companies EV / EBITDA Multiples Bar Chart
    # -------------------------------------------------------------------------
    items_ev = list(zip(p_syms, p_eveb)) + [("POWL\n(LTM)", float(ws_cmp["O25"].value)), ("POWL\n(FY27E)", float(ws_cmp["O26"].value))]
    items_ev.sort(key=lambda t: t[1], reverse=True)
    lbls_ev = [t[0] for t in items_ev]
    vals_ev = [t[1] for t in items_ev]
    cols_ev = [CORAL if "FY27E" in l else (GOLD if "LTM" in l else NAVY) for l in lbls_ev]
    peer_med_ev = float(ws_cmp["O20"].value)

    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    ex = np.arange(len(lbls_ev))
    bars = ax.bar(ex, vals_ev, color=cols_ev, width=0.60, zorder=3)
    ax.axhline(peer_med_ev, color=TEAL, ls="--", lw=1.6, label=f"10-Peer LTM Median ({peer_med_ev:.1f}x)")
    for b, v in zip(bars, vals_ev):
        ax.text(b.get_x() + b.get_width()/2, v + 0.4, f"{v:.1f}x", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(ex); ax.set_xticklabels(lbls_ev, fontsize=8, fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
    ax.set_ylim(0, 29)
    ax.set_title("Peer EV / EBITDA Multiples — POWL Trades at 13.3x FY27E EBITDA vs. 17.5x Peer LTM Median", fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
    add_footer(fig, "Source: Yahoo Finance (yfinance) USD-normalized peer multiples as of Nov 30, 2026; POWL FY27E Base Model [ASSUMPTION].")
    save_fig(fig, "chart_19_peer_ev_ebitda_multiples.png")
    index_entries.append(("chart_19_peer_ev_ebitda_multiples.png", "Comparable Companies EV / EBITDA Multiples vs. POWL LTM & FY2027E"))

    # -------------------------------------------------------------------------
    # CHART 20: Comparable Companies Forward P/E Multiples Bar Chart
    # -------------------------------------------------------------------------
    items_pe = list(zip(p_syms, p_fpe)) + [("POWL\n(Model)", float(ws_cmp["P26"].value))]
    items_pe.sort(key=lambda t: t[1], reverse=True)
    lbls_pe = [t[0] for t in items_pe]
    vals_pe = [t[1] for t in items_pe]
    cols_pe = [CORAL if "POWL" in l else BLUE for l in lbls_pe]
    peer_med_pe = float(ws_cmp["P20"].value)

    fig, ax = plt.subplots(figsize=(8.4, 4.2))
    px_i = np.arange(len(lbls_pe))
    bars = ax.bar(px_i, vals_pe, color=cols_pe, width=0.60, zorder=3)
    ax.axhline(peer_med_pe, color=GOLD, ls="--", lw=1.6, label=f"10-Peer Median Forward P/E ({peer_med_pe:.1f}x)")
    for b, v in zip(bars, vals_pe):
        ax.text(b.get_x() + b.get_width()/2, v + 0.4, f"{v:.1f}x", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(px_i); ax.set_xticklabels(lbls_pe, fontsize=8.2, fontweight="bold")
    ax.set_ylabel("Forward P/E Ratio (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
    ax.set_ylim(0, 31)
    ax.set_title("Peer Forward P/E Comparison — POWL at 19.1x Conservative FY27E EPS vs. 18.4x Peer Median", fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
    add_footer(fig, "Source: Yahoo Finance (yfinance) consensus Forward P/E as of Nov 30, 2026; POWL FY27E EPS $8.61 Base Model [ASSUMPTION].")
    save_fig(fig, "chart_20_peer_forward_pe_multiples.png")
    index_entries.append(("chart_20_peer_forward_pe_multiples.png", "Comparable Companies Forward P/E Multiples vs. POWL Model FY2027E"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    g_hdrs = [f"{float(ws_dcf.cell(66, c).value)*100:.2f}%" for c in range(3, 8)]
    w_hdrs = [f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%" for r in range(67, 72)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(67, 72)])

    fig, ax = plt.subplots(figsize=(7.8, 4.6))
    sns.heatmap(
        mat, annot=True, fmt=".2f", cmap="RdYlGn", center=164.56,
        xticklabels=g_hdrs, yticklabels=w_hdrs, linewidths=1.0, linecolor="white",
        cbar_kws={"label": "Implied Share Price (USD)"}, ax=ax,
        annot_kws={"size": 9.8, "weight": "bold"}
    )
    ax.grid(False)
    # Highlight center Base Case cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_title("Perpetuity DCF 5×5 Sensitivity Heatmap (Implied Price in USD; Center = $135.04 Base)",
                 fontsize=10.5, fontweight="bold", color=NAVY, pad=12)
    add_footer(fig, "Source: POWL Financial Model DCF Tab (Cells B66:G71, live SUMPRODUCT formulas); color midpoint anchored at $164.56 spot.")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "[CORE] DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth Rate g)"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field Horizontal Bar Chart
    # -------------------------------------------------------------------------
    ff_labels = [
        "DCF — Perpetuity Growth\n(30% Wt | WACC 11.09%, g 2.75%)",
        "DCF — Exit EV/EBITDA\n(20% Wt | 14.0x FY31E EBITDA)",
        "Trading Comps — EV/FY27E EBITDA\n(30% Wt | 13.0x–17.0x)",
        "Trading Comps — Forward P/E\n(20% Wt | Peer 25th–75th)",
        "Scenario Range\n(Bear $96 / Base $162 / Bull $216)",
        "52-Week Trading Range\n(Reference Only | 0% Wt)",
    ]
    ff_lows  = [float(ws_val["B6"].value), float(ws_val["B7"].value), float(ws_val["B8"].value), float(ws_val["B9"].value), 96.00, 102.33]
    ff_bases = [float(ws_val["C6"].value), float(ws_val["C7"].value), float(ws_val["C8"].value), float(ws_val["C9"].value), 162.00, 164.56]
    ff_highs = [float(ws_val["D6"].value), float(ws_val["D7"].value), float(ws_val["D8"].value), float(ws_val["D9"].value), 216.00, 328.00]
    ff_cols  = [NAVY, BLUE, TEAL, LT_BLUE, GOLD, SLATE]

    fig, ax = plt.subplots(figsize=(8.6, 4.9))
    y_pos = np.arange(len(ff_labels))[::-1]
    for yp, lo, bs, hi, col in zip(y_pos, ff_lows, ff_bases, ff_highs, ff_cols):
        ax.barh(yp, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor=DARK_GREY, lw=0.7, zorder=3)
        ax.scatter([bs], [yp], color="white", edgecolor=DARK_GREY, s=42, zorder=5, lw=1.2)
        ax.text(lo - 4, yp, f"${lo:.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 4, yp, f"${hi:.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=DARK_GREY)

    ax.axvline(164.56, color=CORAL, ls="--", lw=1.8, zorder=6, label="Current Price ($164.56)")
    ax.axvline(162.00, color=NAVY, ls="-", lw=2.0, zorder=6, label="12M Target Price ($162.00 | HOLD)")
    ax.set_yticks(y_pos); ax.set_yticklabels(ff_labels, fontsize=8.3, fontweight="bold")
    ax.set_xlabel("Implied Share Price (USD, 3-for-1 Split-Adjusted)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(65, 360)
    ax.set_title("Powell Industries (POWL) — Valuation Football Field & Target Reconciliation", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
    add_footer(fig, "Source: POWL Financial Model Valuation Summary Tab (Nov 30, 2026); Yahoo Finance 52W range. White dots = Base / Midpoint.")
    save_fig(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "[CORE] Valuation Football Field — Multi-Methodology Implied Price Ranges"))

    # Write chart_index.txt
    lines = [
        "POWELL INDUSTRIES, INC. (NASDAQ: POWL) — CHART INDEX",
        "Date: 2026-11-30 | Resolution: 300 DPI PNG | Total Generated Charts: 22",
        "=" * 78,
        "",
    ]
    for idx, (fn, desc) in enumerate(index_entries, 1):
        lines.append(f"{idx:02d}. {fn:<46s} | {desc}")
    lines += [
        "",
        "Omitted Charts (No-Fabrication Rule):",
        "- SaaS / Customer Cohort Retention / ARR Charts: Not applicable (engineered-to-order industrial equipment).",
        "- Precedent M&A Multiples Chart: Omitted as standalone M&A is unlikely (19.1% founding-family stake; 0% valuation weight).",
        "- Service vs. Product Margin Split: Omitted (not separately disaggregated in Powell Form 10-K filings [UNSOURCED]).",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"Generated {len(index_entries)} 300-DPI PNG charts + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
