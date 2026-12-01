#!/usr/bin/env python3
"""
FactSet Research Systems Inc. (NYSE: FDS) — Task 4 Chart Generation Suite
Generates 22 institutional 300 DPI PNG charts directly from the audited LibreOffice-recalculated
Excel workbook (FDS_Financial_Model_2026-11-30.xlsx) + verified market/peer CSV/JSON files,
plus chart_index.txt documenting all generated and omitted catalog charts.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
FDS_DIR = REPO_ROOT / "research" / "companies" / "FDS"
MODEL_PATH = FDS_DIR / "models" / "FDS_Financial_Model_2026-11-30.xlsx"
DATA_DIR = FDS_DIR / "data"
CHART_DIR = FDS_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2A9D8F"
GREEN = "#4F8A4B"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def save_fig(fig, filename: str, source_text: str) -> Path:
    fig.text(0.02, 0.01, f"Source: {source_text}", fontsize=7.8, style="italic", color="#595959")
    out = CHART_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 0.98))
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
    ws_scen = wb["Scenarios"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    def row_vals(ws, row: int, cols=range(2, 12)) -> list[float]:
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    years = [ws_is.cell(5, c).value for c in range(2, 12)]  # FY2022A..FY2031E
    short_yrs = [y.replace("FY20", "FY") for y in years]    # FY22A..FY31E
    x = np.arange(len(years))

    rev_tot = row_vals(ws_is, 6)
    rev_g = [None] + [float(ws_is.cell(7, c).value) * 100 for c in range(3, 12)]
    seg_am = row_vals(ws_rev, 6)
    seg_em = row_vals(ws_rev, 9)
    seg_ap = row_vals(ws_rev, 12)
    ctry_us = row_vals(ws_rev, 21)
    ctry_uk = row_vals(ws_rev, 22)
    ctry_oth = row_vals(ws_rev, 23)
    wf_ra = row_vals(ws_rev, 41)
    wf_at = row_vals(ws_rev, 42)
    wf_cts = row_vals(ws_rev, 43)
    asv = row_vals(ws_rev, 30)
    org_asv_g = [float(ws_rev.cell(31, c).value) * 100 for c in range(2, 12)]
    clients = row_vals(ws_rev, 32)
    users = [u / 1000.0 for u in row_vals(ws_rev, 33)]  # in thousands
    asv_client = row_vals(ws_rev, 34)
    retention = [float(ws_rev.cell(36, c).value) * 100 for c in range(2, 12)]

    gm_pct = [v * 100 for v in row_vals(ws_is, 10)]
    ebit_pct = [v * 100 for v in row_vals(ws_is, 15)]
    adj_ebit_pct = [v * 100 for v in row_vals(ws_is, 43)]
    ebitda = row_vals(ws_is, 34)
    ebitda_pct = [v * 100 for v in row_vals(ws_is, 35)]
    eps_gaap = row_vals(ws_is, 28)
    eps_adj = row_vals(ws_is, 45)
    dil_sh = row_vals(ws_is, 26)
    sbc_pct = [v * 100 for v in row_vals(ws_is, 37)]
    da_pct = [row_vals(ws_is, 33)[i] / rev_tot[i] * 100 for i in range(10)]
    capex_abs = [abs(v) for v in row_vals(ws_cf, 18)]
    capex_pct = [capex_abs[i] / rev_tot[i] * 100 for i in range(10)]
    cfo = row_vals(ws_cf, 16)
    lfcf = row_vals(ws_cf, 38)
    lfcf_pct = [v * 100 for v in row_vals(ws_cf, 39)]
    buybacks = [abs(v) for v in row_vals(ws_cf, 27)]
    divs = [abs(v) for v in row_vals(ws_cf, 25)]
    gross_debt = row_vals(ws_bs, 46)
    net_debt = row_vals(ws_bs, 48)
    nd_ebitda = row_vals(ws_bs, 50)
    gd_ebitda = row_vals(ws_bs, 49)

    curr_px = float(ws_dcf["C8"].value)
    target_px = float(ws_val["B8"].value)
    wacc_pct = float(ws_dcf["C20"].value) * 100

    manifest_entries = []

    # ------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500)
    # ------------------------------------------------------------------
    fds_df = pd.read_csv(DATA_DIR / "fds_price_history.csv", index_col=0, parse_dates=True)
    spx_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True)
    fds_df.index = pd.to_datetime(fds_df.index, utc=True).tz_convert(None)
    spx_df.index = pd.to_datetime(spx_df.index, utc=True).tz_convert(None)
    # Cut strictly at Market Close 2026-11-27 over trailing 24 months
    df_px = pd.concat([fds_df["Close"].rename("FDS"), spx_df["Close"].rename("SPX")], axis=1).dropna()
    df_px = df_px.loc[(df_px.index >= "2024-11-27") & (df_px.index <= "2026-11-27")]
    fds_idx = df_px["FDS"] / df_px["FDS"].iloc[0] * 100.0
    spx_idx = df_px["SPX"] / df_px["SPX"].iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.0), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
    ax1.plot(df_px.index, df_px["FDS"], color=NAVY, lw=2.0, label=f"FactSet (FDS): ${curr_px:.2f} Close")
    ax1.axhline(target_px, color=GREEN, ls="--", lw=1.4, label=f"12M Target: ${target_px:.0f} (+{(target_px/curr_px-1)*100:.1f}%)")
    ax1.set_ylabel("FDS Share Price ($)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Figure 1 - FactSet (FDS) 24M Price & vs. S&P 500", fontweight="bold", fontsize=11.0, pad=8)
    ax1.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.0)
    style_axes(ax1)
    # Annotate 52W trough and current price
    min_dt = df_px["FDS"].idxmin()
    min_px = df_px["FDS"].min()
    ax1.annotate(f"Close Low: ${min_px:.0f}", xy=(min_dt, min_px), xytext=(min_dt, min_px + 65),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0), fontsize=8.2, color=RED, fontweight="bold", ha="center")
    ax2.plot(df_px.index, fds_idx, color=NAVY, lw=1.6, label="FDS Indexed (100)")
    ax2.plot(df_px.index, spx_idx, color=GREY, lw=1.5, ls="--", label="S&P 500 Indexed (100)")
    ax2.axhline(100, color=LTGREY, lw=0.8)
    ax2.set_ylabel("Indexed (100)", fontweight="bold", fontsize=9)
    ax2.legend(loc="lower left", frameon=False, fontsize=8.0)
    style_axes(ax2)
    save_fig(fig, "chart_01_stock_price_vs_sp500.png", "Yahoo Finance daily closing prices (2024-11-27 to 2026-11-27), internal draft valuation model.")
    manifest_entries.append(("chart_01_stock_price_vs_sp500.png", "Page 1 Summary", "Yahoo Finance daily closing prices through 2026-11-27"))

    # ------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    colors_bar = [NAVY] * 5 + [LTBLUE] * 5
    bars = ax1.bar(x, rev_tot, color=colors_bar, width=0.62, alpha=0.92, label="Total Revenue ($M)")
    ax1.axvline(4.5, color="#555555", ls="--", lw=1.1)
    ax1.text(4.65, max(rev_tot) * 0.96, "Projected (E) [ASSUMPTION] ->", fontsize=8.5, color="#555555", fontweight="bold")
    for b, v in zip(bars, rev_tot):
        ax1.text(b.get_x() + b.get_width() / 2, v + 35, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#222222")
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=9)
    ax1.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(rev_tot) * 1.18)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.0, markersize=5.5, label="YoY Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(0, 18)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv + 0.65, f"{gv:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax1.set_title("Figure 2 - FactSet Consolidated Revenue ($M) & YoY Growth (FY2022A–FY2031E)", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_02_revenue_and_growth.png", "FactSet FY2024 & FY2026 Form 10-K (filed 2026-10-20); internal draft model estimates (FY27E–FY31E [ASSUMPTION]).")
    manifest_entries.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab (FY22A-FY31E)"))

    # ------------------------------------------------------------------
    # CHART 03 (CORE): Revenue by Workflow Solution (Stacked Area)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.stackplot(
        x, wf_ra, wf_at, wf_cts,
        labels=["Research & Advisory (Workstations, Banking, Wealth, AI)", "Analytics & Trading (Portfolio, Risk, LiquidityBook OMS)", "Content & Technology Solutions — CTS (Feeds, MCP, CUSIP)"],
        colors=[NAVY, BLUE, TEAL], alpha=0.88,
    )
    ax.axvline(4, color="#333333", ls="--", lw=1.2)
    ax.text(4.15, max(rev_tot) * 0.94, "Projected (E) ->", fontsize=8.8, color="#333333", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(rev_tot) * 1.15)
    ax.set_title("Figure 3 - FactSet Revenue by Workflow Solution Pillar (FY2022A–FY2031E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.3)
    style_axes(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FactSet management disclosures, FY2026 10-K total revenue, and internal workflow mix estimates [ASSUMPTION].")
    manifest_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (CORE)", "Revenue Model tab (Workflow Solution Mix)"))

    # ------------------------------------------------------------------
    # CHART 04 (CORE): Revenue by GAAP Geographic Segment (Stacked Bar)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.bar(x, seg_am, width=0.62, label="Americas (65.3% FY26A)", color=NAVY)
    ax.bar(x, seg_em, width=0.62, bottom=seg_am, label="EMEA (24.4% FY26A)", color=BLUE)
    ax.bar(x, seg_ap, width=0.62, bottom=np.array(seg_am) + np.array(seg_em), label="Asia Pacific (10.2% FY26A)", color=TEAL)
    ax.axvline(4.5, color="#333333", ls="--", lw=1.1)
    ax.text(4.65, max(rev_tot) * 0.95, "Projected (E) ->", fontsize=8.8, color="#333333", fontweight="bold")
    for xi, tot in zip(x, rev_tot):
        ax.text(xi, tot + 35, f"${tot:,.0f}", ha="center", fontsize=7.8, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=9)
    ax.set_ylabel("GAAP Segment Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(rev_tot) * 1.16)
    ax.set_title("Figure 4 - FactSet GAAP Revenue by Geographic Segment (FY2022A–FY2031E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_axes(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FactSet FY2024 & FY2026 Form 10-K Note 16 (Segment Information); internal draft model estimates [ASSUMPTION].")
    manifest_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (CORE)", "Revenue Model tab (Note 16 GAAP Segments)"))

    # ------------------------------------------------------------------
    # CHART 05: Organic ASV & Growth Inflection
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x, asv, width=0.60, color=[NAVY]*5 + [LTBLUE]*5, alpha=0.9, label="Ending ASV ($M)")
    ax1.axvline(4.5, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=9)
    ax1.set_ylabel("Ending ASV ($M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(asv) * 1.18)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, org_asv_g, color=GREEN, marker="s", lw=2.2, markersize=6, label="Organic ASV Growth (%)")
    ax2.set_ylabel("Organic ASV Growth (%)", fontweight="bold", fontsize=10, color=GREEN)
    ax2.set_ylim(0, 12.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for xi, gv in zip(x, org_asv_g):
        ax2.text(xi, gv + 0.45, f"{gv:.1f}%", ha="center", fontsize=8.0, color=GREEN, fontweight="bold")
    ax1.set_title("Figure 5 - Ending Annual Subscription Value (ASV) & Organic ASV Growth Inflection", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_05_organic_asv_and_growth.png", "FactSet FY2024–FY2026 Form 10-K MD&A (ASV disclosures); internal draft model estimates [ASSUMPTION].")
    manifest_entries.append(("chart_05_organic_asv_and_growth.png", "Company & KPIs", "Revenue Model tab (ASV & Organic ASV Growth)"))

    # ------------------------------------------------------------------
    # CHART 06: Institutional Clients & Total Users
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x, clients, width=0.58, color=[BLUE]*5 + [LTBLUE]*5, alpha=0.88, label="Clients (ASV >= $10k)")
    ax1.axvline(4.5, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=9)
    ax1.set_ylabel("Total Institutional Clients", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, max(clients) * 1.22)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, users, color=ORANGE, marker="o", lw=2.2, markersize=5.5, label="Total Users (Thousands)")
    ax2.set_ylabel("Total Professionals / Users (Thousands)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(100, max(users) * 1.15)
    ax2.spines["top"].set_visible(False)
    for xi, u in zip(x, users):
        ax2.text(xi, u + 8, f"{u:.0f}k", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax1.set_title("Figure 6 - Institutional Client Base & Professional User Expansion (FY2022A–FY2031E)", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_06_clients_and_users_growth.png", "FactSet FY2024–FY2026 Form 10-K (Client & User Additions); internal draft model [ASSUMPTION].")
    manifest_entries.append(("chart_06_clients_and_users_growth.png", "Company & KPIs", "Revenue Model tab (Clients & Users)"))

    # ------------------------------------------------------------------
    # CHART 07: ASV per Client & Annual ASV Retention
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    ax1.bar(x, asv_client, width=0.58, color=NAVY, alpha=0.86, label="Implied ASV / Client ($K)")
    ax1.axvline(4.5, color="#555555", ls="--", lw=1.1)
    for xi, v in zip(x, asv_client):
        ax1.text(xi, v + 4, f"${v:.0f}k", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=9)
    ax1.set_ylabel("ASV per Client ($ Thousands)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(asv_client) * 1.22)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, retention, color=TEAL, marker="D", lw=2.2, markersize=5.5, label="Annual ASV Retention (%)")
    ax2.axhline(95.0, color=TEAL, ls=":", lw=1.2)
    ax2.set_ylabel("Annual ASV Retention (%)", fontweight="bold", fontsize=10, color=TEAL)
    ax2.set_ylim(88, 100)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 7 - Implied ASV per Client ($K) & Mission-Critical >95% ASV Retention", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_07_asv_per_client_and_retention.png", "FactSet FY2026 Form 10-K (>95% reported ASV retention); internal draft model [ASSUMPTION].")
    manifest_entries.append(("chart_07_asv_per_client_and_retention.png", "Company & KPIs", "Revenue Model tab (ASV/Client & Retention)"))

    # ------------------------------------------------------------------
    # CHART 08: FY2026A Segment Revenue vs Operating Income
    # ------------------------------------------------------------------
    segs = ["Americas\n(Absorbs Global HQ/Data)", "EMEA", "Asia Pacific"]
    s_rev = [1617.4, 605.3, 253.5]
    s_ebit = [259.6, 258.4, 182.0]
    s_mgn = [16.0, 42.7, 71.8]
    sx = np.arange(3)
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    w = 0.35
    b1 = ax.bar(sx - w/2, s_rev, w, label="FY2026A Revenue ($M)", color=NAVY)
    b2 = ax.bar(sx + w/2, s_ebit, w, label="FY2026A Segment Operating Income ($M)", color=TEAL)
    for b, v in zip(b1, s_rev):
        ax.text(b.get_x() + b.get_width()/2, v + 22, f"${v:,.1f}M", ha="center", fontsize=8.8, fontweight="bold")
    for b, v, m in zip(b2, s_ebit, s_mgn):
        ax.text(b.get_x() + b.get_width()/2, v + 22, f"${v:,.1f}M\n({m:.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax.set_xticks(sx); ax.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("USD Millions ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 1900)
    ax.set_title("Figure 8 - FY2026A GAAP Segment Revenue & Operating Income Profitability (Note 16)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    style_axes(ax)
    save_fig(fig, "chart_08_segment_operating_margins.png", "FactSet FY2026 Form 10-K Note 16 (Segment Information). Note: Americas bears unallocated corporate HQ & global data center costs.")
    manifest_entries.append(("chart_08_segment_operating_margins.png", "Company 101", "FY2026 10-K Note 16 Segment Operating Income"))

    # ------------------------------------------------------------------
    # CHART 09: Country-Level Geographic Mix (FY24A-FY31E)
    # ------------------------------------------------------------------
    idx_c = np.arange(8)
    yrs_c = short_yrs[2:]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(idx_c, ctry_us[2:], width=0.60, label="United States (61.2% FY26A)", color=NAVY)
    ax.bar(idx_c, ctry_uk[2:], width=0.60, bottom=ctry_us[2:], label="United Kingdom (9.8% FY26A)", color=BLUE)
    ax.bar(idx_c, ctry_oth[2:], width=0.60, bottom=np.array(ctry_us[2:]) + np.array(ctry_uk[2:]), label="All Other Countries (29.0% FY26A)", color=LTBLUE)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(idx_c); ax.set_xticklabels(yrs_c, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 9 - Geographic Revenue by Client Country of Domicile (FY2024A–FY2031E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_axes(ax)
    save_fig(fig, "chart_09_geographic_country_mix.png", "FactSet FY2026 Form 10-K Note 16 (Geographic Revenues); internal draft model estimates [ASSUMPTION].")
    manifest_entries.append(("chart_09_geographic_country_mix.png", "Financial Analysis", "Revenue Model tab (Country Geographic Disaggregation)"))

    # ------------------------------------------------------------------
    # CHART 10: Gross, GAAP EBIT & Non-GAAP Adjusted EBIT Margins
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, gm_pct, marker="o", lw=2.2, color=NAVY, label="Gross Margin (Rev - Cost of Services)")
    ax.plot(x, adj_ebit_pct, marker="s", lw=2.2, color=TEAL, ls="--", label="Adjusted Operating Margin (Non-GAAP)")
    ax.plot(x, ebit_pct, marker="^", lw=2.4, color=ORANGE, label="GAAP Operating Margin (EBIT)")
    ax.axvline(4.5, color="#555555", ls="--", lw=1.1)
    ax.axhline(36.0, color=TEAL, ls=":", lw=1.0, alpha=0.8)
    ax.text(6.6, 36.6, "FY29 Investor Day Target (>=36% Adj.)", fontsize=8.2, color=TEAL, fontweight="bold")
    for xi in [0, 3, 4, 5, 9]:
        ax.text(xi, ebit_pct[xi] - 2.3, f"{ebit_pct[xi]:.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
        ax.text(xi, gm_pct[xi] + 1.0, f"{gm_pct[xi]:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=9)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", fontsize=10)
    ax.set_ylim(20, 60)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 10 - Profitability Margins: FY2026 Trough to FY2027E–FY2031E Margin Inflection", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    style_axes(ax)
    save_fig(fig, "chart_10_gross_and_operating_margins.png", "FactSet FY2024 & FY2026 10-K (GAAP & Non-GAAP); Nov 10, 2026 Investor Day 8-K; internal draft model [ASSUMPTION].")
    manifest_entries.append(("chart_10_gross_and_operating_margins.png", "Financial Analysis", "Income Statement tab (Gross, GAAP EBIT, Adj EBIT Margins)"))

    # ------------------------------------------------------------------
    # CHART 11: GAAP Operating EBITDA & Margin (SBC Strictly Expensed)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    bars = ax1.bar(x, ebitda, width=0.60, color=[NAVY]*5 + [BLUE]*5, alpha=0.9)
    ax1.axvline(4.5, color="#555555", ls="--", lw=1.1)
    for b, v in zip(bars, ebitda):
        ax1.text(b.get_x() + b.get_width()/2, v + 18, f"${v:,.0f}", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=9)
    ax1.set_ylabel("GAAP Operating EBITDA ($M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(ebitda) * 1.2)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_pct, color=ORANGE, marker="o", lw=2.2, markersize=5.5)
    ax2.set_ylabel("GAAP EBITDA Margin (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(24, 46)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for xi, mv in zip(x, ebitda_pct):
        ax2.text(xi, mv + 0.9, f"{mv:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax1.set_title("Figure 11 - GAAP Operating EBITDA ($M) & Margin % (SBC Strictly Expensed)", fontweight="bold", fontsize=11.5, pad=12)
    save_fig(fig, "chart_11_ebitda_and_margin.png", "FactSet Form 10-Ks (GAAP EBIT + D&A; zero SBC add-back); internal draft model [ASSUMPTION].")
    manifest_entries.append(("chart_11_ebitda_and_margin.png", "Financial Analysis", "Income Statement tab (GAAP Operating EBITDA)"))

    # ------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx, Levered FCF & Margin
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    w = 0.36
    ax1.bar(x - w/2, cfo, w, color=NAVY, alpha=0.88, label="Operating Cash Flow (CFO)")
    ax1.bar(x + w/2, lfcf, w, color=TEAL, alpha=0.92, label="Levered Free Cash Flow (CFO - CapEx)")
    ax1.axvline(4.5, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=9)
    ax1.set_ylabel("USD Millions ($M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(cfo) * 1.22)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, lfcf_pct, color=ORANGE, marker="s", lw=2.1, markersize=5.5, label="Levered FCF Margin (%)")
    ax2.set_ylabel("Levered FCF Margin (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(18, 38)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    for xi in [0, 4, 5, 9]:
        ax2.text(xi, lfcf_pct[xi] + 0.9, f"{lfcf_pct[xi]:.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax1.set_title("Figure 12 - Cash Flow Generation: CFO, Levered FCF ($M) & FCF Margin (%)", fontweight="bold", fontsize=11.5, pad=12)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    save_fig(fig, "chart_12_fcf_and_conversion.png", "FactSet FY2024 & FY2026 Form 10-K Cash Flow Statements; internal draft model [ASSUMPTION].")
    manifest_entries.append(("chart_12_fcf_and_conversion.png", "Financial Analysis", "Cash Flow Statement tab (CFO & Levered FCF)"))

    # ------------------------------------------------------------------
    # CHART 13: GAAP vs Non-GAAP Adjusted Diluted EPS Trajectory
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.plot(x, eps_adj, marker="s", lw=2.3, color=NAVY, label="Adjusted Diluted EPS (Non-GAAP) — 30Y Growth Streak")
    ax.plot(x, eps_gaap, marker="o", lw=2.3, color=TEAL, label="GAAP Diluted EPS (US GAAP)")
    ax.axvline(4.5, color="#555555", ls="--", lw=1.1)
    for xi in [0, 3, 4, 5, 9]:
        ax.text(xi, eps_adj[xi] + 0.9, f"${eps_adj[xi]:.2f}", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(xi, eps_gaap[xi] - 1.8, f"${eps_gaap[xi]:.2f}", ha="center", fontsize=8.2, color=TEAL, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=9)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold", fontsize=10)
    ax.set_ylim(5, 36)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_title("Figure 13 - GAAP vs. Adjusted Diluted EPS Compounding (FY2022A–FY2031E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_axes(ax)
    save_fig(fig, "chart_13_gaap_vs_adj_eps_bridge.png", "FactSet FY2026 10-K GAAP & Non-GAAP EPS; internal draft model estimates [ASSUMPTION].")
    manifest_entries.append(("chart_13_gaap_vs_adj_eps_bridge.png", "Financial Analysis", "Income Statement tab (GAAP & Adjusted EPS)"))

    # ------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue Trajectories
    # ------------------------------------------------------------------
    # Compute exact Bear/Base/Bull revenue trajectories directly from Scenarios inputs & FY26 segment base
    s_yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    sx6 = np.arange(6)
    def sim_rev(start_row):
        am, em, ap = seg_am[4], seg_em[4], seg_ap[4]
        out = [am + em + ap]
        for j in range(5):
            am *= 1 + float(ws_scen.cell(start_row, 3 + j).value)
            em *= 1 + float(ws_scen.cell(start_row + 1, 3 + j).value)
            ap *= 1 + float(ws_scen.cell(start_row + 2, 3 + j).value)
            out.append(am + em + ap)
        return out
    r_bear = sim_rev(26)
    r_base = sim_rev(44)
    r_bull = sim_rev(62)
    fig, ax = plt.subplots(figsize=(8.6, 4.7))
    ax.plot(sx6, r_bull, marker="^", lw=2.3, color=GREEN, label=f"Bull Case (7.5% CAGR -> ${r_bull[-1]:,.0f}M | $514/sh)")
    ax.plot(sx6, r_base, marker="o", lw=2.5, color=NAVY, label=f"Base Case (5.9% CAGR -> ${r_base[-1]:,.0f}M | $402/sh)")
    ax.plot(sx6, r_bear, marker="v", lw=2.3, color=RED, ls="--", label=f"Bear Case (3.0% CAGR -> ${r_bear[-1]:,.0f}M | $280/sh)")
    ax.fill_between(sx6, r_bear, r_bull, color=LTBLUE, alpha=0.14)
    for arr, col in [(r_bull, GREEN), (r_base, NAVY), (r_bear, RED)]:
        ax.text(5.08, arr[-1], f"${arr[-1]:,.0f}M", va="center", fontsize=8.8, fontweight="bold", color=col)
    ax.set_xticks(sx6); ax.set_xticklabels(s_yrs, fontsize=9.5)
    ax.set_xlim(-0.2, 5.65)
    ax.set_ylabel("Total Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 14 - Bear / Base / Bull Scenario Revenue Trajectories (FY2026A–FY2031E)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    style_axes(ax)
    save_fig(fig, "chart_14_bear_base_bull_revenue.png", "FactSet FY2026 10-K baseline; internal draft Scenarios tab [ASSUMPTION].")
    manifest_entries.append(("chart_14_bear_base_bull_revenue.png", "Scenario Analysis", "Scenarios tab (Bear/Base/Bull Revenue)"))

    # ------------------------------------------------------------------
    # CHART 15: Capital Allocation (Buybacks + Dividends) & Share Count Shrinkage
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    ax1.bar(x, buybacks, width=0.58, color=NAVY, alpha=0.9, label="Share Repurchases ($M)")
    ax1.bar(x, divs, width=0.58, bottom=buybacks, color=TEAL, alpha=0.9, label="Cash Dividends Paid ($M)")
    ax1.axvline(4.5, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, fontsize=9)
    ax1.set_ylabel("Capital Returned to Shareholders ($M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, 960)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="o", lw=2.3, markersize=5.5, label="Diluted Avg Shares (M)")
    ax2.set_ylabel("Diluted Weighted Avg. Shares (M)", fontweight="bold", fontsize=10, color=RED)
    ax2.set_ylim(28, 41)
    ax2.spines["top"].set_visible(False)
    for xi in [0, 4, 5, 9]:
        ax2.text(xi, dil_sh[xi] + 0.45, f"{dil_sh[xi]:.1f}M", ha="center", fontsize=8.2, color=RED, fontweight="bold")
    ax1.set_title("Figure 15 - Capital Return Engine ($808M in FY26A) & Diluted Share Count Shrinkage", fontweight="bold", fontsize=11.5, pad=12)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_15_capital_allocation_and_buybacks.png", "FactSet FY2024–FY2026 Form 10-K Cash Flow & Equity Statements; internal draft model [ASSUMPTION].")
    manifest_entries.append(("chart_15_capital_allocation_and_buybacks.png", "Financial Analysis", "Cash Flow & Income Statement tabs (Capital Returns & Share Count)"))

    # ------------------------------------------------------------------
    # CHART 16: Post-CUSIP Deleveraging & Contractual Debt Maturities
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5), gridspec_kw={"width_ratios": [1.45, 1]})
    ax1.plot(x, gd_ebitda, marker="s", lw=2.2, color=NAVY, label="Gross Debt / GAAP EBITDA")
    ax1.plot(x, nd_ebitda, marker="o", lw=2.3, color=TEAL, label="Net Debt / GAAP EBITDA")
    ax1.axhline(0, color="#666666", lw=0.9)
    ax1.axvline(4.5, color="#555555", ls="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(short_yrs, rotation=35, ha="right", fontsize=8.2)
    ax1.set_ylabel("Leverage Ratio (x GAAP EBITDA)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Post-CUSIP Deleveraging Trajectory", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    style_axes(ax1)
    # Panel B: Debt Maturity Schedule (FY26 10-K Note 10)
    mat_yrs = ["FY2027\n(2.90% Notes)", "FY2028", "FY2029\n(Term Loan)", "FY2030", "FY2031", "FY2032\n(3.45% Notes)"]
    mat_amt = [500.0, 0.0, 375.0, 0.0, 0.0, 500.0]
    b_m = ax2.bar(np.arange(6), mat_amt, color=[ORANGE, LTGREY, BLUE, LTGREY, LTGREY, NAVY], width=0.6)
    for b, v in zip(b_m, mat_amt):
        if v > 0:
            ax2.text(b.get_x() + b.get_width()/2, v + 14, f"${v:.0f}M", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(np.arange(6)); ax2.set_xticklabels(mat_yrs, fontsize=7.6)
    ax2.set_ylabel("Principal Maturing ($M)", fontweight="bold", fontsize=9.5)
    ax2.set_ylim(0, 620)
    ax2.set_title("Debt Maturity Wall ($1,375M Principal)", fontweight="bold", fontsize=10.5)
    style_axes(ax2)
    fig.suptitle("Figure 16 - Balance Sheet Deleveraging & Contractual Debt Maturities ($1.5B Revolver Undrawn)", fontweight="bold", fontsize=11.5, y=0.99)
    save_fig(fig, "chart_16_leverage_and_debt_maturity.png", "FactSet FY2026 Form 10-K Note 10 (Debt) & Balance Sheet; internal draft model [ASSUMPTION].")
    manifest_entries.append(("chart_16_leverage_and_debt_maturity.png", "Financial Analysis", "Balance Sheet tab & Note 10 Debt Schedule"))

    # ------------------------------------------------------------------
    # CHART 17: SBC (Expensed), CapEx & D&A Intensity (% of Revenue)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, da_pct, marker="o", lw=2.2, color=NAVY, label="D&A (% of Revenue — Note 7 Amort Step-Down)")
    ax.plot(x, capex_pct, marker="s", lw=2.2, color=TEAL, label="CapEx (% of Revenue — PP&E + Cap. Software)")
    ax.plot(x, sbc_pct, marker="^", lw=2.2, color=ORANGE, ls="--", label="Stock-Based Comp (% of Revenue — Strictly Expensed)")
    ax.axvline(4.5, color="#555555", ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(short_yrs, fontsize=9)
    ax.set_ylabel("% of Total Revenue", fontweight="bold", fontsize=10)
    ax.set_ylim(1.5, 9.0)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_title("Figure 17 - Reinvestment & Non-Cash Intensity: D&A, CapEx & Expensed SBC (% Revenue)", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    save_fig(fig, "chart_17_sbc_and_capex_intensity.png", "FactSet FY2024–FY2026 Form 10-K Note 7 & Note 14; internal draft model [ASSUMPTION].")
    manifest_entries.append(("chart_17_sbc_and_capex_intensity.png", "Financial Analysis", "Income Statement & Cash Flow tabs (D&A, CapEx, SBC)"))

    # ------------------------------------------------------------------
    # CHART 28 (CORE): DCF Sensitivity 5x5 Heatmap (Float-safe fmt='.2f')
    # ------------------------------------------------------------------
    wacc_ax = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(63, 68)]
    g_ax = [float(ws_dcf.cell(62, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(63, 68)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied Share Price ($/sh)"}, linewidths=0.8, linecolor="white", ax=ax,
        annot_kws={"size": 9.5, "weight": "bold"},
    )
    # Highlight center cell (2,2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 28 - DCF Perpetuity Sensitivity Matrix (USD/share; Center = USD 379.84)", fontweight="bold", fontsize=11.2, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF tab (live SUMPRODUCT 5x5 grid; EOY discounting; Base WACC 8.46%, g 2.75%; Current USD 323.12).")
    manifest_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (CORE)", "DCF tab (Live 5x5 Perpetuity Sensitivity)"))

    # ------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # ------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C45"].value)
    pv_tv = float(ws_dcf["C48"].value)
    ev_dcf = float(ws_dcf["C49"].value)
    debt_val = float(ws_dcf["C13"].value)
    cash_val = float(ws_dcf["C16"].value)
    eq_val = float(ws_dcf["C55"].value)

    steps = ["PV of Explicit\nUFCFs (5Y)", "PV of Terminal\nValue (77.9%)", "Implied\nEnterprise Value", "Less: Total\nGross Debt", "Plus: Cash &\nST Investments", "Implied\nEquity Value"]
    vals_wf = [pv_ufcf, pv_tv, ev_dcf, -debt_val, cash_val, eq_val]
    bottoms = [0, pv_ufcf, 0, ev_dcf - debt_val, ev_dcf - debt_val, 0]
    heights = [pv_ufcf, pv_tv, ev_dcf, debt_val, cash_val, eq_val]
    cols_wf = [BLUE, LTBLUE, NAVY, RED, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    b_wf = ax.bar(np.arange(6), heights, bottom=bottoms, color=cols_wf, width=0.58, alpha=0.92)
    for i, (h, bot, raw) in enumerate(zip(heights, bottoms, vals_wf)):
        y_top = bot + h
        lbl = f"${raw:,.0f}M" if raw >= 0 else f"-${abs(raw):,.0f}M"
        ax.text(i, y_top + 250, lbl, ha="center", fontsize=8.8, fontweight="bold", color="#222222")
    ax.text(5, eq_val / 2, f"$379.84/sh\n(35.77M sh)", ha="center", va="center", color="white", fontweight="bold", fontsize=9.2)
    ax.set_xticks(np.arange(6)); ax.set_xticklabels(steps, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("USD Millions ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, ev_dcf * 1.18)
    ax.set_title("Figure 29 - Base Case DCF (Perpetuity Method) Enterprise-to-Equity Value Bridge", fontweight="bold", fontsize=11.5, pad=12)
    style_axes(ax)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal draft DCF tab (EOY discounting, 8.46% WACC, 2.75% g; FY26 BS Gross Debt & Cash).")
    manifest_entries.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF tab (Enterprise-to-Equity Value Bridge)"))

    # ------------------------------------------------------------------
    # CHART 30: Peer Comps Scatter — EBITDA Margin vs EV/LTM EBITDA
    # ------------------------------------------------------------------
    p_tkrs, p_ebm, p_mult = [], [], []
    for r in range(6, 16):
        p_tkrs.append(ws_comps.cell(r, 2).value)
        p_ebm.append(float(ws_comps.cell(r, 8).value) * 100)
        p_mult.append(float(ws_comps.cell(r, 11).value))
    fds_ebm = float(ws_comps.cell(23, 8).value) * 100
    fds_mult = float(ws_comps.cell(23, 11).value)

    fig, ax = plt.subplots(figsize=(8.6, 4.9))
    ax.scatter(p_ebm, p_mult, s=95, color=BLUE, alpha=0.85, edgecolors=NAVY, lw=1.0, label="Financial Data & Analytics Peers (10)")
    ax.scatter([fds_ebm], [fds_mult], s=180, color=RED, marker="*", zorder=5, label=f"FactSet (FDS): {fds_ebm:.1f}% Margin / {fds_mult:.1f}x")
    # Linear regression trendline across 10 peers
    z = np.polyfit(p_ebm, p_mult, 1)
    xs_line = np.linspace(25, 66, 50)
    ax.plot(xs_line, np.poly1d(z)(xs_line), color=GREY, ls="--", lw=1.3, label="Peer Trendline")
    for t, xm, ym in zip(p_tkrs, p_ebm, p_mult):
        dy = 0.65 if t not in ("ICE", "LSEG.L") else -1.1
        ax.text(xm, ym + dy, t, ha="center", fontsize=8.5, fontweight="bold", color="#222222")
    ax.annotate("FDS Discount vs. Peer Trend", xy=(fds_ebm, fds_mult), xytext=(fds_ebm + 7, fds_mult - 2.6),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.8, color=RED, fontweight="bold")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=10)
    ax.set_xlim(23, 68); ax.set_ylim(9, 29)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title("Figure 30 - Financial Data & Analytics Comps: EBITDA Margin vs. EV/EBITDA Valuation", fontweight="bold", fontsize=11.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    style_axes(ax)
    save_fig(fig, "chart_30_comps_margin_vs_multiple.png", "Yahoo Finance peer multiples as of 2026-11-27; Comparable Companies tab.")
    manifest_entries.append(("chart_30_comps_margin_vs_multiple.png", "Valuation Analysis", "Comparable Companies tab (Margin vs Multiple Scatter)"))

    # ------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison (EV/EBITDA & Fwd P/E)
    # ------------------------------------------------------------------
    all_t = p_tkrs + ["FDS"]
    all_ev_eb = p_mult + [fds_mult]
    all_fpe = [float(ws_comps.cell(r, 12).value) for r in range(6, 16)] + [float(ws_comps.cell(23, 12).value)]
    order = np.argsort(all_ev_eb)
    t_ord = [all_t[i] for i in order]
    ev_ord = [all_ev_eb[i] for i in order]
    pe_ord = [all_fpe[i] for i in order]
    med_ev = float(ws_comps.cell(19, 11).value)
    med_pe = float(ws_comps.cell(19, 12).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 5.0), sharey=True)
    y_idx = np.arange(len(t_ord))
    c_bars = [RED if t == "FDS" else BLUE for t in t_ord]
    ax1.barh(y_idx, ev_ord, color=c_bars, height=0.62, alpha=0.9)
    ax1.axvline(med_ev, color=NAVY, ls="--", lw=1.4, label=f"Peer Median: {med_ev:.1f}x")
    for yi, v in zip(y_idx, ev_ord):
        ax1.text(v + 0.35, yi, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax1.set_yticks(y_idx); ax1.set_yticklabels(t_ord, fontweight="bold", fontsize=9)
    ax1.set_xlim(0, 30); ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=9.5)
    ax1.set_title("EV / LTM EBITDA", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    style_axes(ax1)

    ax2.barh(y_idx, pe_ord, color=c_bars, height=0.62, alpha=0.9)
    ax2.axvline(med_pe, color=NAVY, ls="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for yi, v in zip(y_idx, pe_ord):
        ax2.text(v + 0.4, yi, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold")
    ax2.set_xlim(0, 34); ax2.set_xlabel("Forward NTM P/E (x)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Forward P/E (NTM)", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    style_axes(ax2)
    fig.suptitle("Figure 31 - Relative Valuation: FactSet vs. 10 Financial Data & Analytics Peers", fontweight="bold", fontsize=11.5, y=0.99)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance market data as of 2026-11-27; FDS multiples linked to audited model.")
    manifest_entries.append(("chart_31_peer_multiples_comparison.png", "Valuation Analysis", "Comparable Companies tab (Peer Multiples Bar)"))

    # ------------------------------------------------------------------
    # CHART 32 (CORE): Valuation Football Field
    # ------------------------------------------------------------------
    methods = [
        "52-Week Trading Range\n(Cross-Check Only)",
        "Bear / Base / Bull\nScenarios (20/60/20)",
        "Trading Comps\n(13.5x–18.5x FY27E EBITDA)",
        "DCF — Exit Multiple\n(14.0x–17.0x FY31E EBITDA)",
        "DCF — Perpetuity Growth\n(8.46% WACC / 2.75% g)",
        "BLENDED 12M TARGET\n(50% Perp / 25% Exit / 25% Comps)",
    ]
    lows = [
        float(ws_val["B20"].value),
        float(ws_val["E25"].value),
        float(ws_val["B18"].value),
        float(ws_val["B17"].value),
        float(ws_val["B16"].value),
        float(ws_val["B19"].value),
    ]
    mids = [
        curr_px,
        float(ws_val["E28"].value),
        float(ws_val["C18"].value),
        float(ws_val["C17"].value),
        float(ws_val["C16"].value),
        float(ws_val["C19"].value),
    ]
    highs = [
        float(ws_val["D20"].value),
        float(ws_val["E27"].value),
        float(ws_val["D18"].value),
        float(ws_val["D17"].value),
        float(ws_val["D16"].value),
        float(ws_val["D19"].value),
    ]
    ff_colors = [LTGREY, ORANGE, TEAL, BLUE, NAVY, GREEN]

    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    y_ff = np.arange(len(methods))
    for i, (lo, mid, hi, col) in enumerate(zip(lows, mids, highs, ff_colors)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=col, alpha=0.84)
        ax.plot(mid, i, marker="D", color="white", markeredgecolor="#111111", markersize=6.5, zorder=5)
        ax.text(lo - 6, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 6, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(curr_px, color=RED, ls="--", lw=1.8, label=f"Current Price (2026-11-27): ${curr_px:.2f}")
    ax.axvline(target_px, color="#111111", ls="-", lw=2.0, label=f"12M Target Price (BUY): ${target_px:.2f} (+{(target_px/curr_px-1)*100:.1f}%)")
    ax.set_xlim(140, 565)
    ax.set_yticks(y_ff); ax.set_yticklabels(methods, fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold", fontsize=10)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_title("Figure 32 - FactSet (NYSE: FDS) Valuation Football Field Summary", fontweight="bold", fontsize=12, pad=26)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.11), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.4)
    save_fig(fig, "chart_32_valuation_football_field.png", "Internal draft Valuation Summary tab (FDS_Financial_Model_2026-11-30.xlsx); Yahoo Finance closing price 2026-11-27.")
    manifest_entries.append(("chart_32_valuation_football_field.png", "Valuation Analysis (CORE)", "Valuation Summary tab (Football Field)"))

    # ------------------------------------------------------------------
    # Write chart_index.txt & verify all PNGs via Pillow
    # ------------------------------------------------------------------
    lines = [
        "FACTSET RESEARCH SYSTEMS INC. (NYSE: FDS) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 88,
        f"Total Generated Charts: {len(manifest_entries)}",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fn, sec, src) in enumerate(manifest_entries, 1):
        p = CHART_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"  {idx:02d}. {fn:46s} | {sec:26s} | {w_px}x{h_px} ({kb:.0f} KB) | {src}")

    lines += [
        "",
        "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "  - Customer Cohort Retention Curves / CAC Payback: Not disclosed in FactSet SEC Form 10-K filings.",
        "  - Precedent M&A Transactions Multiple Bar: Omitted as standalone valuation assigns 0% weight to M&A takeout.",
        "  - Historical 10-Year Forward P/E Band / Street Consensus Target Distribution: Paid institutional feed (Bloomberg/FactSet Consensus) unavailable without external subscription.",
    ]
    idx_path = CHART_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(manifest_entries)} charts at 300 DPI + wrote {idx_path}")


if __name__ == "__main__":
    main()
