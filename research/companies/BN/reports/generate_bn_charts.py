#!/usr/bin/env python3
"""Institutional 300 DPI Chart Generator for Brookfield Corporation (NYSE: BN) — Task 4.

Generates 22 publication-grade 300 DPI PNG charts directly from the verified Excel model
(BN_Financial_Model_2026-11-30.xlsx, data_only=True), saved yfinance CSVs, and primary
Q3 2026 SEC/Supplemental disclosures, plus chart_index.txt.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
BN_DIR = REPO_ROOT / "research" / "companies" / "BN"
DATA_DIR = BN_DIR / "data"
MODEL_XLSX = BN_DIR / "models" / "BN_Financial_Model_2026-11-30.xlsx"
CHART_DIR = BN_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Color Palette
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.18,
    "text.parse_math": False,
})

NAVY   = "#1F4E79"
BLUE   = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL   = "#008080"
GOLD   = "#C58B2A"
SLATE  = "#595959"
RED    = "#C00000"
GREEN  = "#2E7D32"
GRAY   = "#A6A6A6"
PALE   = "#D9E1F2"

PALETTE_6 = [NAVY, BLUE, TEAL, GOLD, "#7F6000", SLATE]


def load_model_data():
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    summary = json.loads((DATA_DIR / "model_summary.json").read_text())
    return wb, summary


def add_footer(fig, text: str):
    fig.text(0.01, -0.02, text, fontsize=7.5, color="#595959", style="italic")


def save_fig(fig, fname: str):
    p = CHART_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


def main():
    wb, summary = load_model_data()
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_sotp = wb["SOTP Valuation"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    chart_log = []

    def reg(fname: str, title: str, section: str, src: str):
        chart_log.append((fname, title, section, src))

    # Load price CSVs
    def load_px(fn):
        df = pd.read_csv(DATA_DIR / fn, parse_dates=["Date"])
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert(None)
        df = df.set_index("Date").sort_index()
        return df.loc[:"2026-11-27"]

    px_bn   = load_px("bn_price_history.csv")
    px_sp   = load_px("gspc_price_history.csv")
    px_xlf  = load_px("xlf_price_history.csv")
    px_bam  = load_px("bam_price_history.csv")

    # ------------------------------------------------------------------
    # CHART 01: 3-Year Relative Price Performance (Page 1 Figure 1)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    start_3y = "2023-11-27"
    s_bn  = px_bn.loc[start_3y:, "Close"]
    s_sp  = px_sp.loc[start_3y:, "Close"]
    s_xlf = px_xlf.loc[start_3y:, "Close"]
    s_bam = px_bam.loc[start_3y:, "Close"]
    idx_bn  = s_bn / s_bn.iloc[0] * 100
    idx_sp  = s_sp / s_sp.iloc[0] * 100
    idx_xlf = s_xlf / s_xlf.iloc[0] * 100
    idx_bam = s_bam / s_bam.iloc[0] * 100

    ax.plot(idx_bn.index, idx_bn, color=NAVY, lw=2.3, label=f"BN ({idx_bn.iloc[-1]-100:+.1f}%)")
    ax.plot(idx_bam.index, idx_bam, color=TEAL, lw=1.6, ls="--", label=f"BAM ({idx_bam.iloc[-1]-100:+.1f}%)")
    ax.plot(idx_sp.index, idx_sp, color=GOLD, lw=1.6, label=f"S&P 500 ({idx_sp.iloc[-1]-100:+.1f}%)")
    ax.plot(idx_xlf.index, idx_xlf, color=GRAY, lw=1.4, ls=":", label=f"XLF ({idx_xlf.iloc[-1]-100:+.1f}%)")
    ax.axhline(100, color="#999999", lw=0.8, ls="-")
    # Annotate 3:2 split & Just Group close
    split_dt = pd.Timestamp("2025-10-10")
    if split_dt in idx_bn.index or len(idx_bn.loc[split_dt:]) > 0:
        v_sp = idx_bn.loc[split_dt:].iloc[0]
        ax.annotate("3-for-2 Split\n(Oct 2025)", xy=(split_dt, v_sp), xytext=(pd.Timestamp("2025-05-01"), v_sp + 18),
                    arrowprops=dict(arrowstyle="->", color=SLATE, lw=0.9), fontsize=8, fontweight="bold", color=NAVY)
    ax.set_title("Brookfield Corp. (BN) 3-Year Price Performance vs. Benchmarks (Indexed = 100)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_ylabel("Indexed Price (Nov 2023 = 100)", fontsize=9.5)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E0E0E0", fontsize=8.5)
    add_footer(fig, "Source: Yahoo Finance (yfinance) daily closes through 2026-11-27 (post-split adjusted for Oct 9, 2025 3-for-2 stock split).")
    save_fig(fig, "chart_01_stock_price_performance.png")
    reg("chart_01_stock_price_performance.png", "3-Year Relative Stock Price Performance (BN vs. BAM, S&P 500, XLF)", "Page 1 / Executive Summary", "yfinance (2026-11-27)")

    # ------------------------------------------------------------------
    # CHART 02: 52-Week Trading Range & Moving Averages vs Target Price
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    w52 = px_bn.loc["2025-11-27":"2026-11-27"].copy()
    ma50 = px_bn["Close"].rolling(50).mean().loc["2025-11-27":"2026-11-27"]
    ma200 = px_bn["Close"].rolling(200).mean().loc["2025-11-27":"2026-11-27"]
    ax.plot(w52.index, w52["Close"], color=NAVY, lw=2.0, label="BN Daily Close ($41.37)")
    ax.plot(ma50.index, ma50, color=BLUE, lw=1.3, ls="--", label=f"50-Day MA (${ma50.iloc[-1]:.2f})")
    ax.plot(ma200.index, ma200, color=GOLD, lw=1.3, ls="-.", label=f"200-Day MA (${ma200.iloc[-1]:.2f})")
    ax.axhline(52.00, color=GREEN, lw=1.6, ls="--", label="12M Target Price ($52.00, +25.7%)")
    ax.axhspan(35.61, 49.57, color=PALE, alpha=0.25, label="52W Range ($35.61 – $49.57)")
    ax.set_title("BN 52-Week Price Action, Moving Averages & 12-Month Target Price ($/sh)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_ylabel("Share Price (USD, Post-Split)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.set_ylim(32, 56)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    add_footer(fig, "Source: yfinance daily prices (2025-11-27 to 2026-11-27); BN Financial Model (Target Price $52.00).")
    save_fig(fig, "chart_02_stock_52w_trading_range.png")
    reg("chart_02_stock_52w_trading_range.png", "52-Week Trading Range, Moving Averages & 12M Target Price", "Valuation / Market Context", "yfinance & BN Model (2026-11-27)")

    # Helper to pull series from Excel cols B..L excluding LTM stub (cols 2,3,4,5, 7,8,9,10,11,12)
    yr_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    yr_lbls = [ws_rev.cell(5, c).value for c in yr_cols]  # FY2022A..FY2025A, FY2026E..FY2031E

    def row_vals(ws, row, cols=yr_cols, scale=1.0):
        return np.array([(ws.cell(row, c).value or 0.0) / scale for c in cols], dtype=float)

    # ------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Consolidated IFRS Revenue by Segment (Stacked Area)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    seg_rows = [
        (6, "Asset Management"),
        (7, "Infrastructure (BIP)"),
        (8, "Energy & Transition (BEP)"),
        (9, "Private Equity (BBUC)"),
        (10, "Real Estate (BPG)"),
        (11, "Corporate"),
    ]
    y_stack = [row_vals(ws_rev, r, scale=1000.0) for r, _ in seg_rows]
    x = np.arange(len(yr_lbls))
    ax.stackplot(x, y_stack, labels=[n for _, n in seg_rows], colors=PALETTE_6, alpha=0.88)
    tot_rev = row_vals(ws_rev, 12, scale=1000.0)
    ax.plot(x, tot_rev, color="#111111", lw=1.4, marker="o", ms=3.5)
    for xi, tv in zip(x, tot_rev):
        ax.text(xi, tv + 2.2, f"${tv:.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=RED, lw=1.1, ls="--")
    ax.text(3.6, 113, "Forecast [ASSUMPTION] →", fontsize=8, color=RED, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(yr_lbls, rotation=25, fontsize=8.5)
    ax.set_ylabel("Consolidated IFRS Revenue ($ Billions)", fontsize=9.5)
    ax.set_ylim(0, 124)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Consolidated IFRS Revenue by Operating Segment (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", fontsize=8)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Audited FY2022–FY2025 Form 40-F (IFRS 8 Note 22), Q3 2026 Form 6-K, BN Financial Model [ASSUMPTION] FY26E–FY31E.")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    reg("chart_03_revenue_by_product_stacked_area.png", "Consolidated IFRS Revenue by Operating Segment (Stacked Area)", "Financial Analysis (Core)", "FY22–25 40-F & BN Model")

    # ------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Consolidated IFRS Revenue by Geography (Stacked Bar)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    # Aggregate 11 IFRS geographies into 6 clean institutional regions so legend/bars stay crisp
    g_us   = row_vals(ws_rev, 17, scale=1000.0)
    g_can  = row_vals(ws_rev, 18, scale=1000.0)
    g_eur  = row_vals(ws_rev, 19, scale=1000.0) + row_vals(ws_rev, 24, scale=1000.0) + row_vals(ws_rev, 25, scale=1000.0)
    g_lat  = row_vals(ws_rev, 20, scale=1000.0) + row_vals(ws_rev, 23, scale=1000.0)
    g_apac = row_vals(ws_rev, 21, scale=1000.0) + row_vals(ws_rev, 22, scale=1000.0) + row_vals(ws_rev, 26, scale=1000.0)
    g_oth  = row_vals(ws_rev, 27, scale=1000.0)
    geo_series = [
        ("United States", g_us, NAVY),
        ("UK & Europe", g_eur, BLUE),
        ("Canada", g_can, TEAL),
        ("Asia-Pacific (Aus/India/Asia)", g_apac, GOLD),
        ("Latin America (Brazil/Col)", g_lat, "#7F6000"),
        ("Other Regions", g_oth, GRAY),
    ]
    bot = np.zeros(len(yr_lbls))
    for nm, vals, col in geo_series:
        ax.bar(x, vals, bottom=bot, width=0.62, label=nm, color=col, edgecolor="white", lw=0.4)
        bot += vals
    for xi, tv in zip(x, bot):
        ax.text(xi, tv + 1.8, f"${tv:.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=RED, lw=1.1, ls="--")
    ax.set_xticks(x)
    ax.set_xticklabels(yr_lbls, rotation=25, fontsize=8.5)
    ax.set_ylabel("Consolidated IFRS Revenue ($ Billions)", fontsize=9.5)
    ax.set_ylim(0, 124)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Consolidated IFRS Revenue by Geographic Region (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", fontsize=8)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Audited FY2022–FY2025 Form 40-F Note 2(d) Geographic Allocation, Q3 2026 6-K & BN Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    reg("chart_04_revenue_by_geography_stacked_bar.png", "Consolidated IFRS Revenue by Geography (Stacked Bar)", "Financial Analysis (Core)", "FY22–25 40-F & BN Model")

    # ------------------------------------------------------------------
    # CHART 05: Economic Distributable Earnings (DE) by Operating Pillar
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    de_am   = row_vals(ws_is, 26, scale=1000.0)
    de_bws  = row_vals(ws_is, 27, scale=1000.0)
    de_ops  = row_vals(ws_is, 30, scale=1000.0)
    de_cry  = row_vals(ws_is, 34, scale=1000.0) + row_vals(ws_is, 35, scale=1000.0)
    de_corp = row_vals(ws_is, 31, scale=1000.0) + row_vals(ws_is, 32, scale=1000.0)  # negative (Corp + SBC!)
    de_tot  = row_vals(ws_is, 36, scale=1000.0)

    b_pos = np.zeros(len(yr_lbls))
    for nm, vals, col in [
        ("Asset Management (BAM 74% + Direct)", de_am, NAVY),
        ("Wealth Solutions (BWS Insurance)", de_bws, TEAL),
        ("Operating Businesses (BIP/BEP/BBUC/BPG)", de_ops, BLUE),
        ("Realized Carried Interest & Disp. Gains", de_cry, GOLD),
    ]:
        ax.bar(x, vals, bottom=b_pos, width=0.60, label=nm, color=col, edgecolor="white", lw=0.4)
        b_pos += vals
    ax.bar(x, de_corp, width=0.60, label="Corporate Interest, Prefs & Expensed SBC", color=RED, alpha=0.75)
    ax.plot(x, de_tot, color="#111111", lw=2.0, marker="D", ms=4.5, label="Net Economic DE (SBC-Expensed)")
    for xi, tv in zip(x, de_tot):
        ax.text(xi, b_pos[xi] + 0.35, f"${tv:.2f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.axhline(0, color="#333333", lw=0.8)
    ax.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    ax.set_xticks(x)
    ax.set_xticklabels(yr_lbls, rotation=25, fontsize=8.5)
    ax.set_ylabel("Economic Distributable Earnings ($ Billions)", fontsize=9.5)
    ax.set_ylim(-1.8, 15.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Deconsolidated Economic Distributable Earnings by Pillar (Base Case, SBC-Expensed)", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=7.8)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: FY2022–FY2025 Form 40-F, Q3 2026 Supplemental p. 6, BN Financial Model (FY26E–FY31E Base Case [ASSUMPTION], SBC strictly expensed).")
    save_fig(fig, "chart_05_de_growth_by_pillar.png")
    reg("chart_05_de_growth_by_pillar.png", "Deconsolidated Economic Distributable Earnings by Pillar (FY22A–FY31E)", "Financial Analysis", "40-F, Q3'26 Supp. & BN Model")

    # ------------------------------------------------------------------
    # CHART 06: Economic DE vs. Management Reported DE per Diluted Share
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    econ_ps = row_vals(ws_is, 37)
    mgmt_ps = row_vals(ws_is, 39)
    w = 0.36
    ax.bar(x - w/2, econ_ps, width=w, color=NAVY, label="Economic DE / Diluted Share (SBC Expensed)")
    ax.bar(x + w/2, mgmt_ps, width=w, color=LTBLUE, label="Management Reported DE / Share (Pre-SBC)")
    for xi, ev in zip(x, econ_ps):
        ax.text(xi - w/2, ev + 0.12, f"${ev:.2f}", ha="center", va="bottom", fontsize=7.3, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=RED, lw=1.0, ls="--")
    ax.annotate("FY26E–31E CAGR: +15.3%/sh\n(incl. -0.8%/yr buybacks)", xy=(7.5, 4.5), xytext=(4.5, 5.4),
                arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.5, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.3", facecolor=PALE, edgecolor=NAVY, lw=0.7))
    ax.set_xticks(x)
    ax.set_xticklabels(yr_lbls, rotation=25, fontsize=8.5)
    ax.set_ylabel("Distributable Earnings per Diluted Share ($)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax.set_ylim(0, 6.6)
    ax.set_title("Economic DE vs. Management Reported DE per Post-Split Share (FY2022A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: BN Financial Model (Income Statement Rows 37 & 39); post-split 3-for-2 diluted share basis.")
    save_fig(fig, "chart_06_de_per_share_bridge.png")
    reg("chart_06_de_per_share_bridge.png", "Economic DE vs. Management Reported DE per Diluted Share", "Financial Analysis", "BN Financial Model")

    # ------------------------------------------------------------------
    # CHART 07: BAM Fee-Bearing Capital Composition ($681.8B, Q3 2026)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    strats = ["Credit\n($341.4B)", "Infrastructure\n($112.9B)", "Real Estate\n($104.2B)", "Energy &\nTransition\n($70.7B)", "Private\nEquity\n($52.6B)"]
    lt_priv = np.array([105.8, 50.1, 73.8, 39.9, 44.1])
    perp    = np.array([155.9, 62.8, 30.4, 30.8, 8.5])
    liq     = np.array([79.7, 0.0, 0.0, 0.0, 0.0])
    xs = np.arange(len(strats))
    ax.bar(xs, lt_priv, width=0.55, color=NAVY, label="Long-Term Private Funds ($313.7B, 46%)")
    ax.bar(xs, perp, bottom=lt_priv, width=0.55, color=TEAL, label="Perpetual Strategies ($288.4B, 42%)")
    ax.bar(xs, liq, bottom=lt_priv+perp, width=0.55, color=GOLD, label="Liquid Strategies ($79.7B, 12%)")
    totals_s = lt_priv + perp + liq
    for xi, tv in zip(xs, totals_s):
        ax.text(xi, tv + 6, f"${tv:.1f}B\n({tv/681.8*100:.1f}%)", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(xs)
    ax.set_xticklabels(strats, fontsize=8.8)
    ax.set_ylabel("Fee-Bearing Capital ($ Billions)", fontsize=9.5)
    ax.set_ylim(0, 405)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("BAM Fee-Bearing Capital ($681.8B) by Strategy & Capital Duration (Sep 30, 2026)", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Q3 2026 Form 6-K Interim Report p. 36 & Q3 2026 Supplemental p. 12. 88% of FBC is long-term or perpetual capital.")
    save_fig(fig, "chart_07_bam_fbc_composition.png")
    reg("chart_07_bam_fbc_composition.png", "BAM Fee-Bearing Capital ($681.8B) by Strategy & Duration", "Company 101 / Asset Management", "Q3 2026 6-K p. 36")

    # ------------------------------------------------------------------
    # CHART 08: BAM Fee-Bearing Capital & Fee-Related Earnings Scaling
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    fbc_v = row_vals(ws_rev, 34)  # $B
    fre_v = row_vals(ws_rev, 35, scale=1000.0)  # $B
    ax1.bar(x, fbc_v, width=0.58, color=PALE, edgecolor=NAVY, lw=0.8, label="Fee-Bearing Capital ($B, Left)")
    ax1.set_ylabel("Fee-Bearing Capital ($ Billions)", color=NAVY, fontsize=9.5)
    ax1.set_ylim(0, 1550)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax2 = ax1.twinx()
    ax2.plot(x, fre_v, color=TEAL, lw=2.4, marker="o", ms=5, label="BAM Total FRE ($B, Right)")
    ax2.set_ylabel("BAM Fee-Related Earnings (100% Basis, $B)", color=TEAL, fontsize=9.5)
    ax2.set_ylim(0, 8.0)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    for xi, fv in zip(x, fre_v):
        ax2.text(xi, fv + 0.25, f"${fv:.2f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)
    ax1.axvline(3.5, color=RED, lw=1.0, ls="--")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_lbls, rotation=25, fontsize=8.5)
    ax1.set_title("BAM Fee-Bearing Capital ($B) & Fee-Related Earnings ($B) Trajectory (FY22A–FY31E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Q3 2026 Supplemental p. 12 ($68B shadow FBC = ~$680M embedded fees); BN Financial Model Base Case [ASSUMPTION].")
    save_fig(fig, "chart_08_bam_fre_scaling.png")
    reg("chart_08_bam_fre_scaling.png", "BAM Fee-Bearing Capital & Fee-Related Earnings Trajectory", "Asset Management", "Q3'26 Supp. & BN Model")

    # ------------------------------------------------------------------
    # CHART 09: Carried Interest Engine (Accumulated Unrealized vs Realized Ramp)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    acc_gross = row_vals(ws_rev, 37, scale=1000.0)
    acc_net   = row_vals(ws_rev, 38, scale=1000.0)
    real_cry  = row_vals(ws_is, 34, scale=1000.0)
    ax1.bar(x - 0.18, acc_gross, width=0.35, color=PALE, edgecolor=NAVY, lw=0.7, label="Gross Accumulated Unrealized Carry ($B)")
    ax1.bar(x + 0.18, acc_net, width=0.35, color=NAVY, label="BN Share Net Accumulated Carry ($B)")
    ax1.set_ylabel("Accumulated Unrealized Carry ($B)", color=NAVY, fontsize=9.5)
    ax1.set_ylim(0, 24)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax2 = ax1.twinx()
    ax2.plot(x, real_cry, color=GOLD, lw=2.5, marker="s", ms=5, label="Realized Carried Interest, Net ($B, Right)")
    ax2.axhline(2.706, color=RED, lw=1.2, ls=":", label="Current Annualized Net Target Carry ($2.71B)")
    ax2.set_ylabel("Realized Carried Interest, Net ($B)", color=GOLD, fontsize=9.5)
    ax2.set_ylim(0, 3.4)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    for xi, rv in zip(x, real_cry):
        ax2.text(xi, rv + 0.10, f"${rv:.2f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color="#8B5A00")
    ax1.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_lbls, rotation=25, fontsize=8.5)
    ax1.set_title("Carried Interest Monetization Flywheel: Accumulated Unrealized vs. Realized Net Carry", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=7.6)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Q3 2026 Supplemental pp. 13–14 ($265.9B carry-eligible capital); Base Case reaches 78% of current net target carry by FY31E [ASSUMPTION].")
    save_fig(fig, "chart_09_carried_interest_engine.png")
    reg("chart_09_carried_interest_engine.png", "Carried Interest Engine: Accumulated Unrealized vs. Realized Ramp", "Asset Management", "Q3'26 Supp. & BN Model")

    # ------------------------------------------------------------------
    # CHART 10: Wealth Solutions (BWS) Insurance Assets & DE Scaling
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    ins_a = row_vals(ws_rev, 36)  # $B
    bws_de = row_vals(ws_is, 27, scale=1000.0)  # $B
    ax1.bar(x, ins_a, width=0.56, color=TEAL, alpha=0.82, label="Total Insurance Assets ($B, Left)")
    ax1.set_ylabel("Total Insurance Assets ($ Billions)", color=TEAL, fontsize=9.5)
    ax1.set_ylim(0, 460)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    for xi, av in zip(x, ins_a):
        ax1.text(xi, av + 8, f"${av:.0f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=TEAL)
    ax2 = ax1.twinx()
    ax2.plot(x, bws_de, color=NAVY, lw=2.4, marker="o", ms=5, label="BWS Distributable Earnings ($B, Right)")
    ax2.set_ylabel("BWS Distributable Earnings ($ Billions)", color=NAVY, fontsize=9.5)
    ax2.set_ylim(0, 5.2)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax1.annotate("Just Group Closed\nApr 2026 ($189B Assets)", xy=(4, 195), xytext=(1.3, 305),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0), fontsize=8, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.3", facecolor=PALE, edgecolor=NAVY, lw=0.7))
    ax1.axvline(3.5, color=RED, lw=1.0, ls="--")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_lbls, rotation=25, fontsize=8.5)
    ax1.set_title("Brookfield Wealth Solutions (BWS): Insurance Float & Distributable Earnings Growth", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Q3 2026 Interim Report p. 41, 2026 Investor Day (targets ~$400B/$5B by 2031), BN Base Case Model [ASSUMPTION].")
    save_fig(fig, "chart_10_bws_insurance_scaling.png")
    reg("chart_10_bws_insurance_scaling.png", "Wealth Solutions (BWS) Insurance Assets & Distributable Earnings", "Wealth Solutions", "Q3'26 6-K, IR Day & BN Model")

    # ------------------------------------------------------------------
    # CHART 11: BPG Real Estate Disaggregation & Institutional Haircuts
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    bpg_cats = ["Super Core\n(34 Assets, 95.2% Occ)", "Core Plus\n(56 Assets, 95.6% Occ)", "Value Add\n(44 Assets, Trans.)", "N.A. Residential\n(59k Lots)", "BPG Corp Debt\n& Perp. Prefs", "NET BPG\nEQUITY"]
    bpg_mgmt = [19.79, 8.99, 4.05, 2.68, -7.69, 27.81]
    bpg_ifrs = [19.79, 8.99, 4.05, 1.36, -7.69, 26.49]
    bpg_inst = [17.81, 7.19, 2.63, 1.80, -7.69, 21.74]
    xb = np.arange(len(bpg_cats))
    bw = 0.27
    ax.bar(xb - bw, bpg_mgmt, width=bw, color=PALE, edgecolor=NAVY, lw=0.6, label="Mgmt Blended ($27.8B)")
    ax.bar(xb, bpg_ifrs, width=bw, color=LTBLUE, label="IFRS Equity ($26.5B)")
    ax.bar(xb + bw, bpg_inst, width=bw, color=NAVY, label="Institutional Hair-Cut SOTP ($21.7B, -18% vs IFRS)")
    haircuts = ["-10%", "-20%", "-35%", "-33% vs Mgmt", "100% Ded.", "-22% vs Mgmt"]
    for xi, iv, hc in zip(xb, bpg_inst, haircuts):
        ypos = max(bpg_mgmt[xi], iv) + 0.7 if iv > 0 else iv - 1.9
        ax.text(xi, ypos, f"${iv:.1f}B\n({hc})", ha="center", va="bottom" if iv > 0 else "top", fontsize=7.5, fontweight="bold", color=NAVY if iv > 0 else RED)
    ax.axhline(0, color="#333333", lw=0.9)
    ax.set_xticks(xb)
    ax.set_xticklabels(bpg_cats, fontsize=8.2)
    ax.set_ylabel("Equity Value ($ Billions)", fontsize=9.5)
    ax.set_ylim(-11.5, 33)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Brookfield Property Group (BPG): Disaggregated Real Estate Book Value vs. Institutional Haircuts", fontsize=10.6, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Q3 2026 Supplemental pp. 22–25; BN Financial Model SOTP Valuation tab [ASSUMPTION].")
    save_fig(fig, "chart_11_bpg_real_estate_portfolio.png")
    reg("chart_11_bpg_real_estate_portfolio.png", "BPG Real Estate Disaggregation & Tiered Institutional Haircuts", "Operating Businesses / SOTP", "Q3'26 Supp. & BN Model")

    # ------------------------------------------------------------------
    # CHART 12: Corporate Recourse vs Non-Recourse Debt & Maturity Wall
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.1), gridspec_kw={"width_ratios": [1.0, 1.25]})
    # Left: Recourse vs Non-Recourse Stacked
    cats_d = ["Corporate\nRecourse\n($16.1B)", "Subsidiary\nNon-Recourse\n($21.3B)", "Property-Specific\nNon-Recourse\n($244.8B)"]
    vals_d = [16.056, 21.250, 244.763]
    cols_d = [RED, BLUE, GRAY]
    bars = ax1.bar(cats_d, vals_d, color=cols_d, width=0.55)
    for b, v in zip(bars, vals_d):
        ax1.text(b.get_x() + b.get_width()/2, v + 5, f"${v:.1f}B\n({v/282.069*100:.1f}%)", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_title("Consolidated Debt ($282.1B):\nOnly 5.7% Has Recourse to BN", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Debt Balance ($ Billions)", fontsize=9)
    ax1.set_ylim(0, 290)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Right: Corporate Term Debt Maturity Wall (Q3 2026 Supplemental p. 9)
    mat_yrs = ["2026", "2027", "2028", "2029", "2030", "2031+"]
    mat_v   = [0.0, 0.351, 1.050, 1.000, 0.750, 11.694]
    bars2 = ax2.bar(mat_yrs, mat_v, color=[NAVY]*5 + [TEAL], width=0.55)
    for b, v in zip(bars2, mat_v):
        ax2.text(b.get_x() + b.get_width()/2, v + 0.25, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_title("Corporate Term Debt Maturity Wall ($14.8B)\nAvg Term: 14 Yrs | Avg Rate: 4.8% Fixed", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Maturities ($ Billions)", fontsize=9)
    ax2.set_ylim(0, 14.2)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax2.grid(True, axis="y")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    plt.tight_layout()
    add_footer(fig, "Source: Q3 2026 Form 6-K Interim Report p. 50 & Q3 2026 Supplemental p. 9 (as of Sep 30, 2026). Excludes $1.2B commercial paper backed by 2031 revolver.")
    save_fig(fig, "chart_12_recourse_vs_nonrecourse_debt.png")
    reg("chart_12_recourse_vs_nonrecourse_debt.png", "Consolidated Recourse vs. Non-Recourse Debt & Corporate Maturity Wall", "Capital Structure / Balance Sheet", "Q3 2026 6-K & Supplemental")

    # ------------------------------------------------------------------
    # CHART 13: Deployable Capital & Core Liquidity ($206.6B)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.1))
    dep_lbls = ["YE 2025\n($187.5B)", "Q3 2026\n($206.6B)"]
    corp_liq = np.array([5.943, 5.402])
    aff_liq  = np.array([76.693 - 5.943, 92.362 - 5.402])  # Affiliate cash + credit lines
    uncalled = np.array([110.855, 114.261])
    xd = np.arange(2)
    ax.barh(xd, corp_liq, height=0.48, color=NAVY, label="Corporate Core Liquidity ($5.4B)")
    ax.barh(xd, aff_liq, left=corp_liq, height=0.48, color=TEAL, label="Affiliate Cash, Fin. Assets & Credit Lines ($87.0B)")
    ax.barh(xd, uncalled, left=corp_liq+aff_liq, height=0.48, color=GOLD, label="Third-Party Uncalled Private Fund Commitments ($114.3B)")
    for i, tot in enumerate(corp_liq + aff_liq + uncalled):
        ax.text(tot + 2.5, i, f"${tot:.1f}B", va="center", ha="left", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_yticks(xd)
    ax.set_yticklabels(dep_lbls, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Deployable Capital ($ Billions)", fontsize=9.5)
    ax.set_xlim(0, 238)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Group-Wide Deployable Capital & Core Liquidity ($206.6B as of Sep 30, 2026)", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax.grid(True, axis="x")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Q3 2026 Supplemental p. 9 (as of Dec 31, 2025 and Sep 30, 2026).")
    save_fig(fig, "chart_13_deployable_capital_liquidity.png")
    reg("chart_13_deployable_capital_liquidity.png", "Group-Wide Deployable Capital & Core Liquidity ($206.6B)", "Capital Structure / Liquidity", "Q3 2026 Supplemental p. 9")

    # ------------------------------------------------------------------
    # CHART 14: IFRS Net Income to Economic DE Reconciliation Bridge (LTM Q3'26)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    # Bridge from Q3'26 Supplemental p. 10 (LTM Q3'26, $B):
    # NI Parent ($2.514B) + D&A at BN share ($2.514B) + FV & Other ($2.216B) - Def Tax ($0.301B) - WC/Disp ($0.540B) = Mgmt DE ($6.403B) - Expensed SBC ($0.163B) = Econ DE ($6.240B)
    steps = ["IFRS Net Inc.\n(BN Parent)", "+ D&A\n(BN Share)", "+ Non-Cash\nFV Marks", "- Def. Tax &\nDisp. Gains", "- Working Cap.\n& Other", "Mgmt DE\n(Reported)", "- Expensed\nSBC", "Economic DE\n(DCF Basis)"]
    deltas = [2.514, 2.514, 2.216, -0.420, -0.421, 6.403, -0.163, 6.240]
    is_tot_b = [True, False, False, False, False, True, False, True]
    run = 0.0
    for i, (lbl, d, tot_flag) in enumerate(zip(steps, deltas, is_tot_b)):
        if tot_flag:
            col = NAVY if i == 7 else (SLATE if i == 0 else LTBLUE)
            ax.bar(i, d, color=col, width=0.58)
            ax.text(i, d + 0.15, f"${d:.2f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
            run = d
        else:
            bot = run if d >= 0 else run + d
            col = TEAL if d >= 0 else RED
            ax.bar(i, abs(d), bottom=bot, color=col, width=0.58, alpha=0.85)
            ax.text(i, bot + abs(d) + 0.15, f"{d:+.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=col)
            run += d
    ax.set_xticks(range(len(steps)))
    ax.set_xticklabels(steps, fontsize=8)
    ax.set_ylabel("LTM Q3 2026 Earnings ($ Billions)", fontsize=9.5)
    ax.set_ylim(0, 8.4)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("GAAP/IFRS vs. Economic Earnings: LTM Q3 2026 Net Income to Economic DE Bridge", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Q3 2026 Supplemental p. 10 & p. 36 Endnotes 3 & 7; Economic DE strictly expenses $163M SBC ($119M BN Corp + $44M BAM share).")
    save_fig(fig, "chart_14_ifrs_vs_economic_earnings.png")
    reg("chart_14_ifrs_vs_economic_earnings.png", "IFRS Net Income to Economic Distributable Earnings Bridge (LTM Q3'26)", "Financial Analysis", "Q3'26 Supp. & BN Model")

    # ------------------------------------------------------------------
    # CHART 15: Capital Returned to Shareholders & Diluted Share Count
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.2))
    cap_yrs = ["LTM Q3'22", "LTM Q3'23", "LTM Q3'24", "LTM Q3'25", "LTM Q3'26"]
    divs = np.array([0.862, 0.550, 0.479, 0.537, 0.618])
    bbk  = np.array([0.539, 0.737, 0.963, 1.041, 0.912])
    sh_c = np.array([2412.3, 2382.3, 2376.8, 2367.8, 2356.2])
    xc = np.arange(len(cap_yrs))
    ax1.bar(xc, divs, width=0.52, color=NAVY, label="Common Share Dividends ($B)")
    ax1.bar(xc, bbk, bottom=divs, width=0.52, color=TEAL, label="Common Share Repurchases ($B)")
    for i, tot in enumerate(divs + bbk):
        ax1.text(i, tot + 0.05, f"${tot:.2f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Regular Capital Returned ($B, excl. BAM Spin)", color=NAVY, fontsize=9.2)
    ax1.set_ylim(0, 2.15)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax2 = ax1.twinx()
    ax2.plot(xc, sh_c, color=GOLD, lw=2.4, marker="o", ms=5.5, label="Fully Diluted Shares (Post-Split M, Right)")
    ax2.set_ylabel("Fully Diluted Shares (Millions)", color="#8B5A00", fontsize=9.2)
    ax2.set_ylim(2310, 2445)
    ax1.set_xticks(xc)
    ax1.set_xticklabels(cap_yrs, fontsize=8.8)
    ax1.set_title("Capital Return Discipline: Dividends, Opportunistic Buybacks & Share Reduction", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Q3 2026 Supplemental p. 5 & p. 29 (excludes $13.1B BAM 25% special distribution in Dec 2022); post-split 3-for-2 share basis.")
    save_fig(fig, "chart_15_capital_allocation_buybacks.png")
    reg("chart_15_capital_allocation_buybacks.png", "Capital Returned to Common Shareholders & Diluted Share Count", "Capital Allocation", "Q3 2026 Supplemental pp. 5, 29")

    # ------------------------------------------------------------------
    # CHART 16: Institutional SOTP Valuation Waterfall Bridge ($/share)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    sh = float(ws_dcf["C13"].value)  # 2356.2
    wf_items = [
        ("BAM\n(74% Net)", float(ws_sotp["C7"].value)/sh, False, NAVY),
        ("Carried Int.\n(Acc+5x Tgt)", (float(ws_sotp["C8"].value)+float(ws_sotp["C9"].value))/sh, False, BLUE),
        ("Direct Inv.\n(-10% Disc.)", float(ws_sotp["C10"].value)/sh, False, LTBLUE),
        ("Wealth Sol.\n(11.5x DOE)", float(ws_sotp["C13"].value)/sh, False, TEAL),
        ("BIP/BEP/BBUC\n& Other MTM", (float(ws_sotp["C16"].value)+float(ws_sotp["C17"].value)+float(ws_sotp["C18"].value)+float(ws_sotp["C24"].value))/sh, False, GOLD),
        ("BPG Real Est.\n(-18% IFRS)", (float(ws_sotp["C19"].value)+float(ws_sotp["C20"].value)+float(ws_sotp["C21"].value)+float(ws_sotp["C22"].value)+float(ws_sotp["C23"].value))/sh, False, "#7F6000"),
        ("Corp Recourse\nDebt/Pref/WC", float(ws_sotp["C31"].value)/sh, False, RED),
        ("Intrinsic NAV\n(0% Disc.)", float(ws_sotp["C33"].value), True, SLATE),
        ("-10% HoldCo\nDiscount", float(ws_sotp["C34"].value)/sh, False, "#D9534F"),
        ("Inst. SOTP\nTarget/Sh", float(ws_sotp["C35"].value), True, GREEN),
    ]
    run = 0.0
    for i, (lbl, val, is_t, col) in enumerate(wf_items):
        if is_t:
            ax.bar(i, val, color=col, width=0.60)
            ax.text(i, val + 1.2, f"${val:.2f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=col)
            run = val
        else:
            bot = run if val >= 0 else run + val
            ax.bar(i, abs(val), bottom=bot, color=col, width=0.60, alpha=0.88)
            ax.text(i, bot + abs(val) + 1.1, f"{val:+.2f}" if i > 0 else f"${val:.2f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=col)
            run += val
    ax.axhline(41.37, color="#111111", lw=1.4, ls="--", label="Current Price ($41.37)")
    ax.set_xticks(range(len(wf_items)))
    ax.set_xticklabels([x[0] for x in wf_items], fontsize=7.6)
    ax.set_ylabel("Value per Diluted Share (USD)", fontsize=9.5)
    ax.set_ylim(0, 76)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Institutional Sum-of-the-Parts (SOTP) Valuation Waterfall Bridge ($ per Share)", fontsize=11.2, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: BN Financial Model (SOTP Valuation tab); live 2026-11-27 affiliate closes; 2,356.2M diluted shares. Zero double-counting across BAM/BWS/BBUC.")
    save_fig(fig, "chart_16_sotp_waterfall_nav.png")
    reg("chart_16_sotp_waterfall_nav.png", "Institutional SOTP Valuation Waterfall Bridge ($/share)", "Valuation Analysis", "BN Financial Model (SOTP)")

    # ------------------------------------------------------------------
    # CHART 17: Management Live Plan Value vs Institutional SOTP vs Market
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    bars_lbl = ["Mgmt Live\nPlan Value\n(Zero Haircuts)", "Institutional\nIntrinsic NAV\n(0% HoldCo Disc.)", "Institutional\nSOTP Base\n(10% HoldCo Disc.)", "Blended 12M\nTarget Price\n(Buy Rating)", "Current Market\nPrice\n(2026-11-27)"]
    bars_val = [float(ws_sotp["D33"].value), float(ws_sotp["C33"].value), float(ws_sotp["C35"].value), float(ws_val["C16"].value), float(ws_dcf["C8"].value)]
    bars_col = [PALE, BLUE, TEAL, GREEN, NAVY]
    b = ax.bar(bars_lbl, bars_val, color=bars_col, width=0.52, edgecolor=NAVY, lw=0.7)
    for rect, v in zip(b, bars_val):
        diff = (v / 41.37 - 1) * 100
        tag = f"${v:.2f}\n({diff:+.1f}%)" if v != 41.37 else f"${v:.2f}\n(Market)"
        ax.text(rect.get_x() + rect.get_width()/2, v + 1.3, tag, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("Value per Post-Split Share (USD)", fontsize=9.5)
    ax.set_ylim(0, 82)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Bridging the Valuation Gap: Mgmt Plan Value ($70.12) vs. Institutional SOTP ($52.23) vs. Market ($41.37)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: BN Financial Model (SOTP & Valuation Summary tabs); institutional haircuts cut -$12.08/sh before 10% HoldCo discount (-$5.80/sh).")
    save_fig(fig, "chart_17_plan_value_vs_inst_sotp.png")
    reg("chart_17_plan_value_vs_inst_sotp.png", "Management Live Plan Value vs. Institutional SOTP vs. Market Price", "Valuation Analysis", "BN Financial Model")

    # ------------------------------------------------------------------
    # CHART 18: HoldCo / Conglomerate Discount Sensitivity Curve
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.1))
    nav0 = float(ws_sotp["C33"].value)  # 58.03
    discs = np.linspace(0, 35, 71)
    imp_px = nav0 * (1 - discs / 100.0)
    ax.plot(discs, imp_px, color=NAVY, lw=2.4, label="Implied BN Share Price ($)")
    ax.axhline(41.37, color=RED, lw=1.4, ls="--", label="Current Market Price ($41.37 → 28.7% Implied Discount)")
    ax.axvline(10.0, color=GREEN, lw=1.5, ls="--", label="Base Target HoldCo Discount (10.0% → $52.23)")
    ax.scatter([0, 10, 20, 28.7], [nav0, nav0*0.9, nav0*0.8, 41.37], color=[TEAL, GREEN, GOLD, RED], s=60, zorder=5)
    for d_pt, p_pt, lbl in [(0, nav0, f"0% Bull\n${nav0:.2f}"), (10, nav0*0.9, f"10% Base\n${nav0*0.9:.2f}"), (20, nav0*0.8, f"20% Bear\n${nav0*0.8:.2f}"), (28.7, 41.37, "Current\n28.7% ($41.37)")]:
        ax.annotate(lbl, xy=(d_pt, p_pt), xytext=(d_pt + 1.0, p_pt + 2.5 if d_pt < 25 else p_pt - 5.2), fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xlabel("Applied HoldCo / Conglomerate Discount to Institutional SOTP NAV (%)", fontsize=9.5)
    ax.set_ylabel("Implied Share Price (USD)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylim(34, 65)
    ax.set_xlim(-1, 36)
    ax.set_title("HoldCo Discount Sensitivity: Every 500 bps Compression Unlocks +$2.90/Share (+7.0%)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.2)
    ax.grid(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: BN Financial Model (SOTP Valuation tab); Institutional Intrinsic NAV (0% discount) = $58.03/sh.")
    save_fig(fig, "chart_18_holdco_discount_sensitivity.png")
    reg("chart_18_holdco_discount_sensitivity.png", "HoldCo / Conglomerate Discount Sensitivity Analysis", "Valuation Analysis", "BN Financial Model")

    # ------------------------------------------------------------------
    # CHART 19: Bear / Base / Bull Economic DE Trajectory vs Investor Day
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    f_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    bear_de = [summary["bear"]["econ_de"][y]/1000.0 for y in f_yrs]
    base_de = [summary["base"]["econ_de"][y]/1000.0 for y in f_yrs]
    bull_de = [summary["bull"]["econ_de"][y]/1000.0 for y in f_yrs]
    xf = np.arange(len(f_yrs))
    ax.fill_between(xf, bear_de, bull_de, color=PALE, alpha=0.45, label="Bear–Bull Scenario Envelope")
    ax.plot(xf, bull_de, color=TEAL, lw=2.0, ls="--", marker="^", ms=5, label=f"Bull Case (${bull_de[-1]:.1f}B FY31E → $65.63)")
    ax.plot(xf, base_de, color=NAVY, lw=2.6, marker="o", ms=5.5, label=f"Base Case (${base_de[-1]:.1f}B FY31E → $52.00)")
    ax.plot(xf, bear_de, color=RED, lw=2.0, ls=":", marker="v", ms=5, label=f"Bear Case (${bear_de[-1]:.1f}B FY31E → $40.04)")
    ax.scatter([5], [16.8], color=GOLD, s=90, marker="*", zorder=6, label="Mgmt 2026 Investor Day Target ($16.8B FY31E)")
    for yi, col in [(bull_de[-1], TEAL), (base_de[-1], NAVY), (bear_de[-1], RED)]:
        ax.text(5.08, yi, f"${yi:.1f}B", va="center", ha="left", fontsize=8.5, fontweight="bold", color=col)
    ax.text(5.08, 16.8, "$16.8B (Mgmt)", va="center", ha="left", fontsize=8, fontweight="bold", color="#8B5A00")
    ax.set_xticks(xf)
    ax.set_xticklabels(f_yrs, fontsize=8.8)
    ax.set_xlim(-0.2, 5.7)
    ax.set_ylim(5, 18.5)
    ax.set_ylabel("Economic Distributable Earnings ($ Billions)", fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Bear / Base / Bull Economic DE Scenarios vs. 2026 Investor Day Target ($B)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8)
    ax.grid(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: BN Financial Model (Live Case 1/2/3 Toggle, SBC-expensed) & 2026 Investor Day Presentation ($16.8B total DE target by 2031).")
    save_fig(fig, "chart_19_scenario_comparison_de.png")
    reg("chart_19_scenario_comparison_de.png", "Bear / Base / Bull Economic DE Trajectory vs. 2026 Investor Day Target", "Scenario Analysis", "BN Model & 2026 IR Day")

    # ------------------------------------------------------------------
    # CHART 20: Peer Comps Multiples — Forward P/E (NTM P/DE) Benchmarking
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    p_tkrs, p_fpe = [], []
    for r in range(6, 14):
        p_tkrs.append(ws_comp.cell(r, 2).value)
        p_fpe.append(float(ws_comp.cell(r, 6).value))
    p_tkrs.append("BN\n(Econ. DE)")
    p_fpe.append(float(ws_comp.cell(19, 6).value))
    order = np.argsort(p_fpe)
    p_tkrs = [p_tkrs[i] for i in order]
    p_fpe  = [p_fpe[i] for i in order]
    cols_p = [GREEN if "BN" in t else (TEAL if t == "BAM" else (NAVY if t in ("APO", "KKR", "BX") else LTBLUE)) for t in p_tkrs]
    bars = ax.bar(p_tkrs, p_fpe, color=cols_p, width=0.58, edgecolor="#333333", lw=0.5)
    med_pe = float(ws_comp["F16"].value)
    ax.axhline(med_pe, color=RED, lw=1.5, ls="--", label=f"8-Peer Median: {med_pe:.1f}x")
    for b, v in zip(bars, p_fpe):
        ax.text(b.get_x() + b.get_width()/2, v + 0.45, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_ylabel("Forward P/E (NTM P/Economic DE for BN)", fontsize=9.5)
    ax.set_ylim(0, 29)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}x"))
    ax.set_title("Alt-Manager & Financial HoldCo Peer Multiples: BN (12.9x) Trades at Half BAM's Multiple (25.0x)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: yfinance live market snapshot (2026-11-27/30); BN FY2027E Economic DE/sh = $3.22 (SBC strictly expensed).")
    save_fig(fig, "chart_20_peer_comps_multiples.png")
    reg("chart_20_peer_comps_multiples.png", "Alt-Manager & HoldCo Peer Forward P/E (NTM P/DE) Comparison", "Valuation / Comps", "yfinance & BN Model")

    # ------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Two-Way Sensitivity Heatmap (Ke x g)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.6))
    g_hdrs  = [f"{ws_dcf.cell(45, c).value*100:.2f}%" for c in range(3, 8)]
    ke_hdrs = [f"{ws_dcf.cell(r, 2).value*100:.2f}%" for r in range(46, 51)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(46, 51)])
    annot = np.array([[f"${v:.2f}" for v in row] for row in mat])
    sns.heatmap(mat, annot=annot, fmt="", cmap="YlGnBu", cbar_kws={"label": "Implied Share Price (USD)"},
                xticklabels=g_hdrs, yticklabels=ke_hdrs, linewidths=1.0, linecolor="white",
                annot_kws={"fontsize": 9.5, "fontweight": "bold"}, ax=ax)
    # Highlight Base center cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.6))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("Cost of Equity Discount Rate (Ke)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_title("Equity-Level Economic DE DCF 5×5 Sensitivity: Implied Share Price ($)\n(Red Box = Base Case $53.08 at Ke = 11.56%, g = 3.00% | Current Price = $41.37)", fontsize=10.6, fontweight="bold", color=NAVY, pad=10)
    add_footer(fig, "Source: BN Financial Model (DCF tab, live SUMPRODUCT 5×5 matrix; EOY t=1..5 discounting; SBC strictly expensed).")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    reg("chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Sensitivity Heatmap (Cost of Equity Ke vs. Terminal Growth g)", "Valuation Analysis (Core)", "BN Financial Model (DCF)")

    # ------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field Horizontal Bar Chart
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    ff_rows = [
        ("52-Week Trading Range\n(NYSE: BN)",              float(ws_val["D11"].value), float(ws_val["E11"].value), None, GRAY),
        ("Alt-Manager Comps\n(NTM P/DE, 20% Wt)",          float(ws_val["D8"].value),  float(ws_val["E8"].value),  float(ws_val["C8"].value), LTBLUE),
        ("Equity-Level DE DCF\n(Perpetuity, 35% Wt)",      float(ws_val["D7"].value),  float(ws_val["E7"].value),  float(ws_val["C7"].value), BLUE),
        ("Equity-Level DE DCF\n(Exit Multiple Cross-Chk)", float(ws_val["D9"].value),  float(ws_val["E9"].value),  float(ws_val["C9"].value), "#4A86B8"),
        ("Institutional SOTP NAV\n(Post-Disc, 45% Wt)",    float(ws_val["D6"].value),  float(ws_val["E6"].value),  float(ws_val["C6"].value), TEAL),
        ("Bear / Base / Bull\nScenario Range",             40.04, 65.63, 51.80, GOLD),
        ("Mgmt Live Plan Value\n(Zero Haircuts, Memo)",    float(ws_sotp["C33"].value), float(ws_sotp["D33"].value), float(ws_sotp["D33"].value), PALE),
    ]
    y_pos = np.arange(len(ff_rows))
    for i, (lbl, lo, hi, mid, col) in enumerate(ff_rows):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, edgecolor=NAVY, lw=0.7, alpha=0.90)
        if mid is not None:
            ax.scatter([mid], [i], color=NAVY, s=42, zorder=5)
        ax.text(lo - 0.7, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.2, fontweight="bold", color=SLATE)
        ax.text(hi + 0.7, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.axvline(41.37, color=RED, lw=1.8, ls="--", label="Current Price: $41.37 (2026-11-27)")
    ax.axvline(52.00, color=GREEN, lw=2.0, ls="-", label="12M Target Price: $52.00 (+25.7%, Buy)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.6, fontweight="bold")
    ax.set_xlabel("Implied Share Price (USD, Post-Split)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(28, 79)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Brookfield Corporation (NYSE: BN) — Valuation Football Field Summary ($/Share)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.grid(True, axis="x")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: BN Financial Model (Valuation Summary, SOTP Valuation, DCF, Comps tabs); Base Target = $52.00 (45% SOTP / 35% DCF / 20% Comps).")
    save_fig(fig, "chart_32_valuation_football_field.png")
    reg("chart_32_valuation_football_field.png", "Valuation Football Field Horizontal Summary Chart", "Valuation Analysis (Core)", "BN Financial Model")

    # Write chart_index.txt
    idx_lines = [
        "BROOKFIELD CORPORATION (NYSE: BN) — INSTITUTIONAL CHART INDEX (TASK 4)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Charts Generated: {len(chart_log)} (All 4 Core Priority Charts Included: chart_03, chart_04, chart_28, chart_32)",
        "=" * 95,
        f"{'Fig':<4} | {'Filename':<44} | {'Title':<55} | {'Source'}",
        "-" * 95,
    ]
    for i, (fn, title, sec, src) in enumerate(chart_log, 1):
        idx_lines.append(f"Fig {i:02d} | {fn:<44} | {title:<55} | {src}")
    idx_lines += [
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION COMPLIANCE):",
        "- SaaS/Customer Cohort Retention & LTV/CAC charts: Not applicable to diversified alternative asset manager / insurer / real-asset holding company.",
        "- Precedent M&A Transaction Multiples chart: Omitted (0% valuation weight; BN is an acquirer, not a realistic near-term takeover target).",
        "- Quarterly Sub-Asset-Class Real Estate Tenant Concentration: Not disaggregated in Form 40-F/6-K; Super Core/Core Plus/Value Add equity & occupancy charted in chart_11.",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"Generated {len(chart_log)} charts at 300 DPI in {CHART_DIR} and wrote chart_index.txt.")


if __name__ == "__main__":
    main()
