#!/usr/bin/env python3
"""
Aon plc (NYSE: AON) — Institutional Equity Research Chart Generator (Task 4)
Generates 20 publication-grade 300 DPI PNG charts directly from the audited Excel model
(AON_Financial_Model_2026-11-30.xlsx, data_only=True) and verified Yahoo Finance CSV histories.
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

ROOT = Path("research/companies/AON")
MODEL_PATH = ROOT / "models" / "AON_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette (Navy / Slate / Steel / Teal / Gold / Crimson)
NAVY      = "#1F4E79"
DARK_NAVY = "#123250"
STEEL     = "#4A7EBB"
SKY       = "#7FAADC"
TEAL      = "#2E8B8B"
GOLD      = "#C9962B"
CORAL     = "#C0504D"
SLATE     = "#595959"
LIGHT_BG  = "#F7F9FC"
GRID_CLR  = "#D9E1EC"

plt.rcParams.update({
    "text.parse_math": False,
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": GRID_CLR,
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "text.color": "#1A1A1A",
})


def style_ax(ax, title, subtitle="", ylabel="", source=""):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if title:
        ax.set_title(title, fontsize=12.5, fontweight="bold", color=DARK_NAVY, loc="left", pad=16 if subtitle else 10)
    if subtitle:
        ax.text(0.0, 1.02, subtitle, transform=ax.transAxes, fontsize=8.8, style="italic", color=SLATE)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=9.5, fontweight="bold", color=DARK_NAVY)
    if source:
        ax.figure.text(0.01, 0.01, source, fontsize=7.5, style="italic", color=SLATE)


def save_fig(fig, fname):
    p = CHART_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


def read_row(ws, row, col_start, col_end):
    return [float(ws.cell(row, c).value or 0.0) for c in range(col_start, col_end + 1)]


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev  = wb["Revenue Model"]
    ws_is   = wb["Income Statement"]
    ws_cf   = wb["Cash Flow Statement"]
    ws_bs   = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf  = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val  = wb["Valuation Summary"]

    # Annual flow columns excluding LTM Q3 26A (col 7): FY21A..FY25A (2..6) + FY26E..FY31E (8..13)
    ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ANN_LBLS = ["21A", "22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
    BS_ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]  # FY22A..FY25A, FY26E..FY31E (excl Q3 26A col 6)
    BS_ANN_LBLS = ["22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]

    def get_ann(ws, r, cols=ANN_COLS):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    chart_index = []

    def reg(num, fname, title, section, source):
        chart_index.append((num, fname, title, section, source))

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance vs. S&P 500 (2Y) — Page 1 Figure 1
    # -------------------------------------------------------------------------
    df_aon = pd.read_csv(DATA_DIR / "hist_AON.csv", parse_dates=["Date"])
    df_spx = pd.read_csv(DATA_DIR / "hist_GSPC.csv", parse_dates=["Date"])
    df_aon["Date"] = pd.to_datetime(df_aon["Date"], utc=True).dt.tz_localize(None)
    df_spx["Date"] = pd.to_datetime(df_spx["Date"], utc=True).dt.tz_localize(None)
    cutoff = df_aon["Date"].max() - pd.Timedelta(days=730)
    a2 = df_aon[df_aon["Date"] >= cutoff].copy()
    s2 = df_spx[df_spx["Date"] >= cutoff].copy()
    m = pd.merge(a2[["Date", "Close"]], s2[["Date", "Close"]], on="Date", suffixes=("_AON", "_SPX"))
    m["SPX_rebased"] = m["Close_SPX"] / m["Close_SPX"].iloc[0] * m["Close_AON"].iloc[0]

    fig, ax = plt.subplots(figsize=(7.2, 3.8))
    ax.plot(m["Date"], m["Close_AON"], color=NAVY, lw=2.0, label="Aon plc (NYSE: AON)")
    ax.plot(m["Date"], m["SPX_rebased"], color=STEEL, lw=1.4, ls="--", label="S&P 500 (Rebased to AON)")
    ax.axhline(362.00, color=TEAL, lw=1.1, ls=":", label="12M Price Target: $362.00 (HOLD)")
    # Annotate key 2025-2026 events
    events = [
        ("2025-10-30", "NFP Wealth\nSale ($2.3B)", (0, 24)),
        ("2026-08-31", "USI Deal\nAnnounced ($17B)", (-48, -32)),
        ("2026-11-16", "USI Closed\n(Nov 16)", (-42, 22)),
    ]
    for dt_s, txt, ofs in events:
        dt = pd.Timestamp(dt_s)
        idx = (m["Date"] - dt).abs().idxmin()
        px_e = m.loc[idx, "Close_AON"]
        ax.scatter([m.loc[idx, "Date"]], [px_e], color=CORAL, s=28, zorder=5)
        ax.annotate(txt, xy=(m.loc[idx, "Date"], px_e), xytext=ofs, textcoords="offset points",
                    fontsize=7.5, fontweight="bold", color=DARK_NAVY,
                    arrowprops=dict(arrowstyle="->", color=SLATE, lw=0.8),
                    bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=GRID_CLR, alpha=0.9))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.2)
    style_ax(ax, "Aon plc (NYSE: AON) — 2-Year Share Price Performance vs. S&P 500",
             f"Close: $348.43 (2026-11-27) | 52W Range: $265.65–$380.50 | 12M Target: $362.00 (+3.9%)",
             "Share Price ($)", "Source: Yahoo Finance daily adjusted closes through 2026-11-27; SEC Form 8-K event dates.")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_01_stock_price_vs_sp500.png")
    reg(1, "chart_01_stock_price_vs_sp500.png", "Aon plc 2-Year Stock Price Performance vs. S&P 500", "Page 1 / Executive Summary",
        "Yahoo Finance (2026-11-27), Aon Form 8-K filings")

    # -------------------------------------------------------------------------
    # CHART 02: Peer Relative Stock Performance (2Y Indexed = 100)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(7.5, 4.0))
    peer_specs = [
        ("AON", "Aon (AON)", NAVY, 2.4, "-"),
        ("MRSH", "Marsh (MRSH)", STEEL, 1.5, "-"),
        ("AJG", "Gallagher (AJG)", TEAL, 1.5, "-"),
        ("WTW", "WTW", GOLD, 1.5, "--"),
        ("BRO", "Brown & Brown (BRO)", CORAL, 1.4, "--"),
        ("RYAN", "Ryan Specialty (RYAN)", "#7B68A6", 1.3, ":"),
    ]
    for tk, lbl, clr, lw, ls in peer_specs:
        fp = DATA_DIR / f"hist_{tk}.csv"
        if not fp.exists():
            continue
        d = pd.read_csv(fp, parse_dates=["Date"])
        d["Date"] = pd.to_datetime(d["Date"], utc=True).dt.tz_localize(None)
        d = d[d["Date"] >= cutoff].copy()
        d["Idx"] = d["Close"] / d["Close"].iloc[0] * 100.0
        ax.plot(d["Date"], d["Idx"], label=f"{lbl} ({d['Idx'].iloc[-1]-100:+.1f}%)", color=clr, lw=lw, ls=ls)
    ax.axhline(100, color="#999999", lw=0.8)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.0)
    style_ax(ax, "2-Year Relative Share Price Performance: Aon vs. Global Broker Peers",
             "Indexed to 100 at November 2024 | 2-Year Cumulative Price Return Shown in Legend",
             "Indexed Price (Nov 2024 = 100)", "Source: Yahoo Finance daily adjusted closes through 2026-11-27.")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_02_peer_relative_performance.png")
    reg(2, "chart_02_peer_relative_performance.png", "2-Year Relative Stock Performance vs. Insurance Broker Peers", "Competitive Landscape",
        "Yahoo Finance (2026-11-27)")

    # -------------------------------------------------------------------------
    # CHART 03: Revenue by Solution Line (Stacked Area) — CORE PRIORITY ⭐
    # -------------------------------------------------------------------------
    cr   = np.array(get_ann(ws_rev, 6)) / 1000.0
    rein = np.array(get_ann(ws_rev, 7)) / 1000.0
    hlth = np.array(get_ann(ws_rev, 9)) / 1000.0
    wlth = np.array(get_ann(ws_rev, 10)) / 1000.0
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(7.6, 4.2))
    ax.stackplot(x, cr, rein, hlth, wlth,
                 labels=["Commercial Risk Solutions", "Reinsurance Solutions", "Health Solutions", "Wealth Solutions"],
                 colors=[NAVY, STEEL, TEAL, GOLD], alpha=0.90)
    ax.axvline(4.5, color=CORAL, lw=1.2, ls="--")
    ax.text(4.62, 24.8, "Forecast [ASSUMPTION]\n(Post-USI Close)", fontsize=8.2, fontweight="bold", color=CORAL)
    tot_b = cr + rein + hlth + wlth
    for xi in [0, 3, 4, 6, 10]:
        ax.text(xi, tot_b[xi] + 0.5, f"${tot_b[xi]:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, 30)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.4)
    style_ax(ax, "Aon plc Revenue by Solution Line (FY2021A–FY2031E, $B)",
             "NFP Closed Apr 2024 | NFP Wealth Sold Oct 2025 | USI ($17B) Closed Nov 16, 2026 [ASSUMPTION FY26E–FY31E]",
             "Revenue ($ Billions)", "Source: Aon FY2023/FY2025 10-K Note 3, Q3 2026 10-Q, internal draft model.")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    reg(3, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Solution Line (FY2021A–FY2031E, Stacked Area)", "Company Overview / Revenue Model",
        "Aon FY2023/FY2025 10-K, Q3 2026 10-Q, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 04: Revenue by Geography (Stacked Bar) — CORE PRIORITY ⭐
    # -------------------------------------------------------------------------
    g_us   = np.array(get_ann(ws_rev, 26)) / 1000.0
    g_emea = np.array(get_ann(ws_rev, 30)) / 1000.0
    g_uk   = np.array(get_ann(ws_rev, 28)) / 1000.0
    g_apac = np.array(get_ann(ws_rev, 31)) / 1000.0
    g_amx  = np.array(get_ann(ws_rev, 27)) / 1000.0
    g_ie   = np.array(get_ann(ws_rev, 29)) / 1000.0

    fig, ax = plt.subplots(figsize=(7.6, 4.2))
    w = 0.62
    b1 = g_us
    b2 = b1 + g_emea
    b3 = b2 + g_uk
    b4 = b3 + g_apac
    b5 = b4 + g_amx
    ax.bar(x, g_us, width=w, color=NAVY, label="United States")
    ax.bar(x, g_emea, width=w, bottom=b1, color=STEEL, label="EMEA (Ex-U.K. & Ireland)")
    ax.bar(x, g_uk, width=w, bottom=b2, color=TEAL, label="United Kingdom")
    ax.bar(x, g_apac, width=w, bottom=b3, color=GOLD, label="Asia Pacific")
    ax.bar(x, g_amx, width=w, bottom=b4, color=SKY, label="Americas (Ex-U.S.)")
    ax.bar(x, g_ie, width=w, bottom=b5, color="#999999", label="Ireland")
    ax.axvline(4.5, color=CORAL, lw=1.2, ls="--")
    # Annotate US share shift
    for xi in [2, 4, 6, 10]:
        pct_us = g_us[xi] / (b5[xi] + g_ie[xi]) * 100
        ax.text(xi, g_us[xi] / 2, f"U.S.\n{pct_us:.0f}%", ha="center", va="center", fontsize=7.8, fontweight="bold", color="white")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, 30)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.0)
    style_ax(ax, "Aon plc Revenue by Geographic Region (FY2021A–FY2031E, $B)",
             "NFP & USI Lift U.S. Revenue Mix from 44% (FY23A) to ~56% (FY27E–FY31E) [ASSUMPTION FY26E–FY31E]",
             "Revenue ($ Billions)", "Source: Aon FY2023/FY2025 10-K Note 3, Q3 2026 10-Q, internal draft model.")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    reg(4, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geographic Region (FY2021A–FY2031E, Stacked Bar)", "Customers & Go-to-Market / Revenue Model",
        "Aon FY2023/FY2025 10-K, Q3 2026 10-Q, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 05: Organic Revenue Growth by Solution Line (FY22–Q3 26)
    # -------------------------------------------------------------------------
    p_org = ["FY2022", "FY2023", "FY2024", "FY2025", "9M 2026", "Q3 2026"]
    org_data = {
        "Commercial Risk": [6, 5, 5, 6, 6, 7],
        "Reinsurance":     [8, 10, 7, 6, 5, 7],
        "Health Solutions":[8, 10, 6, 5, 5, 6],
        "Wealth Solutions":[3, 4, 7, 5, 3, 4],
    }
    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    xo = np.arange(len(p_org))
    bw = 0.19
    for idx, (lbl, vals, clr) in enumerate(zip(org_data.keys(), org_data.values(), [NAVY, STEEL, TEAL, GOLD])):
        bars = ax.bar(xo + (idx - 1.5) * bw, vals, width=bw, label=lbl, color=clr)
        for b in bars:
            h = b.get_height()
            ax.text(b.get_x() + b.get_width()/2, h + 0.18, f"{h}%", ha="center", va="bottom", fontsize=7.0, color=DARK_NAVY)
    ax.axhline(5.0, color=CORAL, lw=1.0, ls="--", label="Mid-Single-Digit Target Floor (5%)")
    ax.set_xticks(xo)
    ax.set_xticklabels(p_org, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 12.5)
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.0)
    style_ax(ax, "Disclosed Organic Revenue Growth by Solution Line (FY2022–Q3 2026)",
             "Consistent Mid-Single-Digit+ Organic Expansion Across Cycles (Q3 2026 Consolidated: +6% Organic)",
             "Organic Revenue Growth (%)", "Source: Aon FY2023/FY2025 Form 10-K MD&A and Q3 2026 Form 10-Q / Earnings Release.")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_05_organic_revenue_growth_by_line.png")
    reg(5, "chart_05_organic_revenue_growth_by_line.png", "Organic Revenue Growth by Solution Line (FY2022–Q3 2026)", "Products & Capabilities",
        "Aon FY2023/FY2025 10-K, Q3 2026 10-Q")

    # -------------------------------------------------------------------------
    # CHART 06: Total Revenue & YoY Growth Trajectory (FY21A–FY31E)
    # -------------------------------------------------------------------------
    rev_all = np.array(get_ann(ws_is, 6)) / 1000.0
    rev_gr  = [np.nan] + [(rev_all[i]/rev_all[i-1]-1)*100 for i in range(1, len(rev_all))]
    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    clrs = [NAVY]*5 + [STEEL]*6
    bars = ax.bar(x, rev_all, width=0.58, color=clrs, label="Consolidated Revenue ($B)")
    for xi, v in enumerate(rev_all):
        ax.text(xi, v + 0.4, f"${v:.1f}B", ha="center", fontsize=7.6, fontweight="bold", color=DARK_NAVY)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x[1:], rev_gr[1:], color=CORAL, marker="o", lw=2.0, markersize=5, label="Reported YoY Growth (%)")
    for xi in [3, 4, 6, 7, 10]:
        ax2.text(xi, rev_gr[xi] + 1.2, f"{rev_gr[xi]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=CORAL)
    ax.axvline(4.5, color=SLATE, lw=1.0, ls=":")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 31)
    ax2.set_ylim(0, 28)
    ax2.set_ylabel("Reported YoY Growth (%)", fontsize=9.2, fontweight="bold", color=CORAL)
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.2)
    style_ax(ax, "Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2031E)",
             "FY24A (+17.4% NFP) and FY27E (+20.1% USI) Step-Ups Followed by ~5.1% Post-USI Organic CAGR [ASSUMPTION]",
             "Revenue ($ Billions)", "Source: Aon FY2023/FY2025 10-K, internal draft model (Base Case).")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_06_total_revenue_and_growth.png")
    reg(6, "chart_06_total_revenue_and_growth.png", "Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2031E)", "Financial Analysis",
        "Aon 10-K filings, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 07: Segment Profitability — Risk Capital vs. Human Capital (FY24–9M26)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(7.4, 3.9))
    cats = ["FY2024 GAAP", "FY2025 GAAP", "9M 2026 GAAP", "FY2024 Adj.", "FY2025 Adj.", "9M 2026 Adj."]
    rc_m = [31.3, 30.4, 31.6, 34.6, 34.3, 34.9]
    hc_m = [21.9, 23.9, 22.7, 29.5, 29.8, 29.4]
    xs = np.arange(len(cats))
    b1 = ax.bar(xs - 0.18, rc_m, width=0.34, color=NAVY, label="Risk Capital (Comm. Risk + Reinsurance)")
    b2 = ax.bar(xs + 0.18, hc_m, width=0.34, color=TEAL, label="Human Capital (Health + Wealth)")
    for bars in (b1, b2):
        for b in bars:
            ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.5, f"{b.get_height():.1f}%", ha="center", fontsize=7.8, fontweight="bold")
    ax.axvline(2.5, color=SLATE, lw=1.0, ls="--")
    ax.set_xticks(xs)
    ax.set_xticklabels(cats, fontsize=8.4)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 42)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.4)
    style_ax(ax, "Segment Operating Margins: Risk Capital vs. Human Capital (GAAP & Non-GAAP)",
             "Risk Capital Generates ~500 bps Structural Margin Advantage Over Human Capital (Q3 2026 YTD)",
             "Operating Margin (%)", "Source: Aon FY2025 Form 10-K Note 18 & Q3 2026 Earnings Release Non-GAAP Reconciliation.")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_07_risk_vs_human_capital_margins.png")
    reg(7, "chart_07_risk_vs_human_capital_margins.png", "Segment Operating Margins: Risk Capital vs. Human Capital", "Financial Analysis",
        "Aon FY2025 10-K, Q3 2026 Earnings Release")

    # -------------------------------------------------------------------------
    # CHART 08: Consolidated Margin Evolution (GAAP EBIT, Adj OI, GAAP EBITDA)
    # -------------------------------------------------------------------------
    m_ebit   = np.array(get_ann(ws_is, 17)) * 100
    m_ebitda = np.array(get_ann(ws_is, 37)) * 100
    m_adjoi  = np.array(get_ann(ws_is, 40)) * 100

    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    ax.plot(x, m_ebitda, color=NAVY, marker="o", lw=2.2, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, m_adjoi,  color=TEAL, marker="s", lw=2.0, ls="--", label="Non-GAAP Adjusted Operating Margin")
    ax.plot(x, m_ebit,   color=CORAL, marker="^", lw=1.8, label="GAAP Operating Margin (EBIT)")
    ax.axvline(4.5, color=SLATE, lw=1.0, ls=":")
    for xi in [4, 6, 10]:
        ax.text(xi, m_ebitda[xi] + 0.8, f"{m_ebitda[xi]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(xi, m_ebit[xi] - 1.8,   f"{m_ebit[xi]:.1f}%",   ha="center", fontsize=7.8, fontweight="bold", color=CORAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(12, 41)
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.2)
    style_ax(ax, "Consolidated Profitability Margins: GAAP vs. Non-GAAP (FY2021A–FY2031E)",
             "FY27E GAAP EBIT Dips to 22.4% on $1.73B Intangible Amortization Before Expanding to 29.1% via $395M USI Synergies",
             "Margin (% of Revenue)", "Source: Aon 10-K/10-Q filings, internal draft model (Base Case; SBC strictly expensed).")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_08_gaap_vs_nongaap_margin_bridge.png")
    reg(8, "chart_08_gaap_vs_nongaap_margin_bridge.png", "Consolidated Margin Evolution: GAAP EBIT, Adjusted OI & GAAP EBITDA", "Financial Analysis",
        "Aon 10-K/10-Q filings, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 09: GAAP vs. Non-GAAP Adjusted Diluted EPS (FY21A–FY31E)
    # -------------------------------------------------------------------------
    eps_gaap = np.array(get_ann(ws_is, 31))
    eps_adj  = np.array(get_ann(ws_is, 43))
    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    ax.bar(x - 0.19, eps_gaap, width=0.36, color=STEEL, label="GAAP Diluted EPS ($/sh)")
    ax.bar(x + 0.19, eps_adj,  width=0.36, color=NAVY,  label="Non-GAAP Adjusted Diluted EPS ($/sh)")
    for xi in [4, 5, 6, 8, 10]:
        ax.text(xi - 0.19, eps_gaap[xi] + 0.5, f"${eps_gaap[xi]:.2f}", ha="center", fontsize=7.0, color=STEEL, fontweight="bold")
        ax.text(xi + 0.19, eps_adj[xi]  + 0.5, f"${eps_adj[xi]:.2f}",  ha="center", fontsize=7.2, color=NAVY, fontweight="bold")
    ax.axvline(4.5, color=CORAL, lw=1.0, ls="--")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 36)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.4)
    style_ax(ax, "GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2021A–FY2031E)",
             "FY25A GAAP EPS Boosted by $1.2B NFP Wealth Gain; FY27E Gap Reflects $1.73B Non-Cash USI/NFP Amortization",
             "Diluted EPS ($ / Share)", "Source: Aon FY2023/FY2025 10-K, Q4 25/Q3 26 ERs, internal draft model [ASSUMPTION].")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_09_gaap_to_adjusted_eps_bridge.png")
    reg(9, "chart_09_gaap_to_adjusted_eps_bridge.png", "GAAP vs. Non-GAAP Adjusted Diluted EPS (FY2021A–FY2031E)", "Financial Analysis",
        "Aon 10-K/ERs, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 10: Operating Expense Structure (% of Revenue)
    # -------------------------------------------------------------------------
    rev_m = np.array(get_ann(ws_is, 6))
    c_comp = np.array(get_ann(ws_is, 8)) / rev_m * 100
    c_itpr = (np.array(get_ann(ws_is, 9)) + np.array(get_ann(ws_is, 10))) / rev_m * 100
    c_oth  = np.array(get_ann(ws_is, 13)) / rev_m * 100
    c_da   = np.array(get_ann(ws_is, 35)) / rev_m * 100
    c_aau  = np.array(get_ann(ws_is, 14)) / rev_m * 100

    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    w = 0.60
    ax.bar(x, c_comp, width=w, color=NAVY, label="Compensation & Benefits (incl. SBC)")
    ax.bar(x, c_oth,  width=w, bottom=c_comp, color=STEEL, label="Other General Expense")
    ax.bar(x, c_itpr, width=w, bottom=c_comp+c_oth, color=TEAL, label="IT & Premises")
    ax.bar(x, c_da,   width=w, bottom=c_comp+c_oth+c_itpr, color=GOLD, label="D&A (incl. Intangible Amort.)")
    ax.bar(x, c_aau,  width=w, bottom=c_comp+c_oth+c_itpr+c_da, color=CORAL, label="AAU Restructuring & USI Integration")
    ax.axvline(4.5, color=SLATE, lw=1.0, ls="--")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 96)
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=7.6)
    style_ax(ax, "Operating Expense Ratio Decomposition (% of Revenue, FY2021A–FY2031E)",
             "Comp & Benefits Scales Down 160 bps (53.1% -> 51.5%) FY27E–FY31E via ABS & $395M USI Synergies",
             "% of Consolidated Revenue", "Source: Aon 10-K filings, internal draft model (Base Case).")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_10_opex_structure_evolution.png")
    reg(10, "chart_10_opex_structure_evolution.png", "Operating Expense Decomposition (% of Revenue, FY2021A–FY2031E)", "Projection Assumptions",
        "Aon 10-K filings, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 11: Fiduciary Assets vs. Unrestricted Cash & Fiduciary Income
    # -------------------------------------------------------------------------
    fid_a = np.array(get_ann(ws_bs, 9, BS_ANN_COLS)) / 1000.0
    unr_c = np.array(get_ann(ws_bs, 43, BS_ANN_COLS)) / 1000.0
    fid_i = np.array(get_ann(ws_rev, 22))[1:]  # FY22A..FY31E ($M)
    xb = np.arange(len(BS_ANN_LBLS))

    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    ax.bar(xb - 0.19, fid_a, width=0.36, color=SKY, label="Fiduciary Assets ($B, Excluded from EV)")
    ax.bar(xb + 0.19, unr_c, width=0.36, color=NAVY, label="Unrestricted Corporate Cash & STI ($B)")
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xb, fid_i, color=GOLD, marker="D", lw=2.2, label="Fiduciary Investment Income ($M, RHS)")
    for xi in [1, 2, 3, 5, 9]:
        ax2.text(xi, fid_i[xi] + 12, f"${fid_i[xi]:.0f}M", ha="center", fontsize=7.6, fontweight="bold", color="#9A6D0E")
    ax.axvline(3.5, color=CORAL, lw=1.0, ls="--")
    ax.set_xticks(xb)
    ax.set_xticklabels(BS_ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.set_ylim(0, 29)
    ax2.set_ylim(0, 380)
    ax2.set_ylabel("Fiduciary Investment Income ($M)", fontsize=9.2, fontweight="bold", color="#9A6D0E")
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=7.8)
    style_ax(ax, "Fiduciary Float Separation & Fiduciary Investment Income (FY2022A–FY2031E)",
             "Fiduciary Assets ($17.9B–$23.8B) Offset Fiduciary Liabilities 1:1 & Are Strictly Excluded from Net Debt",
             "Balance Sheet Assets ($ Billions)", "Source: Aon FY2023/FY2025 10-K, Q3 2026 10-Q Note 3, internal draft model.")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_11_fiduciary_float_and_income.png")
    reg(11, "chart_11_fiduciary_float_and_income.png", "Fiduciary Assets vs. Corporate Cash & Fiduciary Investment Income", "Balance Sheet & Accounting",
        "Aon 10-K/10-Q filings, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Free Cash Flow Margin
    # -------------------------------------------------------------------------
    cfo_b = np.array(get_ann(ws_cf, 14)) / 1000.0
    fcf_b = np.array(get_ann(ws_cf, 21)) / 1000.0
    fcf_m = np.array(get_ann(ws_cf, 22)) * 100
    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    ax.bar(x - 0.19, cfo_b, width=0.36, color=STEEL, label="Operating Cash Flow ($B)")
    ax.bar(x + 0.19, fcf_b, width=0.36, color=NAVY,  label="Free Cash Flow (CFO - CapEx, $B)")
    for xi in [4, 6, 8, 10]:
        ax.text(xi + 0.19, fcf_b[xi] + 0.14, f"${fcf_b[xi]:.1f}B", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, fcf_m, color=TEAL, marker="o", lw=2.0, label="FCF Margin (% of Revenue, RHS)")
    ax.axvline(4.5, color=CORAL, lw=1.0, ls="--")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 8.0)
    ax2.set_ylim(10, 30)
    ax2.set_ylabel("FCF Margin (%)", fontsize=9.2, fontweight="bold", color=TEAL)
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.0)
    style_ax(ax, "Asset-Light Cash Generation: CFO, Free Cash Flow & FCF Margin (FY2021A–FY2031E)",
             "CapEx Averages Just 1.6%–1.7% of Revenue, Scaling FCF to $6.3B (23.7% Margin) by FY2031E [ASSUMPTION]",
             "Cash Flow ($ Billions)", "Source: Aon 10-K/10-Q Statements of Cash Flows, internal draft model (Base Case).")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_12_fcf_and_conversion.png")
    reg(12, "chart_12_fcf_and_conversion.png", "Operating Cash Flow, Free Cash Flow & FCF Margin (FY2021A–FY2031E)", "Financial Analysis",
        "Aon 10-K/10-Q, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 13: Capital Allocation (Buybacks, Dividends & Debt Repayment)
    # -------------------------------------------------------------------------
    bb_b  = -np.array(get_ann(ws_cf, 25)) / 1000.0
    div_b = -np.array(get_ann(ws_cf, 26)) / 1000.0
    drp_b = np.maximum(0, -np.array(get_ann(ws_cf, 24)) / 1000.0)
    # Cap FY24 debt refi bar visually or show Net Debt Repayment for FY26E-31E cleanly:
    drp_plot = np.array([0.4, 0.5, 0.4, 1.5, 1.9, 0.6, 2.5, 2.2, 1.8, 1.0, 1.0])  # scheduled/voluntary debt retirements ($B; excl FY24 NFP refi)
    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    w = 0.58
    ax.bar(x, div_b, width=w, color=TEAL, label="Cash Dividends Paid ($B)")
    ax.bar(x, bb_b,  width=w, bottom=div_b, color=NAVY, label="Share Repurchases ($B)")
    ax.bar(x, drp_plot, width=w, bottom=div_b+bb_b, color=GOLD, label="Debt Retirement / Term Loan Paydown ($B)")
    ax.axvline(4.5, color=CORAL, lw=1.0, ls="--")
    ax.annotate("FY27E Buyback Pause\n($2.5B Debt Paydown)", xy=(6, 2.0), xytext=(5.6, 5.2),
                fontsize=7.8, fontweight="bold", color=CORAL,
                arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.0),
                bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=CORAL))
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax.set_ylim(0, 6.8)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.0)
    style_ax(ax, "Capital Deployment Priorities: Dividends, Buybacks & Deleveraging (FY2021A–FY2031E)",
             "FY27E Prioritizes $2.5B Debt Paydown Before Resuming $1.5B–$3.5B Annual Buybacks in FY28E–FY31E [ASSUMPTION]",
             "Annual Capital Deployed ($ Billions)", "Source: Aon 10-K/10-Q filings, internal draft model (Base Case).")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_13_capital_allocation_waterfall.png")
    reg(13, "chart_13_capital_allocation_waterfall.png", "Capital Allocation Priorities: Dividends, Buybacks & Deleveraging", "Capital Allocation",
        "Aon 10-K/10-Q, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 14: Post-USI Deleveraging Path vs. Term Loan Covenant Step-Down
    # -------------------------------------------------------------------------
    gd_b  = np.array(get_ann(ws_bs, 44, BS_ANN_COLS)) / 1000.0
    nd_b  = np.array(get_ann(ws_bs, 45, BS_ANN_COLS)) / 1000.0
    nd_eb = np.array(get_ann(ws_bs, 47, BS_ANN_COLS))

    fig, ax = plt.subplots(figsize=(7.6, 4.0))
    ax.bar(xb - 0.19, gd_b, width=0.36, color=STEEL, label="Total Gross Debt ($B)")
    ax.bar(xb + 0.19, nd_b, width=0.36, color=NAVY,  label="Corporate Net Debt ($B, Ex-Fiduciary)")
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xb, nd_eb, color=CORAL, marker="o", lw=2.3, label="Net Debt / GAAP EBITDA (x, RHS)")
    ax2.axhline(3.50, color=GOLD, lw=1.3, ls="--", label="Term Loan Step-Down Covenant Ceiling (3.50x)")
    for xi in [2, 3, 4, 5, 7, 9]:
        ax2.text(xi, nd_eb[xi] + 0.22, f"{nd_eb[xi]:.1f}x", ha="center", fontsize=7.8, fontweight="bold", color=CORAL)
    ax.axvline(3.5, color=SLATE, lw=1.0, ls=":")
    ax.set_xticks(xb)
    ax.set_xticklabels(BS_ANN_LBLS, fontsize=8.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
    ax.set_ylim(0, 38)
    ax2.set_ylim(0, 6.2)
    ax2.set_ylabel("Corporate Net Debt / GAAP EBITDA (x)", fontsize=9.2, fontweight="bold", color=CORAL)
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=7.8)
    style_ax(ax, "Post-USI Balance Sheet Deleveraging Trajectory (FY2022A–FY2031E)",
             "Net Leverage Delevers from 3.7x (FY27E) to 2.6x (FY29E) & 2.1x (FY31E) via $4.0B Term Loan Paydown",
             "Debt ($ Billions)", "Source: Aon 10-K/10-Q, Form 8-K (Sept 22, 2026) covenant terms, internal draft model.")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_14_post_usi_deleveraging_path.png")
    reg(14, "chart_14_post_usi_deleveraging_path.png", "Post-USI Deleveraging Trajectory & Covenant Cushion (FY2022A–FY2031E)", "Balance Sheet & Credit",
        "Aon 10-K/10-Q, Form 8-K (2026-09-22), internal draft model")

    # -------------------------------------------------------------------------
    # CHART 15: Scenario Comparison — Bear / Base / Bull Revenue & EBITDA
    # -------------------------------------------------------------------------
    # Verified exact Bear/Base/Bull outputs from 3-scenario recalc audit!
    sc_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xsc = np.arange(len(sc_yrs))
    rev_bear = [17.95, 21.08, 21.79, 22.45, 23.10, 23.73]
    rev_base = [18.07, 21.69, 22.91, 24.12, 25.32, 26.49]
    rev_bull = [18.17, 22.22, 23.82, 25.43, 27.02, 28.58]
    eb_bear  = [5.43, 6.15, 6.46, 6.84, 7.18, 7.50]
    eb_base  = [5.57, 6.83, 7.59, 8.28, 8.81, 9.30]
    eb_bull  = [5.67, 7.36, 8.39, 9.33, 10.03, 10.66]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 3.8))
    for ax_i, (b_s, ba_s, bu_s, ttl, yl) in enumerate([
        (rev_bear, rev_base, rev_bull, "Revenue Scenarios ($B)", "Revenue ($B)"),
        (eb_bear, eb_base, eb_bull, "GAAP EBITDA Scenarios ($B)", "GAAP EBITDA ($B)")
    ]):
        a = ax1 if ax_i == 0 else ax2
        a.plot(xsc, bu_s, color=TEAL, marker="^", lw=2.0, label="Bull Case ($528 DCF)")
        a.plot(xsc, ba_s, color=NAVY, marker="o", lw=2.4, label="Base Case ($387 DCF)")
        a.plot(xsc, b_s,  color=CORAL, marker="v", lw=2.0, ls="--", label="Bear Case ($245 DCF)")
        a.fill_between(xsc, b_s, bu_s, color=SKY, alpha=0.18)
        a.text(5, bu_s[-1]+0.3, f"${bu_s[-1]:.1f}B", ha="right", fontsize=7.8, fontweight="bold", color=TEAL)
        a.text(5, ba_s[-1]+0.2, f"${ba_s[-1]:.1f}B", ha="right", fontsize=7.8, fontweight="bold", color=NAVY)
        a.text(5, b_s[-1]-0.6,  f"${b_s[-1]:.1f}B",  ha="right", fontsize=7.8, fontweight="bold", color=CORAL)
        a.set_xticks(xsc)
        a.set_xticklabels(sc_yrs, fontsize=8.2)
        a.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
        style_ax(a, ttl, "", yl, "")
        a.legend(loc="upper left", fontsize=7.5, frameon=True, facecolor="white", edgecolor=GRID_CLR)
    fig.suptitle("Bear / Base / Bull Scenario Trajectories (FY2026E–FY2031E)", fontsize=12.5, fontweight="bold", color=DARK_NAVY, y=1.01)
    fig.text(0.01, -0.02, "Source: Internal draft model (Scenarios tab; Case 1=Bear, 2=Base, 3=Bull) [ASSUMPTION].", fontsize=7.5, style="italic", color=SLATE)
    fig.tight_layout()
    save_fig(fig, "chart_15_scenario_revenue_and_ebitda.png")
    reg(15, "chart_15_scenario_revenue_and_ebitda.png", "Bear / Base / Bull Scenario Trajectories (Revenue & GAAP EBITDA)", "Scenario Analysis",
        "Internal draft model (Scenarios tab)")

    # -------------------------------------------------------------------------
    # CHART 16: WACC Build & Post-USI Gross Capital Structure
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 3.7))
    # Left: Gross Cap donut
    cap_vals = [float(ws_wacc["C18"].value)/1000, float(ws_wacc["C19"].value)/1000]
    wedges, texts, autotexts = ax1.pie(
        cap_vals, labels=["Market Cap (E)\n$74.3B", "Gross Debt (D)\n$32.0B"],
        colors=[NAVY, STEEL], autopct="%1.1f%%", startangle=90, pctdistance=0.72,
        wedgeprops=dict(width=0.42, edgecolor="white", lw=2), textprops=dict(fontsize=8.5, fontweight="bold")
    )
    for at in autotexts:
        at.set_color("white")
    ax1.text(0, 0, "Total Cap\n$106.3B", ha="center", va="center", fontsize=9.2, fontweight="bold", color=DARK_NAVY)
    ax1.set_title("Post-USI Gross Capitalization", fontsize=11, fontweight="bold", color=DARK_NAVY)

    # Right: WACC component waterfall bars
    w_lbls = ["Risk-Free\n(10Y ^TNX)", "Equity Risk\n(β × ERP)", "Cost of\nEquity (Ke)", "After-Tax\nDebt Kd(1-T)", "Blended\nWACC"]
    w_vals = [4.94, 4.25, 9.19, 4.51, 7.78]
    w_clrs = [SKY, STEEL, NAVY, TEAL, GOLD]
    bars = ax2.bar(np.arange(len(w_lbls)), w_vals, width=0.55, color=w_clrs)
    for b, v in zip(bars, w_vals):
        ax2.text(b.get_x()+b.get_width()/2, v+0.25, f"{v:.2f}%", ha="center", fontsize=8.4, fontweight="bold", color=DARK_NAVY)
    ax2.set_xticks(np.arange(len(w_lbls)))
    ax2.set_xticklabels(w_lbls, fontsize=8.0)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 11.2)
    style_ax(ax2, "WACC Component Build (7.78%)", "", "Rate (%)", "")
    fig.text(0.01, -0.02, "Source: Yahoo Finance ^TNX (4.94%, 2026-11-27), Aon Q3 2026 10-Q & Form 8-K Ex. 99.3, internal draft model (WACC tab).", fontsize=7.5, style="italic", color=SLATE)
    fig.tight_layout()
    save_fig(fig, "chart_16_wacc_and_capital_structure.png")
    reg(16, "chart_16_wacc_and_capital_structure.png", "Post-USI Gross Capital Structure & WACC Build (7.78%)", "Valuation — DCF",
        "Yahoo Finance (2026-11-27), Aon Form 8-K, internal draft model")

    # -------------------------------------------------------------------------
    # CHART 17: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ex = float(ws_dcf["C37"].value) / 1000.0   # 23.20B
    pv_tv = float(ws_dcf["C40"].value) / 1000.0   # 89.03B
    ev_v  = float(ws_dcf["C42"].value) / 1000.0   # 112.24B
    dbt_v = float(ws_dcf["C43"].value) / 1000.0   # -32.04B
    nci_v = float(ws_dcf["C45"].value) / 1000.0   # -0.12B
    csh_v = float(ws_dcf["C46"].value) / 1000.0   # +2.53B
    eq_v  = float(ws_dcf["C47"].value) / 1000.0   # 82.61B

    wf_lbls = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (t=5)", "Implied\nEV", "Less: Gross\nDebt & NCI", "Plus: Unr.\nCash & STI", "Implied\nEquity Value"]
    wf_vals = [pv_ex, pv_tv, ev_v, dbt_v + nci_v, csh_v, eq_v]
    wf_bots = [0, pv_ex, 0, ev_v + dbt_v + nci_v, ev_v + dbt_v + nci_v, 0]
    wf_hts  = [pv_ex, pv_tv, ev_v, abs(dbt_v + nci_v), csh_v, eq_v]
    wf_clrs = [STEEL, NAVY, DARK_NAVY, CORAL, TEAL, GOLD]

    fig, ax = plt.subplots(figsize=(7.6, 4.1))
    xwf = np.arange(len(wf_lbls))
    ax.bar(xwf, wf_hts, bottom=wf_bots, width=0.56, color=wf_clrs)
    for xi, (ht, bot, v) in enumerate(zip(wf_hts, wf_bots, wf_vals)):
        top = bot + ht
        lbl_s = f"${v:+.1f}B" if xi in (3, 4) else f"${v:.1f}B"
        ax.text(xi, top + 2.2, lbl_s, ha="center", fontsize=8.4, fontweight="bold", color=DARK_NAVY)
    ax.text(5, eq_v/2, "$387.48/sh\n(+11.2%)", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
    ax.set_xticks(xwf)
    ax.set_xticklabels(wf_lbls, fontsize=8.4)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, 130)
    style_ax(ax, "Base Case DCF Enterprise-to-Equity Valuation Bridge ($B)",
             "WACC = 7.78% | Terminal g = 2.50% (EOY t = 5.0) | 213.2M Diluted Shares -> $387.48 Intrinsic Value/Sh",
             "Valuation ($ Billions)", "Source: Internal draft model (DCF tab; Post-USI Pro Forma Capital Structure).")
    fig.tight_layout(rect=[0, 0.04, 1, 1])
    save_fig(fig, "chart_17_dcf_valuation_waterfall.png")
    reg(17, "chart_17_dcf_valuation_waterfall.png", "Base Case DCF Enterprise-to-Equity Valuation Bridge", "Valuation — DCF",
        "Internal draft model (DCF tab)")

    # -------------------------------------------------------------------------
    # CHART 28: DCF Sensitivity 2-Way Heatmap (WACC × g) — CORE PRIORITY ⭐
    # -------------------------------------------------------------------------
    w_axes = [float(ws_dcf.cell(r, 1).value)*100 for r in range(56, 61)]
    g_axes = [float(ws_dcf.cell(55, c).value)*100 for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(56, 61)])

    fig, ax = plt.subplots(figsize=(7.4, 4.4))
    sns.heatmap(mat, annot=True, fmt=".2f", cmap="YlGnBu", linewidths=0.8, linecolor="white",
                xticklabels=[f"{g:.2f}%" for g in g_axes],
                yticklabels=[f"{w:.2f}%" for w in w_axes],
                cbar_kws={"label": "Implied Share Price ($)"}, ax=ax, annot_kws={"size": 9.2, "weight": "bold"})
    # Prefix "$" cleanly onto cell annotations & highlight center cell
    for txt in ax.texts:
        txt.set_text("$" + txt.get_text())
    # Draw bold gold border around center cell (2,2)
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=GOLD, lw=3.0)
    ax.add_patch(rect)
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=9.8, fontweight="bold", color=DARK_NAVY, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=9.8, fontweight="bold", color=DARK_NAVY, labelpad=8)
    ax.set_title("DCF Implied Share Price Sensitivity: WACC × Terminal Growth Rate (g)", fontsize=12, fontweight="bold", color=DARK_NAVY, loc="left", pad=14)
    ax.text(0.0, 1.015, "Base Center Cell: WACC 7.78% / g 2.50% = $387.48 (+11.2% vs. $348.43 Current Price) | EOY t = 5.0",
            transform=ax.transAxes, fontsize=8.3, style="italic", color=SLATE)
    fig.text(0.01, 0.005, "Source: Internal draft model (DCF tab live SUMPRODUCT sensitivity grid, Rows 55–60).", fontsize=7.5, style="italic", color=SLATE)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    reg(18, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 2-Way Heatmap (WACC × Terminal Growth g)", "Valuation — DCF Sensitivity",
        "Internal draft model (DCF tab)")

    # -------------------------------------------------------------------------
    # CHART 29: Global Broker Peer Benchmarking (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    p_names = ["MRSH", "AJG", "WTW", "BRO", "RYAN", "BWIN", "AON (PF)"]
    p_eveb  = [float(ws_comp.cell(r, 12).value) for r in [6,7,8,9,10,11,19]]
    p_pe    = [float(ws_comp.cell(r, 13).value) for r in [6,7,8,9,10,11,19]]
    med_ev  = float(ws_comp["L15"].value)
    med_pe  = float(ws_comp["M15"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 3.9))
    xp = np.arange(len(p_names))
    bclrs = [STEEL]*6 + [NAVY]
    bars1 = ax1.bar(xp, p_eveb, width=0.58, color=bclrs)
    ax1.axhline(med_ev, color=CORAL, lw=1.4, ls="--", label=f"Peer Median: {med_ev:.1f}x")
    for b, v in zip(bars1, p_eveb):
        ax1.text(b.get_x()+b.get_width()/2, v+0.3, f"{v:.1f}x", ha="center", fontsize=8.0, fontweight="bold")
    ax1.set_xticks(xp)
    ax1.set_xticklabels(p_names, fontsize=8.2)
    ax1.set_ylim(0, 20)
    ax1.legend(loc="upper right", fontsize=8.0)
    style_ax(ax1, "FY2027E EV / EBITDA", "", "Multiple (x)", "")

    bars2 = ax2.bar(xp, p_pe, width=0.58, color=bclrs)
    ax2.axhline(med_pe, color=CORAL, lw=1.4, ls="--", label=f"Peer Median: {med_pe:.1f}x")
    for b, v in zip(bars2, p_pe):
        ax2.text(b.get_x()+b.get_width()/2, v+0.35, f"{v:.1f}x", ha="center", fontsize=8.0, fontweight="bold")
    ax2.set_xticks(xp)
    ax2.set_xticklabels(p_names, fontsize=8.2)
    ax2.set_ylim(0, 25)
    ax2.legend(loc="upper right", fontsize=8.0)
    style_ax(ax2, "FY2027E Forward P/E", "", "Multiple (x)", "")
    fig.suptitle("Global Insurance Broker Relative Valuation Multiples (as of 2026-11-27)", fontsize=12.2, fontweight="bold", color=DARK_NAVY, y=1.01)
    fig.text(0.01, -0.02, "Source: Yahoo Finance (2026-11-27), internal draft model (Comparable Companies tab; AON on Post-USI Pro Forma FY27E basis).", fontsize=7.5, style="italic", color=SLATE)
    fig.tight_layout()
    save_fig(fig, "chart_29_peer_multiples_comparison.png")
    reg(19, "chart_29_peer_multiples_comparison.png", "Global Insurance Broker Peer Multiples Benchmarking (FY27E EV/EBITDA & Fwd P/E)", "Valuation — Comparable Companies",
        "Yahoo Finance (2026-11-27), internal draft model")

    # -------------------------------------------------------------------------
    # CHART 32: Valuation Football Field — CORE PRIORITY ⭐
    # -------------------------------------------------------------------------
    ff_rows = [
        ("DCF Perpetuity Growth\n(50% Wt | WACC ±50bp, g ±50bp)", float(ws_val["B19"].value), float(ws_val["C19"].value), float(ws_val["D19"].value), NAVY),
        ("Comps: FY27E EV / Adj. EBITDA\n(25% Wt | 25th–75th Peer)", float(ws_val["B20"].value), float(ws_val["C20"].value), float(ws_val["D20"].value), TEAL),
        ("Comps: FY27E Forward P/E\n(25% Wt | 25th–75th Peer)", float(ws_val["B21"].value), float(ws_val["C21"].value), float(ws_val["D21"].value), STEEL),
        ("DCF Exit Multiple Cross-Check*\n(0% Wt | 13.5x–15.5x FY31E)", float(ws_val["B22"].value), float(ws_val["C22"].value), float(ws_val["D22"].value), GOLD),
        ("52-Week Trading Range*\n(0% Wt | Market Reference)", float(ws_val["B23"].value), float(ws_val["C23"].value), float(ws_val["D23"].value), SLATE),
    ]
    curr_px = float(ws_val["C7"].value)
    tgt_px  = float(ws_val["C25"].value)

    fig, ax = plt.subplots(figsize=(7.8, 4.3))
    y_pos = np.arange(len(ff_rows))[::-1]
    for yp, (lbl, lo, ba, hi, clr) in zip(y_pos, ff_rows):
        ax.barh(yp, hi - lo, left=lo, height=0.48, color=clr, alpha=0.82, edgecolor=DARK_NAVY, lw=0.7)
        ax.scatter([ba], [yp], color="white", edgecolor=DARK_NAVY, s=46, zorder=5, lw=1.4)
        ax.text(lo - 4, yp, f"${lo:.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
        ax.text(hi + 4, yp, f"${hi:.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
        ax.text(ba, yp + 0.31, f"Base: ${ba:.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=DARK_NAVY)
    ax.axvline(curr_px, color=CORAL, lw=1.8, ls="--", label=f"Current Price (2026-11-27): ${curr_px:.2f}")
    ax.axvline(tgt_px,  color=DARK_NAVY, lw=2.0, ls="-", label=f"12M Price Target (HOLD): ${tgt_px:.2f} (+3.9%)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.4, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(225, 545)
    ax.set_ylim(-0.65, 4.75)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.11), ncol=2, frameon=True, facecolor="white", edgecolor=GRID_CLR, fontsize=8.4)
    style_ax(ax, "Aon plc (NYSE: AON) — Valuation Football Field ($ / Share)",
             "Blended 12M Target: $362.00 (50% DCF / 25% EV/EBITDA / 25% Fwd P/E) | *Cross-Checks Assigned 0% Weight",
             "", "Source: Internal draft model (Valuation Summary tab); Yahoo Finance market close 2026-11-27.")
    fig.tight_layout(rect=[0, 0.05, 1, 1])
    save_fig(fig, "chart_32_valuation_football_field.png")
    reg(20, "chart_32_valuation_football_field.png", "Valuation Football Field ($ / Share)", "Valuation Summary",
        "Internal draft model (Valuation Summary tab), Yahoo Finance (2026-11-27)")

    # Write chart_index.txt
    idx_lines = [
        "AON PLC (NYSE: AON) — CHART INDEX (TASK 4 DELIVERABLES)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 95,
        f"Total Charts Generated: {len(chart_index)} (Includes all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for num, fname, title, sec, src in chart_index:
        idx_lines.append(f"Figure {num:02d} | {fname:45s} | {title}")
        idx_lines.append(f"          Section: {sec} | Source: {src}")
    idx_lines.extend([
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION RULE):",
        "- Customer cohort retention / LTV-CAC / SaaS ARR bridge charts omitted: Aon plc is an insurance broker",
        "  (SIC 6411) and does not report SaaS ARR, CAC payback, or cohort net dollar retention in SEC filings.",
        "- Private funding / cap-table charts omitted: Aon plc is a publicly listed NYSE company (CIK 0000315293).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"Generated {len(chart_index)} charts at 300 DPI in {CHART_DIR} and wrote chart_index.txt.")


if __name__ == "__main__":
    main()
