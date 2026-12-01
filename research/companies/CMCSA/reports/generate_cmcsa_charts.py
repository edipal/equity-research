#!/usr/bin/env python3
"""
Generate 24 institutional-grade 300 DPI PNG charts + chart_index.txt for Comcast Corporation (NASDAQ: CMCSA).
Reads reconciled values strictly from CMCSA_Financial_Model_2026-11-30.xlsx (data_only=True),
model_snapshot.json, and verified yfinance price history CSVs.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd
import seaborn as sns
import openpyxl
from PIL import Image

DATA_DIR = Path("research/companies/CMCSA/data")
MODEL_PATH = Path("research/companies/CMCSA/models/CMCSA_Financial_Model_2026-11-30.xlsx")
OUT_DIR = Path("research/companies/CMCSA/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2E8B57"
ORANGE = "#ED7D31"
RED = "#C00000"
SLATE = "#595959"
LIGHT_GREY = "#A5A5A5"
GOLD = "#D9A441"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
base = snap["base"]

# Helper to pull annual columns (exclude LTM col 7 for clean annual time series FY22A..FY30E)
ANN_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12]
ANN_YRS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
ACTUAL_END_IDX = 3.5  # vertical divider between FY25A (idx 3) and FY26E (idx 4)


def row_vals(ws, row: int, cols=ANN_COLS) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def finish_fig(fig, ax, fname: str, source: str):
    if ax is not None:
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.text(0.015, 0.008, f"Source: {source}", fontsize=8.0, style="italic", color=SLATE)
    out_path = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


chart_registry: list[tuple[str, str, str, str]] = []


def reg(fname: str, title: str, section: str, source: str):
    chart_registry.append((fname, title, section, source))


# -----------------------------------------------------------------------------
# CHART 01: Stock Price Performance (24M vs S&P 500 + 52W Range & Target)
# -----------------------------------------------------------------------------
def make_chart_01():
    c_df = pd.read_csv(DATA_DIR / "cmcsa_price_history.csv", parse_dates=["Date"]).set_index("Date")
    s_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"]).set_index("Date")
    c_df.index = pd.to_datetime(c_df.index, utc=True).tz_localize(None)
    s_df.index = pd.to_datetime(s_df.index, utc=True).tz_localize(None)
    m = pd.DataFrame({"CMCSA": c_df["Close"], "SPX": s_df["Close"]}).dropna()
    spx_rebased = m["SPX"] / m["SPX"].iloc[0] * m["CMCSA"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.plot(m.index, m["CMCSA"], color=NAVY, linewidth=2.2, label="Comcast (CMCSA) — Close ($)")
    ax.plot(m.index, spx_rebased, color=LIGHT_GREY, linewidth=1.6, linestyle="--", label="S&P 500 (Rebased to CMCSA Start)")
    ax.axhline(41.00, color=TEAL, linestyle=":", linewidth=1.6, label="12M Target Price: $41.00 (+60.2%)")
    ax.axhline(25.60, color=RED, linestyle="-.", linewidth=1.1, alpha=0.75, label="Current Close (2026-11-30): $25.60")
    ax.axhspan(20.48, 32.86, color=PALE_BLUE, alpha=0.18, label="52-Week Range: $20.48 – $32.86")

    ax.annotate("Jan 2, 2026:\nVersant Spin-Off", xy=(pd.Timestamp("2026-01-02"), m["CMCSA"].asof(pd.Timestamp("2026-01-02"))),
                xytext=(pd.Timestamp("2025-08-15"), 22.0), arrowprops=dict(arrowstyle="->", color=SLATE), fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("Jun 29, 2026:\nNBCU + Sky Spin Announced", xy=(pd.Timestamp("2026-06-29"), m["CMCSA"].asof(pd.Timestamp("2026-06-29"))),
                xytext=(pd.Timestamp("2026-02-15"), 37.5), arrowprops=dict(arrowstyle="->", color=SLATE), fontsize=8.5, fontweight="bold", color=NAVY)

    ax.set_ylabel("Price ($ / Share)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 - Comcast (CMCSA) 24-Month Stock Price Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=10)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white", framealpha=0.9)
    fn = "chart_01_stock_price_performance.png"
    src = "yfinance daily market data as of 2026-11-30; internal draft 12M target [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 1 - CMCSA 24M Stock Price Performance vs. S&P 500", "Page 1 Summary", src)


# -----------------------------------------------------------------------------
# CHART 02: Consolidated vs. Pro Forma Continuing Revenue & Growth
# -----------------------------------------------------------------------------
def make_chart_02():
    rev_tot = [v / 1000.0 for v in row_vals(ws_rev, 26)]
    rev_pf = [v / 1000.0 for v in row_vals(ws_rev, 28)]
    g_tot = [None] + [(rev_tot[i] / rev_tot[i - 1] - 1) * 100 for i in range(1, len(rev_tot))]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ANN_YRS))
    w = 0.38
    b1 = ax.bar(x - w / 2, rev_tot, w, color=NAVY, label="GAAP / Consolidated Revenue ($B)")
    b2 = ax.bar(x + w / 2, rev_pf, w, color=LIGHT_BLUE, label="Pro Forma Continuing Rev (ex-Versant & Sky Germany, $B)")
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)
    ax.text(ACTUAL_END_IDX + 0.12, 134, "Projected ->", fontsize=9, color=SLATE, fontweight="bold")

    for rect, val in zip(b1, rev_tot):
        ax.text(rect.get_x() + rect.get_width() / 2, val + 1.0, f"${val:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax2 = ax.twinx()
    ax2.plot(x[1:], g_tot[1:], color=ORANGE, marker="o", linewidth=2.0, label="Consolidated YoY Growth (%)")
    ax2.axhline(0, color="#888888", linewidth=0.7, linestyle=":")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-8, 8)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 145)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 2 - Consolidated vs. Pro Forma Continuing Revenue Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="lower left", fontsize=8.3, frameon=True, facecolor="white")
    fn = "chart_02_revenue_trajectory.png"
    src = "Comcast FY23-FY25 10-Ks, Q3 2026 10-Q, 2026-03-16 Revised Trending Schedule 8-K, internal model [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 2 - Consolidated vs. Pro Forma Continuing Revenue Trajectory", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY): Revenue by Segment — Stacked Area
# -----------------------------------------------------------------------------
def make_chart_03():
    res_cp = [v / 1000.0 for v in row_vals(ws_rev, 13)]
    bus_cp = [v / 1000.0 for v in row_vals(ws_rev, 14)]
    media = [v / 1000.0 for v in row_vals(ws_rev, 16)]
    studios = [v / 1000.0 for v in row_vals(ws_rev, 17)]
    parks = [v / 1000.0 for v in row_vals(ws_rev, 18)]
    div_net = [(v1 + v2) / 1000.0 for v1, v2 in zip(row_vals(ws_rev, 22), row_vals(ws_rev, 23))]

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    x = np.arange(len(ANN_YRS))
    labels = [
        "Residential Connectivity & Platforms",
        "Business Services Connectivity",
        "Media (ex-Versant from FY24A)",
        "Studios (Universal / Illumination)",
        "Theme Parks (incl. Epic Universe)",
        "Divested (Versant & Sky Germany)",
    ]
    colors = [NAVY, BLUE, LIGHT_BLUE, TEAL, ORANGE, LIGHT_GREY]
    ax.stackplot(x, res_cp, bus_cp, media, studios, parks, div_net, labels=labels, colors=colors, alpha=0.88)
    ax.axvline(ACTUAL_END_IDX, color="black", linestyle="--", linewidth=1.2)
    ax.text(ACTUAL_END_IDX + 0.12, 133, "Projected (Post-Versant & Sky Germany) ->", fontsize=8.8, fontweight="bold", color="#222222")

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylabel("Gross Segment Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 145)
    ax.set_title("Figure 3 - Revenue by Reportable Segment & Divested Operations (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower left", ncol=2, fontsize=8.2, frameon=True, facecolor="white", framealpha=0.92)
    fn = "chart_03_revenue_by_product_stacked_area.png"
    src = "Comcast FY23-FY25 10-Ks, Q3 2026 10-Q Note 2, 2026-03-16 Revised Trending Schedule, internal model [ASSUMPTION] (pre-eliminations)."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 3 - Revenue by Reportable Segment (Stacked Area)", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
# -----------------------------------------------------------------------------
def make_chart_04():
    us = np.array(row_vals(ws_rev, 46)) / 1000.0
    uk = np.array(row_vals(ws_rev, 47)) / 1000.0
    oth = np.array(row_vals(ws_rev, 48)) / 1000.0
    tot = us + uk + oth

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    x = np.arange(len(ANN_YRS))
    w = 0.60
    ax.bar(x, us, w, label="United States", color=NAVY)
    ax.bar(x, uk, w, bottom=us, label="United Kingdom", color=BLUE)
    ax.bar(x, oth, w, bottom=us + uk, label="Other International (ex-Sky Germany from FY26E)", color=LIGHT_BLUE)
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)
    ax.text(ACTUAL_END_IDX + 0.12, 134, "Projected ->", fontsize=9, fontweight="bold", color=SLATE)

    for i in range(len(ANN_YRS)):
        ax.text(i, tot[i] + 1.5, f"${tot[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(i, us[i] / 2, f"{us[i]/tot[i]*100:.0f}%", ha="center", va="center", fontsize=8.2, color="white", fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 145)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 4 - Consolidated Revenue by Geography (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
    fn = "chart_04_revenue_by_geography_stacked_bar.png"
    src = "Comcast FY2023 & FY2025 Form 10-K Note 3; FY26E-FY30E internal projections [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 4 - Consolidated Revenue by Geography (Stacked Bar)", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 05: Segment Adjusted EBITDA Mix & Margin Comparison
# -----------------------------------------------------------------------------
def make_chart_05():
    segs = ["Residential\nC&P", "Business\nServices", "Theme\nParks", "Media\n(ex-VSNT)", "Studios"]
    rows_e = [32, 33, 37, 35, 36]
    rows_r = [13, 14, 18, 16, 17]
    eb25 = [float(ws_rev.cell(r, 6).value) / 1000.0 for r in rows_e]
    eb27 = [float(ws_rev.cell(r, 9).value) / 1000.0 for r in rows_e]
    eb30 = [float(ws_rev.cell(r, 12).value) / 1000.0 for r in rows_e]
    mgn30 = [float(ws_rev.cell(re, 12).value) / float(ws_rev.cell(rr, 12).value) * 100 for re, rr in zip(rows_e, rows_r)]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(segs))
    w = 0.25
    ax.bar(x - w, eb25, w, color=LIGHT_GREY, label="FY2025A Pro Forma ($B)")
    ax.bar(x, eb27, w, color=BLUE, label="FY2027E ($B)")
    b3 = ax.bar(x + w, eb30, w, color=NAVY, label="FY2030E ($B)")
    for i, val in enumerate(eb30):
        ax.text(i + w, val + 0.4, f"${val:.1f}B\n({mgn30[i]:.0f}%)", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.set_xticks(x)
    ax.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Segment Adjusted EBITDA ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 31)
    ax.set_title("Figure 5 - Segment Adjusted EBITDA Evolution & FY2030E Margins (FY25A vs. FY27E vs. FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", fontsize=8.8, frameon=True, facecolor="white")
    fn = "chart_05_segment_ebitda_mix.png"
    src = "Comcast 2026-03-16 Revised Trending Schedule 8-K & internal model projections [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 5 - Segment Adjusted EBITDA Mix & Margin Comparison", "Company Overview", src)


# -----------------------------------------------------------------------------
# CHART 06: Corporate Transformation & Breakup Timeline
# -----------------------------------------------------------------------------
def make_chart_06():
    events = [
        (1963, "Founded (Tupelo, MS)\n$500k CATV"),
        (2002, "AT&T Broadband\n$72B Scale Leap"),
        (2011, "NBCUniversal\n51% -> 100% (2013)"),
        (2018, "Sky plc Acq.\n£30.6B Europe"),
        (2025.4, "Epic Universe Opens\n& Hulu $9.6B Exit"),
        (2026.0, "Versant (VSNT)\nSpin-Off Closed"),
        (2026.4, "Sky Germany Sale\n& NBCU Spin Ann."),
        (2027.5, "Mid-2027E:\nNBCU + Sky Spin"),
    ]
    fig, ax = plt.subplots(figsize=(9.0, 3.8))
    xs = np.arange(len(events))
    ax.axhline(0, color=NAVY, linewidth=2.5, zorder=1)
    for i, (yr, txt) in enumerate(events):
        is_fut = yr >= 2026.0
        col = TEAL if yr >= 2027.0 else (ORANGE if is_fut else NAVY)
        ax.scatter(i, 0, s=130, color=col, zorder=3, edgecolors="white", linewidth=1.5)
        y_off = 0.55 if i % 2 == 0 else -0.60
        ax.plot([i, i], [0, y_off * 0.72], color=SLATE, linewidth=1.0, linestyle=":")
        yr_lbl = f"{int(yr)}" if yr < 2025 else ("May–Jun 2025" if yr < 2026 else ("Jan 2026" if yr == 2026.0 else ("May–Jun 2026" if yr < 2027 else "Mid-2027E")))
        ax.text(i, y_off, f"{yr_lbl}\n{txt}", ha="center", va="center", fontsize=8.3, fontweight="bold" if is_fut else "normal",
                bbox=dict(boxstyle="round,pad=0.35", facecolor=PALE_BLUE if is_fut else "#F5F7FA", edgecolor=col, linewidth=1.1))
    ax.set_xlim(-0.7, len(events) - 0.3)
    ax.set_ylim(-1.2, 1.2)
    ax.axis("off")
    ax.set_title("Figure 6 - Comcast Strategic Evolution: From Vertical Integration to Pure-Play Separation (1963–2027E)", fontsize=12, fontweight="bold", pad=8)
    fn = "chart_06_corporate_milestones_timeline.png"
    src = "Comcast SEC Form 10-K & 2025-2026 Form 8-K filings (2026-01-05, 2026-06-29, Q3 2026 10-Q)."
    finish_fig(fig, None, fn, src)
    reg(fn, "Figure 6 - Comcast Corporate Transformation Timeline", "Company History", src)


# -----------------------------------------------------------------------------
# CHART 07: Residential C&P Mix Shift (Convergence vs. Linear Video)
# -----------------------------------------------------------------------------
def make_chart_07():
    bb = np.array(row_vals(ws_rev, 6)) / 1000.0
    wl = (np.array(row_vals(ws_rev, 7)) + np.array(row_vals(ws_rev, 8))) / 1000.0
    intl = np.array(row_vals(ws_rev, 9)) / 1000.0
    vid = np.array(row_vals(ws_rev, 10)) / 1000.0
    oth = (np.array(row_vals(ws_rev, 11)) + np.array(row_vals(ws_rev, 12))) / 1000.0
    conv_share = (bb + wl + intl) / (bb + wl + intl + vid + oth) * 100

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ANN_YRS))
    w = 0.58
    ax.bar(x, bb, w, label="Domestic Broadband", color=NAVY)
    ax.bar(x, wl, w, bottom=bb, label="Domestic Wireless (Service + Equip.)", color=TEAL)
    ax.bar(x, intl, w, bottom=bb + wl, label="Int'l Connectivity (Sky UK/IT)", color=LIGHT_BLUE)
    ax.bar(x, vid, w, bottom=bb + wl + intl, label="Linear Video", color=LIGHT_GREY)
    ax.bar(x, oth, w, bottom=bb + wl + intl + vid, label="Advertising & Other", color="#D9D9D9")
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)

    ax2 = ax.twinx()
    ax2.plot(x, conv_share, color=ORANGE, marker="s", linewidth=2.2, label="Connectivity Share of Res. C&P (%)")
    ax2.set_ylabel("Connectivity Share (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(30, 85)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylabel("Residential C&P Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 82)
    ax.set_title("Figure 7 - Residential C&P Structural Shift: Connectivity Mix Rises from 43% to 65%", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="lower left", ncol=2, fontsize=8.0, frameon=True, facecolor="white")
    fn = "chart_07_cp_revenue_mix_evolution.png"
    src = "Comcast 2026-03-16 Revised Trending Schedule 8-K, Q3 2026 10-Q, internal model [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 7 - Residential C&P Connectivity vs. Video Mix Shift", "Products & Services", src)


# -----------------------------------------------------------------------------
# CHART 08: Domestic Broadband Subs vs. Wireless Lines & Convergence Attach
# -----------------------------------------------------------------------------
def make_chart_08():
    bb_subs = [v / 1000.0 for v in row_vals(ws_rev, 54)]  # Millions
    wl_lines = [v / 1000.0 for v in row_vals(ws_rev, 56)]  # Millions
    attach = [v * 100 for v in row_vals(ws_rev, 57)]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ANN_YRS))
    w = 0.36
    ax.bar(x - w / 2, bb_subs, w, color=NAVY, label="Domestic Residential Broadband Subs (M)")
    b2 = ax.bar(x + w / 2, wl_lines, w, color=TEAL, label="Xfinity Mobile Wireless Lines (M)")
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)

    for rect, val in zip(b2, wl_lines):
        ax.text(rect.get_x() + rect.get_width() / 2, val + 0.4, f"{val:.1f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=TEAL)

    ax2 = ax.twinx()
    ax2.plot(x, attach, color=ORANGE, marker="o", linewidth=2.2, label="Est. Wireless HH Penetration of Broadband (%)")
    ax2.set_ylabel("Wireless HH Attach (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 40)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 36)
    ax.set_ylabel("Subscribers / Lines (Millions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 8 - Domestic Broadband Stabilization vs. Xfinity Mobile Wireless Convergence (FY22A–FY30E)", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    fn = "chart_08_broadband_vs_wireless_kpis.png"
    src = "Comcast 2026-03-16 Revised Trending Schedule 8-K, Q3 2026 Earnings Release, internal model [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 8 - Domestic Broadband Subs vs. Xfinity Mobile Lines", "Customers & Go-to-Market", src)


# -----------------------------------------------------------------------------
# CHART 09: Business Services Connectivity Revenue & EBITDA Margin
# -----------------------------------------------------------------------------
def make_chart_09():
    rev = [v / 1000.0 for v in row_vals(ws_rev, 14)]
    eb = [v / 1000.0 for v in row_vals(ws_rev, 33)]
    mgn = [e / r * 100 for e, r in zip(eb, rev)]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(ANN_YRS))
    w = 0.36
    ax.bar(x - w / 2, rev, w, color=NAVY, label="Business Services Revenue ($B)")
    ax.bar(x + w / 2, eb, w, color=LIGHT_BLUE, label="Business Services Adj. EBITDA ($B)")
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)
    for i, val in enumerate(rev):
        ax.text(i - w / 2, val + 0.25, f"${val:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax2 = ax.twinx()
    ax2.plot(x, mgn, color=TEAL, marker="D", linewidth=2.2, label="Adjusted EBITDA Margin (%)")
    ax2.set_ylim(45, 65)
    ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontsize=10, fontweight="bold", color=TEAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 14.5)
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 9 - Business Services Connectivity: Steady Enterprise Compounding at ~56% Margin", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.4, frameon=True, facecolor="white")
    fn = "chart_09_business_services_growth.png"
    src = "Comcast FY23-FY25 10-Ks, Q3 2026 10-Q Note 2, internal model [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 9 - Business Services Connectivity Revenue & Margin", "Customers & Go-to-Market", src)


# -----------------------------------------------------------------------------
# CHART 10: GAAP EBIT Margin vs. Adjusted EBITDA Margin
# -----------------------------------------------------------------------------
def make_chart_10():
    ebit_m = [v * 100 for v in row_vals(ws_is, 16)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 35)]
    gaap_ebitda_m = [v * 100 for v in row_vals(ws_is, 33)]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(ANN_YRS))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.4, label="Adjusted EBITDA Margin (%)")
    ax.plot(x, gaap_ebitda_m, color=LIGHT_BLUE, marker="^", linewidth=1.8, linestyle="--", label="GAAP EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=TEAL, marker="s", linewidth=2.2, label="GAAP EBIT Margin (%, SBC Expensed)")
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)

    for i in (0, 3, 4, 8):
        ax.text(i, ebitda_m[i] + 0.9, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(i, ebit_m[i] - 1.8, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)

    ax.annotate("FY22A: $8.6B Sky\nGoodwill Impairment", xy=(0, ebit_m[0]), xytext=(0.6, 8.0),
                arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.2, color=RED, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(5, 36)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 10 - Consolidated Profitability: GAAP EBIT vs. Adjusted EBITDA Margins (FY22A–FY30E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
    fn = "chart_10_ebit_and_ebitda_margins.png"
    src = "Comcast FY23-FY25 10-Ks, Q3 2026 10-Q, internal model [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 10 - GAAP EBIT vs. Adjusted EBITDA Margins", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 11: Peacock Inflection (Paid Subs, Revenue & Swing to Profit)
# -----------------------------------------------------------------------------
def make_chart_11():
    subs = row_vals(ws_rev, 59)
    rev = [v / 1000.0 for v in row_vals(ws_rev, 60)]
    eb = [v / 1000.0 for v in row_vals(ws_rev, 61)]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ANN_YRS))
    w = 0.36
    ax.bar(x - w / 2, rev, w, color=BLUE, label="Peacock Revenue ($B)")
    eb_cols = [RED if v < 0 else TEAL for v in eb]
    ax.bar(x + w / 2, eb, w, color=eb_cols, label="Peacock Adj. EBITDA ($B; Green = Profit)")
    ax.axhline(0, color="black", linewidth=0.9)
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)

    for i, v in enumerate(eb):
        y_pos = v + 0.25 if v >= 0 else v - 0.55
        ax.text(i + w / 2, y_pos, f"${v:+.2f}B", ha="center", fontsize=7.6, fontweight="bold", color=TEAL if v >= 0 else RED)

    ax2 = ax.twinx()
    ax2.plot(x, subs, color=NAVY, marker="o", linewidth=2.3, label="Peacock Paid Subscribers (M)")
    ax2.set_ylabel("Paid Subscribers (Millions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 72)
    ax2.spines["top"].set_visible(False)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(-3.5, 11.5)
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 11 - Peacock Turnaround: 48M Paid Subs & Inflection to Sustainable EBITDA Profit", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    fn = "chart_11_peacock_inflection.png"
    src = "Comcast 2026-03-16 Revised Trending Schedule 8-K, Q2-Q3 2026 Earnings Releases, internal model [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 11 - Peacock Subscribers, Revenue & EBITDA Inflection", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 12: Operating Cash Flow, CapEx Intensity & Management FCF
# -----------------------------------------------------------------------------
def make_chart_12():
    cfo = [v / 1000.0 for v in row_vals(ws_cf, 17)]
    capex_tot = [abs(v1 + v2) / 1000.0 for v1, v2 in zip(row_vals(ws_cf, 20), row_vals(ws_cf, 21))]
    fcf = [v / 1000.0 for v in row_vals(ws_cf, 24)]
    rev = [v / 1000.0 for v in row_vals(ws_is, 5)]
    capex_pct = [c / r * 100 for c, r in zip(capex_tot, rev)]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ANN_YRS))
    w = 0.27
    ax.bar(x - w, cfo, w, color=NAVY, label="Operating Cash Flow (CFO, $B)")
    ax.bar(x, capex_tot, w, color=LIGHT_GREY, label="CapEx + Software/Intangibles ($B)")
    b3 = ax.bar(x + w, fcf, w, color=TEAL, label="Management Free Cash Flow ($B)")
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)
    for rect, val in zip(b3, fcf):
        ax.text(rect.get_x() + rect.get_width() / 2, val + 0.6, f"${val:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)

    ax2 = ax.twinx()
    ax2.plot(x, capex_pct, color=ORANGE, marker="s", linewidth=2.0, linestyle="--", label="Total Reinvestment Intensity (% Rev)")
    ax2.set_ylim(5, 18)
    ax2.set_ylabel("CapEx + Intangibles (% of Revenue)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 39)
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 12 - Cash Flow Generation & Reinvestment Intensity (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", ncol=2, fontsize=8.0, frameon=True, facecolor="white")
    fn = "chart_12_fcf_and_capex_intensity.png"
    src = "Comcast FY23-FY25 10-Ks, Q3 2026 10-Q, internal model [ASSUMPTION] (FY25 CFO benefited from $1.9B tax refund)."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 12 - Operating Cash Flow, CapEx Intensity & Management FCF", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 13: Theme Parks Post-Epic Universe Ramp
# -----------------------------------------------------------------------------
def make_chart_13():
    rev = [v / 1000.0 for v in row_vals(ws_rev, 18)]
    eb = [v / 1000.0 for v in row_vals(ws_rev, 37)]
    mgn = [e / r * 100 for e, r in zip(eb, rev)]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(ANN_YRS))
    w = 0.36
    ax.bar(x - w / 2, rev, w, color=NAVY, label="Theme Parks Revenue ($B)")
    ax.bar(x + w / 2, eb, w, color=ORANGE, label="Theme Parks Adj. EBITDA ($B)")
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)
    for i, val in enumerate(rev):
        ax.text(i - w / 2, val + 0.25, f"${val:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax2 = ax.twinx()
    ax2.plot(x, mgn, color=TEAL, marker="o", linewidth=2.2, label="Adjusted EBITDA Margin (%)")
    ax2.set_ylim(18, 44)
    ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontsize=10, fontweight="bold", color=TEAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.spines["top"].set_visible(False)

    ax.annotate("Epic Universe Opened\nMay 2025 (Orlando)", xy=(3, rev[3]), xytext=(1.3, 12.2),
                arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.4, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 15.5)
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 13 - Universal Theme Parks: Epic Universe Ramp & Margin Recovery (FY22A–FY30E)", fontsize=11.8, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    fn = "chart_13_theme_parks_epic_universe.png"
    src = "Comcast FY23-FY25 10-Ks, Q3 2026 10-Q Note 2, internal model [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 13 - Universal Theme Parks Revenue & Margin Trajectory", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 14: Bear / Base / Bull FY2030E Financial Outcomes
# -----------------------------------------------------------------------------
def make_chart_14():
    metrics = ["FY2030E Revenue ($B)", "FY2030E Adj. EBITDA ($B)", "FY2030E Mgmt FCF ($B)"]
    bear_v = [snap["bear"]["rev_30"] / 1000.0, snap["bear"]["ebitda_30"] / 1000.0, snap["bear"]["fcf_30"] / 1000.0]
    base_v = [base["rev_22_30"][-1] / 1000.0, base["ebitda_22_30"][-1] / 1000.0, base["fcf_mgmt_22_30"][-1] / 1000.0]
    bull_v = [snap["bull"]["rev_30"] / 1000.0, snap["bull"]["ebitda_30"] / 1000.0, snap["bull"]["fcf_30"] / 1000.0]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(metrics))
    w = 0.25
    b1 = ax.bar(x - w, bear_v, w, color=RED, alpha=0.82, label="Bear Case (Case = 1)")
    b2 = ax.bar(x, base_v, w, color=NAVY, label="Base Case (Case = 2)")
    b3 = ax.bar(x + w, bull_v, w, color=TEAL, alpha=0.88, label="Bull Case (Case = 3)")
    for bars in (b1, b2, b3):
        for rect in bars:
            v = rect.get_height()
            ax.text(rect.get_x() + rect.get_width() / 2, v + 1.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(metrics, fontsize=10, fontweight="bold")
    ax.set_ylim(0, 145)
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 14 - Bear / Base / Bull Scenario Financial Comparison (FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", fontsize=9, frameon=True, facecolor="white")
    fn = "chart_14_scenario_comparison_bars.png"
    src = "Internal financial model Scenarios tab (Bear / Base / Bull toggles) [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 14 - Bear / Base / Bull FY2030E Financial Outcomes", "Scenario Analysis", src)


# -----------------------------------------------------------------------------
# CHART 15: TAM / SAM vs. Current Comcast Scale Across 5 Addressable Verticals
# -----------------------------------------------------------------------------
def make_chart_15():
    verts = ["U.S. Consumer\nWireless", "Streaming / CTV\n& Live Sports", "U.S. Commercial\nConnectivity", "U.S. Residential\nBroadband", "Global Dest.\nTheme Parks"]
    tam = [210, 165, 110, 105, 65]
    sam = [85, 85, 60, 50, 30]
    cmcsa = [5.0, 20.0, 10.5, 25.5, 10.2]

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    y = np.arange(len(verts))
    h = 0.25
    ax.barh(y + h, tam, h, color=PALE_BLUE, label="Total Addressable Market (TAM, $B)")
    ax.barh(y, sam, h, color=LIGHT_BLUE, label="Serviceable Market (SAM, $B)")
    b3 = ax.barh(y - h, cmcsa, h, color=NAVY, label="Comcast Current Run-Rate ($B)")
    for i, (s, c) in enumerate(zip(sam, cmcsa)):
        ax.text(c + 2.5, i - h, f"${c:.1f}B ({c/s*100:.0f}% SAM)", va="center", fontsize=8.2, fontweight="bold", color=NAVY)

    ax.set_yticks(y)
    ax.set_yticklabels(verts, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Annual Market Size ($ Billions) [ASSUMPTION]", fontsize=10, fontweight="bold")
    ax.set_xlim(0, 240)
    ax.set_title("Figure 15 - Addressable Market Opportunity (>$650B Aggregate TAM) vs. Comcast Scale", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", fontsize=8.6, frameon=True, facecolor="white")
    fn = "chart_15_tam_addressable_markets.png"
    src = "Comcast SEC filings; industry TAM/SAM estimates synthesized from FCC, PwC & TEA/AECOM [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 15 - Addressable Market Opportunity (TAM/SAM vs. Comcast Scale)", "Market Opportunity", src)


# -----------------------------------------------------------------------------
# CHART 16: Competitive Positioning Matrix (Revenue Growth vs. EBITDA Margin)
# -----------------------------------------------------------------------------
def make_chart_16():
    names, grs, mgns, evs, cohorts = [], [], [], [], []
    for r in range(5, 13):
        nm = ws_comp.cell(r, 1).value.split("(")[-1].replace(")", "")
        names.append(nm)
        grs.append(float(ws_comp.cell(r, 9).value) * 100)
        mgns.append(float(ws_comp.cell(r, 11).value) * 100)
        evs.append(float(ws_comp.cell(r, 7).value) / 1000.0)
        cohorts.append(ws_comp.cell(r, 2).value)
    # Add CMCSA (Pro forma continuing LTM growth +2.0% / LTM EBITDA margin 27.5% — use exact sheet cell 22!)
    names.append("CMCSA")
    grs.append(float(ws_comp.cell(22, 9).value) * 100)
    mgns.append(float(ws_comp.cell(22, 11).value) * 100)
    evs.append(float(ws_comp.cell(22, 7).value) / 1000.0)
    cohorts.append("Subject")

    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    for nm, g, m, ev, coh in zip(names, grs, mgns, evs, cohorts):
        col = RED if coh == "Subject" else (NAVY if "Cable" in coh else TEAL)
        sz = max(120, ev * 1.45)
        ax.scatter(g, m, s=sz, color=col, alpha=0.78, edgecolors="white", linewidth=1.5)
        dx, dy = (0.25, 0.8) if nm != "T" else (0.25, -1.6)
        ax.text(g + dx, m + dy, f"{nm}\n(${ev:.0f}B EV)", fontsize=8.5, fontweight="bold", color=col)

    ax.axvline(np.median(grs[:-1]), color=LIGHT_GREY, linestyle="--", linewidth=1.0)
    ax.axhline(np.median(mgns[:-1]), color=LIGHT_GREY, linestyle="--", linewidth=1.0)
    ax.set_xlabel("LTM Revenue Growth YoY (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(-3.0, 12.8)
    ax.set_ylim(16, 43)
    ax.set_title("Figure 16 - Competitive Positioning Matrix: Revenue Growth vs. EBITDA Margin (Bubble = EV)", fontsize=11.8, fontweight="bold", pad=12)
    # Legend proxies
    for lbl, col in [("Comcast (CMCSA)", RED), ("Cable / Telecom Peers", NAVY), ("Media / Parks Peers", TEAL)]:
        ax.scatter([], [], s=100, color=col, label=lbl)
    ax.legend(loc="lower right", fontsize=8.8, frameon=True, facecolor="white")
    fn = "chart_16_competitive_positioning_matrix.png"
    src = "SEC EDGAR XBRL LTM Q3 2026 / FY2026 filings & yfinance market prices as of 2026-11-30."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 16 - Competitive Positioning Matrix (Growth vs. Margin)", "Competitive Landscape", src)


# -----------------------------------------------------------------------------
# CHART 17: Capital Allocation & Deleveraging Trajectory
# -----------------------------------------------------------------------------
def make_chart_17():
    debt = [v / 1000.0 for v in row_vals(ws_bs, 40)]
    nd_eb = row_vals(ws_bs, 43)
    divs = [abs(v) / 1000.0 for v in row_vals(ws_cf, 31)]
    buyb = [abs(v) / 1000.0 for v in row_vals(ws_cf, 30)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    x = np.arange(len(ANN_YRS))

    # Left panel: Gross Debt & Net Debt / EBITDA
    ax1.bar(x, debt, 0.58, color=NAVY, alpha=0.88, label="Total Gross Debt ($B)")
    ax1.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.0)
    ax1_r = ax1.twinx()
    ax1_r.plot(x, nd_eb, color=ORANGE, marker="o", linewidth=2.2, label="Net Debt / Adj. EBITDA (x)")
    ax1_r.set_ylim(1.2, 3.2)
    ax1_r.set_ylabel("Net Leverage (x)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax1_r.spines["top"].set_visible(False)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=35, ha="right", fontsize=8.2)
    ax1.set_ylabel("Gross Debt ($B)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 118)
    ax1.set_title("Deleveraging Ahead of Spin-Off", fontsize=10.8, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax1_r.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", fontsize=7.6, frameon=True, facecolor="white")

    # Right panel: Shareholder Capital Returns (Dividends + Share Repurchases)
    ax2.bar(x, divs, 0.58, color=BLUE, label="Cash Dividends ($B)")
    ax2.bar(x, buyb, 0.58, bottom=divs, color=TEAL, label="Share Repurchases ($B)")
    ax2.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.0)
    ax2.annotate("Buybacks Paused\nQ3 26–Mid-27E", xy=(4, divs[4] + buyb[4]), xytext=(3.6, 15.0),
                 arrowprops=dict(arrowstyle="->", color=RED), fontsize=7.8, fontweight="bold", color=RED)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ANN_YRS, rotation=35, ha="right", fontsize=8.2)
    ax2.set_ylabel("Annual Capital Return ($B)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 21)
    ax2.set_title("Dividends & Buyback Resumption", fontsize=10.8, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper right", fontsize=8.0, frameon=True, facecolor="white")

    fig.suptitle("Figure 17 - Balance Sheet Deleveraging & Shareholder Capital Allocation (FY22A–FY30E)", fontsize=12, fontweight="bold", y=1.01)
    fn = "chart_17_capital_allocation_and_deleveraging.png"
    src = "Comcast FY23-FY25 10-Ks, Q3 2026 10-Q & Earnings Release, internal model [ASSUMPTION]."
    finish_fig(fig, None, fn, src)
    reg(fn, "Figure 17 - Balance Sheet Deleveraging & Shareholder Capital Returns", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 18: Debt Maturity Profile (FY2025 10-K Note 6)
# -----------------------------------------------------------------------------
def make_chart_18():
    buckets = ["2026\n(Retired YTD)", "2027", "2028", "2029", "2030", "2031–2035\n(5-10 Yr)", "2036+\n(>10 Yr)"]
    # Exact from FY2025 10-K Note 6: 2026=$5.8B, 2027=$4.9B, 2028=$5.6B, 2029=$4.7B, 2030=$4.8B, 5-10Yr=$18.7B, >10Yr=$55.4B (Term loans $3.2B included in ladder)
    amts = [5.8, 4.9, 5.6, 4.7, 4.8, 18.7, 55.4]
    cols = [LIGHT_GREY, BLUE, BLUE, BLUE, BLUE, NAVY, NAVY]

    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    x = np.arange(len(buckets))
    bars = ax.bar(x, amts, 0.56, color=cols)
    for rect, v in zip(bars, amts):
        ax.text(rect.get_x() + rect.get_width() / 2, v + 1.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.axhline(11.8, color=TEAL, linestyle="--", linewidth=1.6, label="Undrawn Revolving Credit Facility ($11.8B, due May 2029)")
    ax.axhline(14.5, color=ORANGE, linestyle=":", linewidth=1.6, label="Normalized Annual Continuing FCF (~$14.5B/yr)")

    ax.set_xticks(x)
    ax.set_xticklabels(buckets, fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, 64)
    ax.set_ylabel("Principal Amount ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 18 - Debt Maturity Ladder: Long-Dated Fixed-Rate Profile vs. Liquidity & FCF", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    fn = "chart_18_debt_maturity_profile.png"
    src = "Comcast FY2025 Form 10-K Note 6 (Debt); $11.6B gross debt already retired in 9M 2026 per Q3 2026 10-Q."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 18 - Debt Maturity Schedule & Liquidity Coverage", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 19: GAAP vs. Adjusted Diluted EPS & Dividend Per Share
# -----------------------------------------------------------------------------
def make_chart_19():
    eps_g = row_vals(ws_is, 28)
    eps_a = row_vals(ws_is, 39)
    dps = row_vals(ws_is, 29)

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(ANN_YRS))
    w = 0.35
    ax.bar(x - w / 2, eps_g, w, color=LIGHT_BLUE, label="GAAP Diluted EPS ($/sh)")
    b2 = ax.bar(x + w / 2, eps_a, w, color=NAVY, label="Adjusted Diluted EPS (Non-GAAP, $/sh)")
    ax.plot(x, dps, color=TEAL, marker="o", linewidth=2.3, label="Annual Cash Dividend Per Share ($/sh)")
    ax.axvline(ACTUAL_END_IDX, color=SLATE, linestyle="--", linewidth=1.1)

    for rect, v in zip(b2, eps_a):
        ax.text(rect.get_x() + rect.get_width() / 2, v + 0.10, f"${v:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.annotate("FY25A GAAP EPS ($5.39)\nincl. $9.4B Hulu Gain", xy=(3 - w / 2, eps_g[3]), xytext=(1.2, 5.45),
                arrowprops=dict(arrowstyle="->", color=SLATE), fontsize=8.0, color=SLATE, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS)
    ax.set_ylim(0, 6.4)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax.set_ylabel("Per Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 - GAAP vs. Adjusted Diluted EPS & Dividend Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", fontsize=8.4, frameon=True, facecolor="white")
    fn = "chart_19_eps_gaap_vs_adjusted.png"
    src = "Comcast FY23-FY25 10-Ks, Q3 2026 Earnings Release Table 5, internal model [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 19 - GAAP vs. Adjusted Diluted EPS & Dividend Coverage", "Financial Performance", src)


# -----------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (Float-Safe fmt='.2f')
# -----------------------------------------------------------------------------
def make_chart_28():
    waccs = [w * 100 for w in base["sens1_wacc"]]
    gs = [g * 100 for g in base["sens1_g"]]
    mat = np.array(base["sens1_grid"], dtype=float)
    df = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in waccs], columns=[f"{g:.2f}%" for g in gs])

    fig, ax = plt.subplots(figsize=(7.6, 5.0))
    sns.heatmap(
        df, annot=True, fmt=".2f", cmap="RdYlGn", center=41.0,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
        annot_kws={"size": 10, "weight": "bold"}
    )
    # Highlight center base cell (2,2) with thick navy frame
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 - DCF 5×5 Sensitivity Analysis ($/share): WACC vs. Terminal Growth (g)", fontsize=11.8, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    fn = "chart_28_dcf_sensitivity_heatmap.png"
    src = "CMCSA Financial Model DCF Tab (live SUMPRODUCT 5×5 sensitivity; Base center = $50.44 at 7.33% WACC / 1.25% g)."
    finish_fig(fig, None, fn, src)
    reg(fn, "Figure 20 - DCF 5×5 Sensitivity Heatmap (WACC vs. g)", "Valuation Analysis", src)


# -----------------------------------------------------------------------------
# CHART 29: Dual Value Bridge (DCF Perpetuity & Mid-2027 Spin-Off SOTP)
# -----------------------------------------------------------------------------
def make_chart_29():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))

    # Left: DCF Enterprise-to-Equity Waterfall ($B)
    labels1 = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Implied\nEV", "Less: Debt\n& NCI", "Plus: Cash\n& Atairos", "Implied\nEquity"]
    vals1 = [base["dcf_pv_ufcf"] / 1000.0, base["dcf_pv_tv"] / 1000.0, base["dcf_ev"] / 1000.0, -87.504, 15.456, base["dcf_eq"] / 1000.0]
    bottoms1 = [0, vals1[0], 0, vals1[2] + vals1[3], vals1[2] + vals1[3], 0]
    heights1 = [vals1[0], vals1[1], vals1[2], abs(vals1[3]), vals1[4], vals1[5]]
    cols1 = [BLUE, LIGHT_BLUE, NAVY, RED, TEAL, TEAL]
    x1 = np.arange(len(labels1))
    ax1.bar(x1, heights1, 0.56, bottom=bottoms1, color=cols1, alpha=0.88)
    for i, (b, h, v) in enumerate(zip(bottoms1, heights1, vals1)):
        ax1.text(i, b + h + 4.5, f"${v:+.1f}B" if i in (3, 4) else f"${v:.1f}B", ha="center", fontsize=8.0, fontweight="bold")
    ax1.set_xticks(x1)
    ax1.set_xticklabels(labels1, fontsize=8.0, fontweight="bold")
    ax1.set_ylim(0, 290)
    ax1.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
    ax1.set_title("DCF Perpetuity Bridge ($50.44/sh)", fontsize=10.8, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Right: SOTP Segment Breakdown ($B)
    sotp_ev = [v / 1000.0 for v in base["sotp_ev_base"]]  # [C&P 174.0, Parks 33.0, M&S 13.9, Corp -12.2, OpEV 208.7, PreEq 136.7, NetEq 123.0]
    labels2 = ["C&P\n(5.75x)", "Theme Parks\n(10.5x)", "Media &\nStudios (6.5x)", "Corp/HQ\n(6.0x)", "Net Debt &\nInv.", "10% Disc.\nNet Equity"]
    vals2 = [sotp_ev[0], sotp_ev[1], sotp_ev[2], sotp_ev[3], -72.048, sotp_ev[6]]
    b_run = [0, sotp_ev[0], sotp_ev[0] + sotp_ev[1], sotp_ev[0] + sotp_ev[1] + sotp_ev[2] + sotp_ev[3], sotp_ev[4] - 72.048, 0]
    h2 = [sotp_ev[0], sotp_ev[1], sotp_ev[2], abs(sotp_ev[3]), 72.048, sotp_ev[6]]
    cols2 = [NAVY, ORANGE, LIGHT_BLUE, LIGHT_GREY, RED, TEAL]
    x2 = np.arange(len(labels2))
    ax2.bar(x2, h2, 0.56, bottom=b_run, color=cols2, alpha=0.88)
    for i, (b, h, v) in enumerate(zip(b_run, h2, vals2)):
        ax2.text(i, b + h + 4.5, f"${v:+.1f}B" if v < 0 else f"${v:.1f}B", ha="center", fontsize=8.0, fontweight="bold")
    ax2.set_xticks(x2)
    ax2.set_xticklabels(labels2, fontsize=8.0, fontweight="bold")
    ax2.set_ylim(0, 260)
    ax2.set_title("Mid-2027 Spin-Off SOTP ($34.56/sh Net)", fontsize=10.8, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 21 - Enterprise-to-Equity Valuation Bridges: DCF Perpetuity & Mid-2027 Spin-Off SOTP", fontsize=12, fontweight="bold", y=1.01)
    fn = "chart_29_dcf_and_sotp_value_bridge.png"
    src = "CMCSA Financial Model DCF & Valuation Summary tabs [ASSUMPTION]."
    finish_fig(fig, None, fn, src)
    reg(fn, "Figure 21 - DCF Perpetuity & SOTP Enterprise-to-Equity Bridges", "Valuation Analysis", src)


# -----------------------------------------------------------------------------
# CHART 30: Peer Valuation Multiples Comparison (EV/EBITDA & FCF Yield)
# -----------------------------------------------------------------------------
def make_chart_30():
    tks, ev_eb, fcfy, cohs = [], [], [], []
    for r in list(range(5, 13)) + [22]:
        nm = ws_comp.cell(r, 1).value
        tk = nm.split("(")[-1].split(")")[0]
        tks.append(tk)
        ev_eb.append(float(ws_comp.cell(r, 14).value))
        fcfy.append(float(ws_comp.cell(r, 16).value) * 100)
        cohs.append(ws_comp.cell(r, 2).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    # Sort left panel by EV/EBITDA
    idx1 = np.argsort(ev_eb)
    t1 = [tks[i] for i in idx1]
    v1 = [ev_eb[i] for i in idx1]
    c1 = [RED if t == "CMCSA" else (NAVY if "Cable" in cohs[i] else TEAL) for i, t in zip(idx1, t1)]
    ax1.barh(t1, v1, color=c1, alpha=0.88)
    ax1.axvline(base["comps_med_evebitda_all"], color=ORANGE, linestyle="--", linewidth=1.6, label=f"All-Peer Median: {base['comps_med_evebitda_all']:.1f}x")
    ax1.axvline(base["comps_med_evebitda_ct"], color=SLATE, linestyle=":", linewidth=1.4, label=f"Cable/Telco Med: {base['comps_med_evebitda_ct']:.1f}x")
    for i, v in enumerate(v1):
        ax1.text(v + 0.25, i, f"{v:.1f}x", va="center", fontsize=8.4, fontweight="bold")
    ax1.set_xlim(0, 19.5)
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontsize=9.8, fontweight="bold")
    ax1.set_title("EV / EBITDA — Steepest Discount in Group", fontsize=10.6, fontweight="bold")
    ax1.legend(loc="lower right", fontsize=7.8, frameon=True, facecolor="white")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Sort right panel by FCF Yield
    idx2 = np.argsort(fcfy)
    t2 = [tks[i] for i in idx2]
    v2 = [fcfy[i] for i in idx2]
    c2 = [RED if t == "CMCSA" else (NAVY if "Cable" in cohs[i] else TEAL) for i, t in zip(idx2, t2)]
    ax2.barh(t2, v2, color=c2, alpha=0.88)
    ax2.axvline(np.median([fcfy[i] for i in range(8)]), color=ORANGE, linestyle="--", linewidth=1.6, label="Peer Median: 9.1%")
    for i, v in enumerate(v2):
        ax2.text(v + 0.35, i, f"{v:.1f}%", va="center", fontsize=8.4, fontweight="bold")
    ax2.set_xlim(0, 23.5)
    ax2.set_xlabel("LTM Free Cash Flow Yield (%)", fontsize=9.8, fontweight="bold")
    ax2.set_title("FCF Yield — 2× Peer Median Cash Yield", fontsize=10.6, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8.0, frameon=True, facecolor="white")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 22 - Peer Trading Multiples: CMCSA Trades at 4.8x EV/EBITDA & 18.7% FCF Yield", fontsize=12, fontweight="bold", y=1.01)
    fn = "chart_30_comps_ev_ebitda_and_fcf_yield.png"
    src = "SEC EDGAR XBRL LTM Q3 2026 / FY2026 filings & yfinance closes as of 2026-11-30."
    finish_fig(fig, None, fn, src)
    reg(fn, "Figure 22 - Peer Valuation Multiples (EV/EBITDA & FCF Yield)", "Valuation Analysis", src)


# -----------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY): Valuation Football Field
# -----------------------------------------------------------------------------
def make_chart_32():
    methods = [
        "52-Week Trading Range\n(0% Weight — Market Ref.)",
        "DCF Exit Multiple (6.0x)\n(0% Weight — Cross-Check)",
        "Trading Comps Blend\n(30% Weight — EV/EBITDA & P/E)",
        "Mid-2027 Spin-Off SOTP\n(30% Weight — Net of 10% Disc.)",
        "DCF Perpetuity (7.33% / 1.25%)\n(40% Weight — Primary Anchor)",
    ]
    lows = [20.48, base["dcf_exit_range"][0], base["comps_implied"][0], base["sotp_implied"][0], base["dcf_perp_range"][0]]
    mids = [25.60, base["dcf_exit_range"][1], base["comps_implied"][1], base["sotp_implied"][1], base["dcf_perp_range"][1]]
    highs = [32.86, base["dcf_exit_range"][2], base["comps_implied"][2], base["sotp_implied"][2], base["dcf_perp_range"][2]]
    cols = [LIGHT_GREY, SLATE, LIGHT_BLUE, ORANGE, NAVY]

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    y = np.arange(len(methods))
    for i, (lo, mi, hi, col) in enumerate(zip(lows, mids, highs, cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.plot(mi, i, marker="D", color="white", markeredgecolor="black", markersize=7, zorder=4)
        ax.text(lo - 0.8, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 0.8, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
        ax.text(mi, i + 0.33, f"Base: ${mi:.2f}", va="bottom", ha="center", fontsize=8.0, fontweight="bold", color=col if col != LIGHT_GREY else SLATE)

    ax.axvline(25.60, color=RED, linestyle="--", linewidth=2.0, label="Current Price (2026-11-30): $25.60")
    ax.axvline(41.00, color=TEAL, linestyle="-", linewidth=2.2, label="12M Blended Target: $41.00 (+60.2%)")

    ax.set_yticks(y)
    ax.set_yticklabels(methods, fontsize=9.0, fontweight="bold")
    ax.set_xlim(13, 72)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_xlabel("Implied Value Per Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 23 - Valuation Football Field: Multi-Method Target Price Reconciliation", fontsize=12, fontweight="bold", pad=12)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.legend(loc="lower right", fontsize=9.0, frameon=True, facecolor="white")
    fn = "chart_32_valuation_football_field.png"
    src = "CMCSA Financial Model Valuation Summary tab; NASDAQ close as of 2026-11-30 [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 23 - Valuation Football Field", "Valuation Analysis", src)


# -----------------------------------------------------------------------------
# CHART 33: Bear / Base / Bull Implied Share Prices & Probability-Weighted Value
# -----------------------------------------------------------------------------
def make_chart_33():
    cats = ["Current Price\n(2026-11-30)", "Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
    vals = [25.60, base["blended_low_base_high"][0], base["blended_low_base_high"][1], base["prob_weighted"], base["blended_low_base_high"][2]]
    cols = [SLATE, RED, NAVY, TEAL, BLUE]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    x = np.arange(len(cats))
    bars = ax.bar(x, vals, 0.52, color=cols, alpha=0.88)
    ax.axhline(25.60, color=RED, linestyle="--", linewidth=1.2, alpha=0.7)
    for rect, v in zip(bars, vals):
        pct = (v / 25.60 - 1) * 100
        lbl = f"${v:.2f}\n({pct:+.1f}%)" if v != 25.60 else f"${v:.2f}\n(Spot)"
        ax.text(rect.get_x() + rect.get_width() / 2, v + 1.0, lbl, ha="center", va="bottom", fontsize=9.0, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(cats, fontsize=9.2, fontweight="bold")
    ax.set_ylim(0, 62)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_ylabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 24 - Scenario Valuation & Asymmetric Risk/Reward Profile ($/share)", fontsize=12, fontweight="bold", pad=12)
    fn = "chart_33_scenario_implied_prices.png"
    src = "CMCSA Financial Model Valuation Summary tab (20% Bear / 60% Base / 20% Bull) [ASSUMPTION]."
    finish_fig(fig, ax, fn, src)
    reg(fn, "Figure 24 - Bear / Base / Bull Scenario Implied Prices", "Valuation Analysis", src)


def main():
    makers = [
        make_chart_01, make_chart_02, make_chart_03, make_chart_04, make_chart_05,
        make_chart_06, make_chart_07, make_chart_08, make_chart_09, make_chart_10,
        make_chart_11, make_chart_12, make_chart_13, make_chart_14, make_chart_15,
        make_chart_16, make_chart_17, make_chart_18, make_chart_19, make_chart_28,
        make_chart_29, make_chart_30, make_chart_32, make_chart_33,
    ]
    for fn in makers:
        fn()

    # Verify all generated PNGs via Pillow and write chart_index.txt
    lines = [
        "COMCAST CORPORATION (NASDAQ: CMCSA) — CHART INDEX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "Date: 2026-11-30 | Resolution: 300 DPI PNG",
        "=" * 95,
        "",
        f"GENERATED CHARTS ({len(chart_registry)} PNGs):",
        "",
    ]
    for idx, (fname, title, sec, src) in enumerate(chart_registry, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname} ({w}x{h}px, {kb:.1f} KB)")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {sec}")
        lines.append(f"    Source:  {src}")
        lines.append("")

    lines.extend([
        "=" * 95,
        "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Cohort Retention / LTV-CAC Evolution: Not disclosed in Comcast SEC Form 10-K/10-Q filings.",
        "- Historical 5-Year Forward NTM Consensus Multiple Band: Paid consensus feed (FactSet/Bloomberg) not connected.",
        "- Wall Street Analyst Target Distribution: Paid consensus distribution feed not connected.",
        "- Precedent M&A Transactions Chart: Assigned 0% weight (not an active M&A takeover target due to Class B 33.3% voting control).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Successfully generated {len(chart_registry)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
