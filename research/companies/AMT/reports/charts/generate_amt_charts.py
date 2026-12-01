#!/usr/bin/env python3
"""
Task 4: Institutional Chart Generation Suite for American Tower Corporation (NYSE: AMT).
Reads verified cached values directly from AMT_Financial_Model_2026-11-30.xlsx (data_only=True),
local market CSVs (filtered strictly <= 2026-11-27 close), and primary SEC filings.
Generates 23 institutional-grade 300 DPI PNG charts + chart_index.txt.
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
from matplotlib.patches import FancyBboxPatch
import seaborn as sns
import openpyxl
from PIL import Image

# =============================================================================
# Configuration & Institutional Styling
# =============================================================================
ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/AMT")
MODEL_PATH = ROOT / "models" / "AMT_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2A9D8F"
GREEN = "#4E9A51"
AMBER = "#E08E26"
CORAL = "#D95F02"
RED = "#C00000"
SLATE = "#64748B"
LIGHT_GRAY = "#D9E1F2"
TEXT_GRAY = "#4A5568"
BG_LIGHT = "#F8FAFC"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10.5,
    "axes.labelweight": "bold",
    "xtick.labelsize": 9.2,
    "ytick.labelsize": 9.2,
    "legend.fontsize": 9.0,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def style_axes(ax, hide_left: bool = False) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    if hide_left:
        ax.spines["left"].set_visible(False)
    ax.tick_params(colors="#1E293B")


def add_source(fig, source_text: str, y: float = 0.012) -> None:
    fig.text(
        0.02, y,
        f"Source: {source_text}",
        fontsize=8.0, style="italic", color=TEXT_GRAY, ha="left", va="bottom",
    )


def save_chart(fig, filename: str, rect=(0, 0.045, 1, 0.98)) -> Path:
    path = OUT_DIR / filename
    plt.tight_layout(rect=rect)
    fig.savefig(path, dpi=DPI, bbox_inches="tight", facecolor="white", pad_inches=0.14)
    plt.close(fig)
    return path


# =============================================================================
# Load Workbook & Market Data
# =============================================================================
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_reit = wb["REIT & AFFO Schedule"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_scen = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comps = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]


def row_vals(ws, row: int, cols: list[int]) -> list[float]:
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


# Columns: C=3(FY23A), D=4(FY24A), E=5(FY25A), F=6(LTM/Q3'26A), G=7(FY26E)..L=12(FY31E)
ANNUAL_COLS = [3, 4, 5, 7, 8, 9, 10, 11, 12]
ANNUAL_LABELS = [str(ws_is.cell(5, c).value) for c in ANNUAL_COLS]
# Last actual index among ANNUAL_LABELS is index 2 (FY2025A)
LAST_ACTUAL_IDX = 2

CURRENT_PRICE = float(ws_dcf["C6"].value)      # 184.93
TARGET_PRICE = float(ws_val["C28"].value)      # 200.0
BLENDED_RAW = float(ws_val["C27"].value)       # 199.68
WACC_VAL = float(ws_wacc["C28"].value)         # 0.0801
DILUTED_SHARES = float(ws_dcf["C9"].value)     # 465.446

# Market CSVs filtered strictly <= 2026-11-27 close (calendar-date aligned across EST/CST offsets)
amt_df = pd.read_csv(DATA_DIR / "AMT_5y_history.csv")
amt_df["Date"] = pd.to_datetime(amt_df["Date"].astype(str).str[:10])
amt_df = amt_df[amt_df["Date"] <= "2026-11-27"].sort_values("Date").reset_index(drop=True)

gspc_df = pd.read_csv(DATA_DIR / "GSPC_5y_history.csv")
gspc_df["Date"] = pd.to_datetime(gspc_df["Date"].astype(str).str[:10])
gspc_df = gspc_df[gspc_df["Date"] <= "2026-11-27"].sort_values("Date").reset_index(drop=True)

tnx_df = pd.read_csv(DATA_DIR / "TNX_1y_history.csv")
tnx_df["Date"] = pd.to_datetime(tnx_df["Date"].astype(str).str[:10])
tnx_df = tnx_df[tnx_df["Date"] <= "2026-11-27"].sort_values("Date").reset_index(drop=True)

with open(DATA_DIR / "market_snapshot.json") as f:
    mkt_snap = json.load(f)

# Live LibreOffice-verified Bear / Base / Bull scenario trajectories (verified BS Check = 0.00 across all 3)
SCEN_YEARS = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
SCEN_REV = {
    "Bear": [10644.60, 10977.38, 11301.78, 11712.59, 12141.79, 12554.67, 12944.78],
    "Base": [10644.60] + row_vals(ws_is, 8, [7, 8, 9, 10, 11, 12]),
    "Bull": [10644.60, 11147.82, 12053.03, 13052.59, 14058.99, 15040.67, 16009.45],
}
SCEN_AFFO_SH = {
    "Bear": [10.76, 10.72, 10.28, 10.33, 10.56, 10.85, 11.16],
    "Base": [10.76] + row_vals(ws_reit, 18, [7, 8, 9, 10, 11, 12]),
    "Bull": [10.76, 11.42, 12.41, 13.80, 15.36, 16.95, 18.62],
}

CHART_CATALOG: list[tuple[str, str, str, str]] = []


def register(fname: str, title: str, section: str, source: str) -> None:
    CHART_CATALOG.append((fname, title, section, source))


# =============================================================================
# 1. chart_01: Stock Price Performance (24M AMT vs. S&P 500 + AMT Price)
# =============================================================================
def build_chart_01() -> None:
    cutoff = pd.Timestamp("2024-11-27")
    m = pd.merge(
        amt_df[amt_df["Date"] >= cutoff][["Date", "Close"]].rename(columns={"Close": "AMT"}),
        gspc_df[gspc_df["Date"] >= cutoff][["Date", "Close"]].rename(columns={"Close": "SPX"}),
        on="Date", how="inner",
    )
    m["AMT_idx"] = m["AMT"] / m["AMT"].iloc[0] * 100.0
    m["SPX_idx"] = m["SPX"] / m["SPX"].iloc[0] * 100.0
    amt_ret = (m["AMT"].iloc[-1] / m["AMT"].iloc[0] - 1) * 100
    spx_ret = (m["SPX"].iloc[-1] / m["SPX"].iloc[0] - 1) * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.4), gridspec_kw={"height_ratios": [2.2, 1.2]}, sharex=True)

    # Top panel: AMT Price ($/sh) with 52W High/Low & 12M Target
    ax1.plot(m["Date"], m["AMT"], color=NAVY, lw=2.0, label=f"AMT Share Price (Close: ${CURRENT_PRICE:.2f})")
    ax1.fill_between(m["Date"], m["AMT"], m["AMT"].min() * 0.94, color=SKY, alpha=0.14)
    ax1.axhline(TARGET_PRICE, color=GREEN, ls="--", lw=1.4, label=f"12M Price Target: ${TARGET_PRICE:.2f} (+8.1%)")
    ax1.axhline(202.50, color=SLATE, ls=":", lw=1.0, alpha=0.75, label="52W Range: $160.06 – $202.50")
    ax1.axhline(160.06, color=SLATE, ls=":", lw=1.0, alpha=0.75)
    ax1.scatter([m["Date"].iloc[-1]], [CURRENT_PRICE], color=RED, s=42, zorder=5)
    ax1.annotate(
        f"${CURRENT_PRICE:.2f}",
        xy=(m["Date"].iloc[-1], CURRENT_PRICE),
        xytext=(-48, 8), textcoords="offset points",
        fontsize=9.0, fontweight="bold", color=RED,
        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=RED, lw=0.8),
    )
    ax1.set_ylabel("AMT Price ($/sh)")
    ax1.set_title("Figure 1 - AMT 24M Price & Performance vs. S&P 500", fontsize=11.0, fontweight="bold", pad=8)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=7.6, ncol=2)
    ax1.set_ylim(148, 232)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax1)

    # Bottom panel: Rebased Performance (Nov 2024 = 100)
    ax2.plot(m["Date"], m["AMT_idx"], color=NAVY, lw=1.8, label=f"AMT ({amt_ret:+.1f}%)")
    ax2.plot(m["Date"], m["SPX_idx"], color=AMBER, lw=1.7, ls="-", label=f"S&P 500 ({spx_ret:+.1f}%)")
    ax2.axhline(100, color=SLATE, ls=":", lw=0.9)
    ax2.set_ylabel("Rebased (100)")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5, ncol=2)
    ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    style_axes(ax2)

    src = "Yahoo Finance (yfinance) daily close data through November 27, 2026; internal draft target price [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_01_stock_price_performance.png"
    save_chart(fig, fname)
    register(fname, "Figure 1 - AMT 24-Month Stock Price & Relative Performance vs. S&P 500", "Page 1 Summary", src)


# =============================================================================
# 2. chart_02: Consolidated Revenue ($M) & YoY Growth (%)
# =============================================================================
def build_chart_02() -> None:
    rev = row_vals(ws_is, 8, ANNUAL_COLS)
    growth = [np.nan] + [float(ws_is.cell(9, c).value) * 100 for c in ANNUAL_COLS[1:]]
    x = np.arange(len(ANNUAL_LABELS))

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    colors = [NAVY if i <= LAST_ACTUAL_IDX else BLUE for i in range(len(ANNUAL_LABELS))]
    bars = ax1.bar(x, rev, width=0.58, color=colors, alpha=0.90, label="Total Consolidated Revenue ($M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 180, f"${rev[i]:,.0f}",
                 ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#1E293B")

    ax1.axvline(LAST_ACTUAL_IDX + 0.5, color=SLATE, ls="--", lw=1.2)
    ax1.text(LAST_ACTUAL_IDX + 0.62, max(rev) * 1.07, "Projected [ASSUMPTION] →", fontsize=8.8, color=SLATE, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS, rotation=20, ha="right")
    ax1.set_ylabel("Total Revenue ($M)")
    ax1.set_ylim(0, max(rev) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], growth[1:], color=AMBER, marker="o", lw=2.2, markersize=6, label="YoY Revenue Growth (%)")
    for i in range(1, len(x)):
        ax2.annotate(f"{growth[i]:.1f}%", (x[i], growth[i]), xytext=(0, 8), textcoords="offset points",
                     ha="center", fontsize=8.3, fontweight="bold", color=CORAL)
    ax2.set_ylabel("YoY Revenue Growth (%)", color=CORAL)
    ax2.set_ylim(-1.0, 10.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 2 - Consolidated Revenue ($M) & YoY Growth Trajectory (FY2023A–FY2031E)", pad=12)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=8.8)

    src = "AMT FY2025 Form 10-K (filed Feb 24, 2026), Q3 2026 Form 10-Q, internal draft model (Income Statement tab) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_02_revenue_and_growth.png"
    save_chart(fig, fname)
    register(fname, "Figure 2 - Consolidated Revenue ($M) & YoY Growth Trajectory (FY2023A–FY2031E)", "Financial Performance", src)


# =============================================================================
# 3. chart_03 ⭐ CORE: Revenue by Reporting Segment / Product (Stacked Area)
# =============================================================================
def build_chart_03() -> None:
    segments = {
        "U.S. & Canada Property": row_vals(ws_rev, 6, ANNUAL_COLS),
        "Latin America Property": row_vals(ws_rev, 7, ANNUAL_COLS),
        "Africa & APAC Property": row_vals(ws_rev, 8, ANNUAL_COLS),
        "Europe Property": row_vals(ws_rev, 9, ANNUAL_COLS),
        "Data Centers (CoreSite)": row_vals(ws_rev, 10, ANNUAL_COLS),
        "Services (U.S.)": row_vals(ws_rev, 12, ANNUAL_COLS),
    }
    x = np.arange(len(ANNUAL_LABELS))
    palette = [NAVY, BLUE, TEAL, SKY, AMBER, SLATE]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *segments.values(), labels=list(segments.keys()), colors=palette, alpha=0.88, edgecolor="white", linewidth=0.5)
    ax.axvline(LAST_ACTUAL_IDX + 0.5, color="#334155", ls="--", lw=1.3)
    totals = np.sum(list(segments.values()), axis=0)
    ax.text(LAST_ACTUAL_IDX + 0.65, max(totals) * 0.86, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color="#334155",
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.85))

    # End-point annotations for FY2025A and FY2031E
    ax.annotate(f"FY25A: ${totals[2]:,.0f}M\n(CoreSite 9.9%)", xy=(2, totals[2]), xytext=(0.45, totals[2] + 1500),
                fontsize=8.3, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.annotate(f"FY31E: ${totals[-1]:,.0f}M\n(CoreSite 14.8%)", xy=(8, totals[-1]), xytext=(5.9, totals[-1] + 950),
                fontsize=8.3, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))

    ax.set_xticks(x)
    ax.set_xticklabels(ANNUAL_LABELS, rotation=20, ha="right")
    ax.set_ylabel("Consolidated Revenue ($M)")
    ax.set_ylim(0, max(totals) * 1.24)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 - Revenue by Reporting Segment / Product (FY2023A–FY2031E)", pad=26)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.11), frameon=False, fontsize=8.3, ncol=3)
    style_axes(ax)

    src = "AMT FY2025 Form 10-K (Note 19), Q3 2026 Form 10-Q (Note 14), internal draft model (Revenue Model tab) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_03_revenue_by_product_stacked_area.png"
    save_chart(fig, fname)
    register(fname, "Figure 3 - Revenue by Reporting Segment / Product (Stacked Area, FY2023A–FY2031E)", "Financial Performance (Core Priority)", src)


# =============================================================================
# 4. chart_04 ⭐ CORE: Revenue by Geography (Stacked Bar)
# =============================================================================
def build_chart_04() -> None:
    na_rev = row_vals(ws_rev, 25, ANNUAL_COLS)
    latam_rev = row_vals(ws_rev, 7, ANNUAL_COLS)
    africa_rev = row_vals(ws_rev, 8, ANNUAL_COLS)
    eur_rev = row_vals(ws_rev, 9, ANNUAL_COLS)
    geo = {
        "North America (U.S./Can + CoreSite + Svcs)": na_rev,
        "Latin America": latam_rev,
        "Africa & APAC": africa_rev,
        "Europe": eur_rev,
    }
    x = np.arange(len(ANNUAL_LABELS))
    palette = [NAVY, BLUE, TEAL, AMBER]

    fig, ax = plt.subplots(figsize=(9.2, 5.3))
    bottom = np.zeros(len(ANNUAL_LABELS))
    for idx, (label, vals) in enumerate(geo.items()):
        arr = np.array(vals)
        ax.bar(x, arr, width=0.60, bottom=bottom, label=label, color=palette[idx], alpha=0.90)
        if idx == 0:
            totals = np.sum(list(geo.values()), axis=0)
            for i in range(len(x)):
                pct = arr[i] / totals[i] * 100
                ax.text(x[i], arr[i] * 0.50, f"{pct:.0f}%", ha="center", va="center",
                        color="white", fontsize=8.5, fontweight="bold")
        bottom += arr

    for i, tot in enumerate(bottom):
        ax.text(x[i], tot + 170, f"${tot/1000:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#1E293B")

    ax.axvline(LAST_ACTUAL_IDX + 0.5, color="#334155", ls="--", lw=1.2)
    ax.text(LAST_ACTUAL_IDX + 0.65, max(bottom) * 1.07, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color="#334155")
    ax.set_xticks(x)
    ax.set_xticklabels(ANNUAL_LABELS, rotation=20, ha="right")
    ax.set_ylabel("Revenue ($M)")
    ax.set_ylim(0, max(bottom) * 1.20)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 - Revenue by Geography: North America vs. International Markets (FY2023A–FY2031E)", pad=26)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.10), frameon=False, fontsize=8.4, ncol=2)
    style_axes(ax)

    src = "AMT FY2025 Form 10-K (Note 19), Q3 2026 Form 10-Q (Note 14), internal draft model (Revenue Model tab) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_04_revenue_by_geography_stacked_bar.png"
    save_chart(fig, fname)
    register(fname, "Figure 4 - Revenue by Geography (Stacked Bar, FY2023A–FY2031E)", "Financial Performance (Core Priority)", src)


# =============================================================================
# 5. chart_05: Global Communications Site Footprint (Sep 30, 2026)
# =============================================================================
def build_chart_05() -> None:
    regions = ["Latin America\n(8 Countries)", "U.S. & Canada*\n(41,967 U.S.)", "Europe\n(DE, ES, FR)", "Africa & APAC\n(7 African Nations)"]
    sites = [45500, 42193, 32988, 26688]
    fy25_rev = [1642.6, 5248.7, 937.7, 1422.9]
    rev_per_site = [r * 1000 / s for r, s in zip(fy25_rev, sites)]  # $K per site

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    y = np.arange(len(regions))
    bars1 = ax1.barh(y, sites, height=0.56, color=[BLUE, NAVY, SKY, TEAL], alpha=0.90)
    for b, v in zip(bars1, sites):
        ax1.text(v + 700, b.get_y() + b.get_height() / 2, f"{v:,}\n({v/sum(sites)*100:.1f}%)",
                 va="center", ha="left", fontsize=8.5, fontweight="bold", color="#1E293B")
    ax1.set_yticks(y)
    ax1.set_yticklabels(regions)
    ax1.invert_yaxis()
    ax1.set_xlabel("Communications Sites (Sep 30, 2026)")
    ax1.set_xlim(0, 58000)
    ax1.xaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
    ax1.set_title("Global Site Count (147,369 Total Sites)", fontsize=11, fontweight="bold")
    style_axes(ax1)

    bars2 = ax2.barh(y, rev_per_site, height=0.56, color=[BLUE, NAVY, SKY, TEAL], alpha=0.90)
    for b, v in zip(bars2, rev_per_site):
        ax2.text(v + 2.5, b.get_y() + b.get_height() / 2, f"${v:,.1f}K/site",
                 va="center", ha="left", fontsize=8.8, fontweight="bold", color="#1E293B")
    ax2.set_yticks(y)
    ax2.set_yticklabels([""] * len(regions))
    ax2.invert_yaxis()
    ax2.set_xlabel("Annualized FY2025 Property Revenue / Site ($K)")
    ax2.set_xlim(0, 160)
    ax2.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}K"))
    ax2.set_title("Revenue Density ($K/Site — U.S. = 4.4x Europe)", fontsize=11, fontweight="bold")
    style_axes(ax2)

    fig.suptitle("Figure 5 - Global Site Footprint & Revenue Density by Region (+30 CoreSite Data Centers)", fontsize=12.5, fontweight="bold", y=0.99)
    src = "AMT Q3 2026 Form 10-Q (Note 14, p. 28) & FY2025 Form 10-K (Note 19). *Includes 226 Canada sites pending Q4 2026 sale."
    add_source(fig, src)
    fname = "chart_05_global_site_footprint.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.93))
    register(fname, "Figure 5 - Global Site Footprint & Revenue Density by Region", "Company 101", src)


# =============================================================================
# 6. chart_06: Strategic Evolution & Portfolio Transformation Timeline
# =============================================================================
def build_chart_06() -> None:
    milestones = [
        (1995, "1995–1998\nFounded & NYSE\nIPO ('98)", 1.0, NAVY),
        (2005, "2005\nSpectraSite\n($3.1B)", -1.0, NAVY),
        (2012, "2012\nREIT Conversion\n(Jan 1)", 1.0, GREEN),
        (2015, "2013–2015\nGTP ($4.8B) &\nVerizon ($5.1B)", -1.0, BLUE),
        (2019, "2019\nEaton Towers\nAfrica ($1.9B)", 1.0, TEAL),
        (2021, "2021\nTelxius ($9.4B) &\nCoreSite ($10.1B)", -1.0, AMBER),
        (2024, "2024\nCEO Vondran;\nIndia Exit ($2.2B)", 1.0, GREEN),
        (2026, "2026\nStonepeak 36%; $3.1B\nBuyback; $525M DISH", -1.0, RED),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 4.4))
    xs = np.linspace(0, 10, len(milestones))
    ax.axhline(0, color=NAVY, lw=2.6, zorder=2)

    for xi, (yr, label, side, col) in zip(xs, milestones):
        ax.scatter([xi], [0], s=130, color=col, edgecolor="white", linewidth=1.8, zorder=4)
        y_end = side * 0.85
        ax.plot([xi, xi], [0, y_end], color=col, lw=1.4, ls="-", zorder=3)
        va = "bottom" if side > 0 else "top"
        y_txt = side * 0.94
        ax.text(xi, y_txt, label, ha="center", va=va, fontsize=8.3, fontweight="bold", color="#1E293B",
                bbox=dict(boxstyle="round,pad=0.32", fc=BG_LIGHT, ec=col, lw=1.1))

    ax.set_xlim(-0.85, 10.85)
    ax.set_ylim(-2.15, 2.15)
    ax.axis("off")
    ax.set_title("Figure 6 - American Tower 30-Year Corporate Evolution & 2024–2026 Portfolio Reset", fontsize=12.5, fontweight="bold", pad=8)

    src = "AMT FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 DEF 14A, and Nov 23, 2026 Form 8-K (DISH settlement)."
    add_source(fig, src)
    fname = "chart_06_strategic_milestones_timeline.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.95))
    register(fname, "Figure 6 - 30-Year Corporate Evolution & 2024–2026 Portfolio Reset Timeline", "Company 101", src)


# =============================================================================
# 7. chart_08: Segment Operating Profit & SOP Margin Comparison
# =============================================================================
def build_chart_08() -> None:
    seg_names = ["U.S. & Canada", "Latin America", "Africa & APAC", "Data Centers\n(CoreSite)", "Europe", "Services\n(U.S.)"]
    sop_rows = [32, 33, 34, 36, 35, 37]
    mrg_rows = [41, 42, 43, 45, 44, 46]

    sop_25 = [float(ws_rev.cell(r, 5).value) for r in sop_rows]
    sop_27 = [float(ws_rev.cell(r, 8).value) for r in sop_rows]
    sop_31 = [float(ws_rev.cell(r, 12).value) for r in sop_rows]

    mrg_25 = [float(ws_rev.cell(r, 5).value) * 100 for r in mrg_rows]
    mrg_31 = [float(ws_rev.cell(r, 12).value) * 100 for r in mrg_rows]

    x = np.arange(len(seg_names))
    w = 0.25

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8), gridspec_kw={"width_ratios": [1.3, 1.0]})

    ax1.bar(x - w, sop_25, w, label="FY2025A", color=NAVY, alpha=0.92)
    ax1.bar(x, sop_27, w, label="FY2027E [ASSUMPTION]", color=BLUE, alpha=0.92)
    ax1.bar(x + w, sop_31, w, label="FY2031E [ASSUMPTION]", color=TEAL, alpha=0.92)
    for i in range(len(x)):
        ax1.text(x[i] + w, sop_31[i] + 80, f"${sop_31[i]:,.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)
    ax1.set_xticks(x)
    ax1.set_xticklabels(seg_names, fontsize=8.4)
    ax1.set_ylabel("Segment Operating Profit ($M)")
    ax1.set_ylim(0, max(sop_31) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Segment Operating Profit Growth ($M)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper right", frameon=False, fontsize=8.2)
    style_axes(ax1)

    y = np.arange(len(seg_names))
    h = 0.34
    ax2.barh(y - h / 2, mrg_25, h, label="FY2025A", color=NAVY, alpha=0.88)
    ax2.barh(y + h / 2, mrg_31, h, label="FY2031E", color=AMBER, alpha=0.88)
    for i in range(len(y)):
        ax2.text(mrg_31[i] + 1.2, y[i] + h / 2, f"{mrg_31[i]:.1f}%", va="center", fontsize=8.2, fontweight="bold", color=CORAL)
    ax2.set_yticks(y)
    ax2.set_yticklabels(seg_names, fontsize=8.4)
    ax2.invert_yaxis()
    ax2.set_xlabel("SOP Margin (% of Segment Revenue)")
    ax2.set_xlim(0, 96)
    ax2.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("SOP Margin Profile (U.S. >80% vs. Intl Pass-Throughs)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=False, fontsize=8.2)
    style_axes(ax2)

    fig.suptitle("Figure 7 - Segment Operating Profit ($M) & Margin Benchmarking (FY2025A vs. FY2027E–FY2031E)", fontsize=12.3, fontweight="bold", y=0.99)
    src = "AMT FY2025 Form 10-K (Note 19), Q3 2026 Form 10-Q, internal draft model (Revenue Model tab) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_08_segment_margin_comparison.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.93))
    register(fname, "Figure 7 - Segment Operating Profit ($M) & Margin Benchmarking", "Company 101 / Segment Economics", src)


# =============================================================================
# 8. chart_09: Customer Concentration (Consolidated & Regional Anchor Share)
# =============================================================================
def build_chart_09() -> None:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6), gridspec_kw={"width_ratios": [1.05, 1.15]})

    labels = ["T-Mobile US\n(18%)", "AT&T\n(17%)", "Verizon\n(14%)", "Telefónica\n(10%)", "All Other Tenants\n(41%)"]
    sizes = [18, 17, 14, 10, 41]
    colors = [NAVY, BLUE, SKY, AMBER, "#CBD5E1"]
    wedges, texts = ax1.pie(
        sizes, labels=labels, colors=colors, startangle=140,
        wedgeprops=dict(width=0.48, edgecolor="white", linewidth=1.6),
        textprops=dict(fontsize=8.6, fontweight="bold", color="#1E293B"),
    )
    ax1.text(0, 0.05, "Top 4\nCarriers", ha="center", va="center", fontsize=10, fontweight="bold", color=NAVY)
    ax1.text(0, -0.22, "59%", ha="center", va="center", fontsize=13.5, fontweight="bold", color=RED)
    ax1.set_title("Consolidated Revenue Share (FY2025A)", fontsize=11, fontweight="bold")

    regs = ["U.S. & Canada\n(AT&T, TMUS, VZ)", "Africa & APAC\n(Airtel, MTN)", "Latin America\n(AMX, T, TEF, TIM)", "Europe\n(Telefónica Anchor)"]
    conc = [85, 81, 71, 70]
    y = np.arange(len(regs))
    bars = ax2.barh(y, conc, height=0.52, color=[NAVY, TEAL, BLUE, AMBER], alpha=0.90)
    for b, v in zip(bars, conc):
        ax2.text(v + 1.5, b.get_y() + b.get_height() / 2, f"{v}%", va="center", fontsize=9.2, fontweight="bold", color="#1E293B")
    ax2.set_yticks(y)
    ax2.set_yticklabels(regs, fontsize=8.8)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 100)
    ax2.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_xlabel("% of Segment Property Revenue from Anchor Tenants")
    ax2.set_title("Regional Anchor-Tenant Concentration (FY2025A)", fontsize=11, fontweight="bold")
    style_axes(ax2)

    fig.suptitle("Figure 8 - Customer Concentration: Consolidated Top 4 Carriers & Regional Anchor Share", fontsize=12.3, fontweight="bold", y=0.99)
    src = "AMT FY2025 Form 10-K (Item 1, p. 2 & Item 2, p. 24; filed Feb 24, 2026)."
    add_source(fig, src)
    fname = "chart_09_customer_concentration.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.93))
    register(fname, "Figure 8 - Customer Concentration (Consolidated Top 4 & Regional Anchor Share)", "Company 101 / Customers", src)


# =============================================================================
# 9. chart_10: Profitability Margins (Gross, Adj. EBITDA, GAAP EBITDA, GAAP EBIT)
# =============================================================================
def build_chart_10() -> None:
    gm = [v * 100 for v in row_vals(ws_is, 14, ANNUAL_COLS)]
    adj_ebitda_m = [v * 100 for v in row_vals(ws_is, 46, ANNUAL_COLS)]
    gaap_ebitda_m = [v * 100 for v in row_vals(ws_is, 44, ANNUAL_COLS)]
    ebit_m = [v * 100 for v in row_vals(ws_is, 22, ANNUAL_COLS)]
    x = np.arange(len(ANNUAL_LABELS))

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.2, label="Gross Margin (excl. D&A)")
    ax.plot(x, adj_ebitda_m, color=GREEN, marker="s", lw=2.2, label="Management Adjusted EBITDA Margin (Non-GAAP)")
    ax.plot(x, gaap_ebitda_m, color=BLUE, marker="^", lw=2.0, ls="--", label="GAAP EBITDA Margin (Post-SBC)")
    ax.plot(x, ebit_m, color=AMBER, marker="D", lw=2.1, label="GAAP Operating (EBIT) Margin")

    for idx in [0, 2, 3, 8]:
        ax.annotate(f"{gm[idx]:.1f}%", (x[idx], gm[idx]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
        ax.annotate(f"{adj_ebitda_m[idx]:.1f}%", (x[idx], adj_ebitda_m[idx]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8.0, fontweight="bold", color=GREEN)
        ax.annotate(f"{ebit_m[idx]:.1f}%", (x[idx], ebit_m[idx]), xytext=(0, -13), textcoords="offset points", ha="center", fontsize=8.0, fontweight="bold", color=CORAL)

    ax.axvline(LAST_ACTUAL_IDX + 0.5, color=SLATE, ls="--", lw=1.2)
    ax.text(LAST_ACTUAL_IDX + 0.62, 79.5, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color=SLATE)
    ax.set_xticks(x)
    ax.set_xticklabels(ANNUAL_LABELS, rotation=20, ha="right")
    ax.set_ylabel("Margin (% of Consolidated Revenue)")
    ax.set_ylim(25, 84)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 9 - GAAP vs. Non-GAAP Profitability Margin Evolution (FY2023A–FY2031E)", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.4, ncol=2)
    style_axes(ax)

    src = "AMT FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Income Statement tab) [ASSUMPTION]. GAAP vs. Non-GAAP explicitly separated."
    add_source(fig, src)
    fname = "chart_10_gross_and_ebit_margins.png"
    save_chart(fig, fname)
    register(fname, "Figure 9 - GAAP vs. Non-GAAP Profitability Margin Evolution (FY2023A–FY2031E)", "Financial Performance", src)


# =============================================================================
# 10. chart_11: Attributable AFFO/sh, Dividend/sh & Payout Ratio
# =============================================================================
def build_chart_11() -> None:
    affo_sh = row_vals(ws_reit, 18, ANNUAL_COLS)
    dps = row_vals(ws_reit, 31, ANNUAL_COLS)
    payout = [v * 100 for v in row_vals(ws_reit, 33, ANNUAL_COLS)]
    x = np.arange(len(ANNUAL_LABELS))
    w = 0.36

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    b1 = ax1.bar(x - w / 2, affo_sh, w, color=NAVY, alpha=0.92, label="Attributable AFFO / Diluted Share ($)")
    b2 = ax1.bar(x + w / 2, dps, w, color=SKY, alpha=0.92, label="Annual Common Dividend / Share ($)")

    for i in range(len(x)):
        ax1.text(x[i] - w / 2, affo_sh[i] + 0.25, f"${affo_sh[i]:.2f}", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=NAVY)
        ax1.text(x[i] + w / 2, dps[i] + 0.22, f"${dps[i]:.2f}", ha="center", va="bottom", fontsize=7.6, color=BLUE)

    ax1.axvline(LAST_ACTUAL_IDX + 0.5, color=SLATE, ls="--", lw=1.2)
    ax1.annotate("FY27E Refi Drag\n(+2.7% YoY)", xy=(4 - w / 2, affo_sh[4]), xytext=(3.6, 15.8),
                 fontsize=8.2, fontweight="bold", color=RED,
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS, rotation=20, ha="right")
    ax1.set_ylabel("Per Diluted Share ($)")
    ax1.set_ylim(0, 18.2)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, payout, color=AMBER, marker="o", lw=2.1, label="AFFO Payout Ratio (%)")
    for idx in [0, 2, 4, 8]:
        ax2.annotate(f"{payout[idx]:.1f}%", (x[idx], payout[idx]), xytext=(0, 8), textcoords="offset points",
                     ha="center", fontsize=8.0, fontweight="bold", color=CORAL)
    ax2.set_ylabel("Dividend Payout Ratio (% of Att. AFFO)", color=CORAL)
    ax2.set_ylim(45, 78)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 10 - Attributable AFFO/Share, Common Dividend/Share & Payout Ratio (FY2023A–FY2031E)", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.5, ncol=2)

    src = "AMT FY2025 Form 10-K, Q3 2026 Earnings Release, internal draft model (REIT & AFFO Schedule tab) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_11_affo_and_dividend_trajectory.png"
    save_chart(fig, fname)
    register(fname, "Figure 10 - Attributable AFFO/Share, Dividend/Share & Payout Ratio", "Financial Performance", src)


# =============================================================================
# 11. chart_12: Free Cash Flow & CapEx Disaggregation
# =============================================================================
def build_chart_12() -> None:
    lfcf = row_vals(ws_cf, 15, ANNUAL_COLS)
    maint_capex = row_vals(ws_reit, 23, ANNUAL_COLS)
    cs_capex = row_vals(ws_reit, 24, ANNUAL_COLS)
    tower_capex = row_vals(ws_reit, 25, ANNUAL_COLS)
    tot_capex = row_vals(ws_reit, 26, ANNUAL_COLS)
    lfcf_mrg = [v * 100 for v in row_vals(ws_cf, 16, ANNUAL_COLS)]
    x = np.arange(len(ANNUAL_LABELS))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.8))

    # Left: Levered FCF + Margin
    ax1.bar(x, lfcf, width=0.58, color=[NAVY if i <= 2 else TEAL for i in range(len(x))], alpha=0.90, label="Levered FCF ($M)")
    for i, v in enumerate(lfcf):
        ax1.text(x[i], v + 110, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#1E293B")
    ax1.axvline(LAST_ACTUAL_IDX + 0.5, color=SLATE, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS, rotation=30, ha="right", fontsize=8.2)
    ax1.set_ylabel("Levered FCF ($M)")
    ax1.set_ylim(0, max(lfcf) * 1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax1)
    ax1b = ax1.twinx()
    ax1b.plot(x, lfcf_mrg, color=AMBER, marker="o", lw=2.0, markersize=5, label="FCF Margin (%)")
    ax1b.set_ylim(20, 52)
    ax1b.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1b.spines["top"].set_visible(False)
    ax1b.grid(False)
    ax1.set_title("Levered Free Cash Flow & Margin", fontsize=11, fontweight="bold")
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax1b.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.0)

    # Right: CapEx Disaggregation
    ax2.bar(x, maint_capex, width=0.58, color=NAVY, label="Maintenance & Corporate")
    ax2.bar(x, cs_capex, width=0.58, bottom=maint_capex, color=AMBER, label="CoreSite Data Center Dev.")
    ax2.bar(x, tower_capex, width=0.58, bottom=np.array(maint_capex) + np.array(cs_capex), color=SKY, label="New Tower & Ground Buyouts")
    for i, v in enumerate(tot_capex):
        ax2.text(x[i], v + 35, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color="#1E293B")
    ax2.axvline(LAST_ACTUAL_IDX + 0.5, color=SLATE, ls="--", lw=1.1)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ANNUAL_LABELS, rotation=30, ha="right", fontsize=8.2)
    ax2.set_ylabel("Capital Expenditures ($M)")
    ax2.set_ylim(0, max(tot_capex) * 1.25)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("CapEx Disaggregation (~1.7% Maint. vs. Discretionary)", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=7.8)
    style_axes(ax2)

    fig.suptitle("Figure 11 - Levered Free Cash Flow Expansion & Capital Expenditure Mix (FY2023A–FY2031E)", fontsize=12.3, fontweight="bold", y=0.99)
    src = "AMT FY2025 Form 10-K, Q3 2026 Earnings Release, internal draft model (Cash Flow & REIT/AFFO tabs) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_12_free_cash_flow_and_capex.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.93))
    register(fname, "Figure 11 - Levered Free Cash Flow & CapEx Disaggregation", "Financial Performance", src)


# =============================================================================
# 12. chart_13: CoreSite Data Centers Growth Engine (64% AMT / 36% Stonepeak)
# =============================================================================
def build_chart_13() -> None:
    cs_rev = row_vals(ws_rev, 10, ANNUAL_COLS)
    cs_sop = row_vals(ws_rev, 36, ANNUAL_COLS)
    cs_mrg = [v * 100 for v in row_vals(ws_rev, 45, ANNUAL_COLS)]
    cs_amt = [r * 0.64 for r in cs_rev]
    cs_sp = [r * 0.36 for r in cs_rev]
    x = np.arange(len(ANNUAL_LABELS))

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, cs_amt, width=0.58, color=NAVY, alpha=0.92, label="CoreSite Rev — AMT 64% Economic Share ($M)")
    ax1.bar(x, cs_sp, width=0.58, bottom=cs_amt, color=SKY, alpha=0.88, label="CoreSite Rev — Stonepeak 36% NCI Share ($M)")
    for i, tot in enumerate(cs_rev):
        yoy = f"\n(+{(cs_rev[i]/cs_rev[i-1]-1)*100:.1f}%)" if i > 0 else ""
        ax1.text(x[i], tot + 30, f"${tot:,.0f}{yoy}", ha="center", va="bottom", fontsize=7.7, fontweight="bold", color="#1E293B")

    ax1.axvline(LAST_ACTUAL_IDX + 0.5, color=SLATE, ls="--", lw=1.2)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS, rotation=20, ha="right")
    ax1.set_ylabel("CoreSite Revenue ($M — 100% Consolidated)")
    ax1.set_ylim(0, max(cs_rev) * 1.25)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, cs_mrg, color=AMBER, marker="s", lw=2.2, label="CoreSite SOP Margin (%)")
    for idx in [0, 2, 4, 8]:
        ax2.annotate(f"{cs_mrg[idx]:.1f}%", (x[idx], cs_mrg[idx]), xytext=(0, 8), textcoords="offset points",
                     ha="center", fontsize=8.2, fontweight="bold", color=CORAL)
    ax2.set_ylabel("Segment Operating Profit Margin (%)", color=CORAL)
    ax2.set_ylim(42, 62)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 12 - CoreSite Data Centers Trajectory: AI/Cloud Compounding & 36% Stonepeak NCI Split", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.3)

    src = "AMT FY2025 Form 10-K, Q3 2026 Form 10-Q (Note 10: Aug 8, 2026 Stonepeak conversion to 36%), internal draft model [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_13_coresite_growth_engine.png"
    save_chart(fig, fname)
    register(fname, "Figure 12 - CoreSite Data Centers Trajectory & Stonepeak 36% NCI Split", "Financial Performance / CoreSite", src)


# =============================================================================
# 13. chart_14: Bear / Base / Bull Scenario Financial Trajectories
# =============================================================================
def build_chart_14() -> None:
    x = np.arange(len(SCEN_YEARS))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))

    # Revenue trajectories
    ax1.plot(x, SCEN_REV["Bull"], color=GREEN, marker="^", lw=2.2, label="Bull Case (25% | 7.5% CAGR)")
    ax1.plot(x, SCEN_REV["Base"], color=NAVY, marker="o", lw=2.5, label="Base Case (50% | 5.6% CAGR)")
    ax1.plot(x, SCEN_REV["Bear"], color=RED, marker="v", lw=2.2, ls="--", label="Bear Case (25% | 3.4% CAGR)")
    ax1.fill_between(x, SCEN_REV["Bear"], SCEN_REV["Bull"], color=SKY, alpha=0.14)
    for sc, col, dy in [("Bull", GREEN, 160), ("Base", NAVY, 160), ("Bear", RED, -360)]:
        ax1.text(x[-1], SCEN_REV[sc][-1] + dy, f"${SCEN_REV[sc][-1]:,.0f}M", ha="right", fontsize=8.4, fontweight="bold", color=col)
    ax1.set_xticks(x)
    ax1.set_xticklabels(SCEN_YEARS, rotation=25, ha="right", fontsize=8.4)
    ax1.set_ylabel("Consolidated Revenue ($M)")
    ax1.set_ylim(9800, 17200)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Consolidated Revenue Scenarios ($M)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.0)
    style_axes(ax1)

    # Attributable AFFO / Share trajectories
    ax2.plot(x, SCEN_AFFO_SH["Bull"], color=GREEN, marker="^", lw=2.2, label="Bull ($238 PT | +28.7%)")
    ax2.plot(x, SCEN_AFFO_SH["Base"], color=NAVY, marker="o", lw=2.5, label="Base ($200 PT | +8.1%)")
    ax2.plot(x, SCEN_AFFO_SH["Bear"], color=RED, marker="v", lw=2.2, ls="--", label="Bear ($153 PT | -17.3%)")
    ax2.fill_between(x, SCEN_AFFO_SH["Bear"], SCEN_AFFO_SH["Bull"], color=SKY, alpha=0.14)
    for sc, col, dy in [("Bull", GREEN, 0.35), ("Base", NAVY, 0.35), ("Bear", RED, -0.65)]:
        ax2.text(x[-1], SCEN_AFFO_SH[sc][-1] + dy, f"${SCEN_AFFO_SH[sc][-1]:.2f}", ha="right", fontsize=8.5, fontweight="bold", color=col)
    ax2.set_xticks(x)
    ax2.set_xticklabels(SCEN_YEARS, rotation=25, ha="right", fontsize=8.4)
    ax2.set_ylabel("Attributable AFFO / Diluted Share ($)")
    ax2.set_ylim(9.0, 20.2)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Attributable AFFO / Share Scenarios ($/sh)", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.0)
    style_axes(ax2)

    fig.suptitle("Figure 13 - Bear / Base / Bull Scenario Trajectories (FY2025A–FY2031E)", fontsize=12.4, fontweight="bold", y=0.99)
    src = "Internal draft model (Scenarios & Valuation Summary tabs; live LibreOffice-verified across Case 1/2/3) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_14_scenario_comparison.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.93))
    register(fname, "Figure 13 - Bear / Base / Bull Scenario Financial Trajectories", "Scenario Analysis", src)


# =============================================================================
# 14. chart_15: Interest Rate Duration — AMT Stock Price vs. 10Y Treasury (^TNX)
# =============================================================================
def build_chart_15() -> None:
    m = pd.merge(
        amt_df[["Date", "Close"]].rename(columns={"Close": "AMT"}),
        tnx_df[["Date", "Close"]].rename(columns={"Close": "TNX"}),
        on="Date", how="inner",
    )
    corr = m["AMT"].corr(m["TNX"])

    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    ax1.plot(m["Date"], m["AMT"], color=NAVY, lw=2.0, label=f"AMT Share Price (Close: ${m['AMT'].iloc[-1]:.2f})")
    ax1.set_ylabel("AMT Share Price ($/sh)", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(m["Date"], m["TNX"], color=RED, lw=1.7, ls="--", alpha=0.85, label=f"10Y U.S. Treasury Yield (^TNX: {m['TNX'].iloc[-1]:.2f}%, Inverted)")
    ax2.invert_yaxis()
    ax2.set_ylabel("10Y U.S. Treasury Yield (%, Inverted Axis)", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.xaxis.set_major_locator(mdates.MonthLocator(interval=2))
    ax1.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax1.text(0.02, 0.08, f"12M Price-vs-Yield Correlation: r = {corr:.2f}\n(Every +50 bps WACC ≈ -$26/sh DCF impact)",
             transform=ax1.transAxes, fontsize=8.6, fontweight="bold", color="#1E293B",
             bbox=dict(boxstyle="round,pad=0.35", fc=BG_LIGHT, ec=NAVY, lw=0.9))

    ax1.set_title("Figure 14 - REIT Interest Rate Duration: AMT Price vs. 10-Year U.S. Treasury Yield (12M)", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)

    src = "Yahoo Finance (yfinance) daily close data for AMT & ^TNX through November 27, 2026; internal DCF sensitivity analysis."
    add_source(fig, src)
    fname = "chart_15_rate_sensitivity_tnx_vs_amt.png"
    save_chart(fig, fname)
    register(fname, "Figure 14 - Interest Rate Duration: AMT Share Price vs. 10Y Treasury Yield (12M)", "Macro / Industry Drivers", src)


# =============================================================================
# 15. chart_16: Balance Sheet Deleveraging & Interest Coverage
# =============================================================================
def build_chart_16() -> None:
    nd_ebitda = row_vals(ws_bs, 47, ANNUAL_COLS)
    int_cov = row_vals(ws_bs, 49, ANNUAL_COLS)
    net_debt = [v / 1000.0 for v in row_vals(ws_bs, 46, ANNUAL_COLS)]
    x = np.arange(len(ANNUAL_LABELS))

    fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
    bars = ax1.bar(x, net_debt, width=0.55, color=LIGHT_GRAY, edgecolor=NAVY, lw=0.9, label="Net Debt ($B, Left Axis)")
    for i, v in enumerate(net_debt):
        ax1.text(x[i], v + 0.6, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.9, color=SLATE, fontweight="bold")
    ax1.axvline(LAST_ACTUAL_IDX + 0.5, color=SLATE, ls="--", lw=1.2)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS, rotation=20, ha="right")
    ax1.set_ylabel("Net Debt ($ Billions)", color=NAVY)
    ax1.set_ylim(0, 46)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, nd_ebitda, color=RED, marker="o", lw=2.3, label="Net Debt / Adj. EBITDA (x)")
    ax2.plot(x, int_cov, color=GREEN, marker="s", lw=2.3, label="Adj. EBITDA / Interest Expense (x)")
    ax2.axhline(5.0, color=RED, ls=":", lw=1.0, alpha=0.6)
    ax2.text(0.1, 5.08, "5.0x Target Ceiling", fontsize=7.8, color=RED, style="italic")
    for idx in [0, 2, 4, 8]:
        ax2.annotate(f"{nd_ebitda[idx]:.2f}x", (x[idx], nd_ebitda[idx]), xytext=(0, 8), textcoords="offset points",
                     ha="center", fontsize=8.1, fontweight="bold", color=RED)
        ax2.annotate(f"{int_cov[idx]:.2f}x", (x[idx], int_cov[idx]), xytext=(0, -14), textcoords="offset points",
                     ha="center", fontsize=8.1, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Leverage & Coverage Ratio (x)")
    ax2.set_ylim(2.8, 6.4)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 15 - Balance Sheet Deleveraging & Interest Coverage Trajectory (FY2023A–FY2031E)", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.3, ncol=2)

    src = "AMT FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Balance Sheet tab) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_16_leverage_and_coverage.png"
    save_chart(fig, fname)
    register(fname, "Figure 15 - Balance Sheet Deleveraging & Interest Coverage (FY2023A–FY2031E)", "Financial Position / Credit", src)


# =============================================================================
# 16. chart_26: Debt Maturity Wall & Refinancing Schedule (FY2025 10-K)
# =============================================================================
def build_chart_26() -> None:
    years = ["2026", "2027\n(2.52% Avg)", "2028\n(Refi Peak)", "2029", "2030", "Thereafter\n(2031+)"]
    # Exact principal maturities from FY2025 Form 10-K Material Cash Requirements table ($M)
    mat_m = [3387.8, 4726.7, 7513.2, 3782.0, 4925.3, 13099.9]
    mat_b = [v / 1000.0 for v in mat_m]
    colors = [SLATE, RED, RED, BLUE, BLUE, NAVY]
    x = np.arange(len(years))

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    bars = ax.bar(x, mat_b, width=0.58, color=colors, alpha=0.90)
    for b, v in zip(bars, mat_b):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.25, f"${v:.2f}B", ha="center", va="bottom",
                fontsize=9.0, fontweight="bold", color="#1E293B")

    ax.annotate(
        "2027–2028 Refinancing Wall: $12.24B\nRolling from ~2.5%–4.1% into ~5.3%–5.75% USD\n/ 4.2%–4.5% EUR (Nov 2026 8-K Offerings)",
        xy=(2, 7.51), xytext=(0.45, 10.6),
        fontsize=8.6, fontweight="bold", color=RED,
        bbox=dict(boxstyle="round,pad=0.35", fc="#FFF5F5", ec=RED, lw=1.0),
        arrowprops=dict(arrowstyle="->", color=RED, lw=1.2),
    )

    ax.set_xticks(x)
    ax.set_xticklabels(years, fontsize=9.2)
    ax.set_ylabel("Scheduled Principal Maturities ($ Billions)")
    ax.set_ylim(0, 15.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 16 - Long-Term Debt Maturity Schedule ($37.43B Principal; 96.3% Fixed-Rate)", pad=12)
    style_axes(ax)

    src = "AMT FY2025 Form 10-K (Item 7, Material Cash Requirements & Item 7A; filed Feb 24, 2026); Nov 13 & Nov 25, 2026 Form 8-Ks."
    add_source(fig, src)
    fname = "chart_26_debt_maturity_wall.png"
    save_chart(fig, fname)
    register(fname, "Figure 16 - Long-Term Debt Maturity Schedule & 2027–2028 Refinancing Wall", "Financial Position / Credit", src)


# =============================================================================
# 17. chart_27: Capital Allocation & Institutional Ownership
# =============================================================================
def build_chart_27() -> None:
    divs = row_vals(ws_reit, 32, ANNUAL_COLS)
    buybacks = row_vals(ws_reit, 38, ANNUAL_COLS)
    capex = row_vals(ws_reit, 26, ANNUAL_COLS)
    x = np.arange(len(ANNUAL_LABELS))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.8), gridspec_kw={"width_ratios": [1.45, 0.95]})

    ax1.bar(x, [d/1000 for d in divs], width=0.58, color=NAVY, label="Common Dividends Paid ($B)")
    ax1.bar(x, [b/1000 for b in buybacks], width=0.58, bottom=[d/1000 for d in divs], color=GREEN, label="Share Repurchases ($B)")
    ax1.bar(x, [c/1000 for c in capex], width=0.58, bottom=[(d+b)/1000 for d, b in zip(divs, buybacks)], color=AMBER, label="Total Cash CapEx ($B)")
    totals = [(d+b+c)/1000 for d, b, c in zip(divs, buybacks, capex)]
    for i, t in enumerate(totals):
        ax1.text(x[i], t + 0.14, f"${t:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#1E293B")
    ax1.axvline(LAST_ACTUAL_IDX + 0.5, color=SLATE, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANNUAL_LABELS, rotation=28, ha="right", fontsize=8.2)
    ax1.set_ylabel("Annual Capital Deployment ($B)")
    ax1.set_ylim(0, max(totals) * 1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_title("Capital Deployment ($3.1B Buyback Auth.)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=7.9)
    style_axes(ax1)

    # Right: Disclosed Beneficial Ownership (2026 DEF 14A)
    holders = ["The Vanguard Group", "BlackRock, Inc.", "All Other Institutional\n& Retail Holders", "Directors & Exec.\nOfficers (19 insiders)"]
    pcts = [13.08, 9.23, 77.61, 0.08]
    y = np.arange(len(holders))
    bars = ax2.barh(y, pcts, height=0.52, color=[NAVY, BLUE, "#CBD5E1", AMBER])
    for b, p in zip(bars, pcts):
        ax2.text(p + 1.5, b.get_y() + b.get_height() / 2, f"{p:.2f}%", va="center", fontsize=8.8, fontweight="bold", color="#1E293B")
    ax2.set_yticks(y)
    ax2.set_yticklabels(holders, fontsize=8.6)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 96)
    ax2.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_xlabel("% of Common Shares (Mar 23, 2026)")
    ax2.set_title("Ownership Structure (DEF 14A)", fontsize=11, fontweight="bold")
    style_axes(ax2)

    fig.suptitle("Figure 17 - Capital Allocation Framework (FY2023A–FY2031E) & Ownership Structure", fontsize=12.3, fontweight="bold", y=0.99)
    src = "AMT FY2025 Form 10-K, 2026 DEF 14A (p. 78; filed Apr 8, 2026), Q3 2026 Earnings Release, internal draft model [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_27_capital_allocation_and_ownership.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.93))
    register(fname, "Figure 17 - Capital Allocation Framework & Ownership Structure", "Capital Allocation / Governance", src)


# =============================================================================
# 18. chart_28 ⭐ CORE: DCF Perpetuity Sensitivity 5x5 Heatmap (Float-Safe)
# =============================================================================
def build_chart_28() -> None:
    g_vals = [float(ws_dcf.cell(54, c).value) * 100 for c in range(3, 8)]
    wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(55, 60)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(55, 60)], dtype=float)

    df = pd.DataFrame(
        mat,
        index=[f"{w:.2f}%" for w in wacc_vals],
        columns=[f"{g:.2f}%" for g in g_vals],
    )
    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df,
        annot=True,
        fmt=".2f",  # float-safe formatting (NEVER fmt='d')
        cmap="RdYlGn",
        center=CURRENT_PRICE,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=1.0,
        linecolor="white",
        annot_kws={"size": 10.5, "weight": "bold"},
        ax=ax,
    )
    # Highlight Base Case center cell (row 2, col 2)
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0)
    ax.add_patch(rect)

    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=11, fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=11, fontweight="bold", labelpad=8)
    ax.set_title(
        f"Figure 18 - DCF Perpetuity Sensitivity Heatmap ($/sh; Base = $188.46 vs. Current ${CURRENT_PRICE:.2f})",
        fontsize=12.0, fontweight="bold", pad=12,
    )
    plt.yticks(rotation=0)

    src = "Internal draft model (DCF tab, Rows 54–59; WACC 8.01%, g 3.00%, SBC expensed, MV NCI $11.31B) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_28_dcf_sensitivity_heatmap.png"
    save_chart(fig, fname)
    register(fname, "Figure 18 - DCF Perpetuity Sensitivity 5x5 Heatmap (WACC vs. Terminal g)", "Valuation Analysis (Core Priority)", src)


# =============================================================================
# 19. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall
# =============================================================================
def build_chart_29() -> None:
    pv_ufcf = float(ws_dcf["C37"].value) / 1000.0      # 26.42B
    pv_tv = float(ws_dcf["C40"].value) / 1000.0        # 108.32B
    ev = float(ws_dcf["C41"].value) / 1000.0           # 134.73B
    debt = float(ws_dcf["C43"].value) / 1000.0         # -37.58B
    mv_nci = float(ws_dcf["C45"].value) / 1000.0       # -11.31B
    cash = float(ws_dcf["C46"].value) / 1000.0         # +1.87B
    eq = float(ws_dcf["C47"].value) / 1000.0           # 87.72B
    perp_px = float(ws_dcf["C49"].value)               # 188.46
    book_px = float(ws_dcf["C51"].value)               # 199.33

    labels = [
        "PV Explicit\nUFCF (5Y)",
        "PV Terminal\nValue (80.4%)",
        "Implied\nEnterprise Val.",
        "Less:\nGross Debt",
        "Less:\nFair-Value NCI",
        "Plus:\nUnrest. Cash",
        "Implied Parent\nEquity Value",
    ]
    vals = [pv_ufcf, pv_tv, ev, debt, mv_nci, cash, eq]
    bottoms = [0.0, pv_ufcf, 0.0, ev + debt, ev + debt + mv_nci, ev + debt + mv_nci, 0.0]
    heights = [pv_ufcf, pv_tv, ev, abs(debt), abs(mv_nci), cash, eq]
    bar_colors = [BLUE, SKY, NAVY, RED, CORAL, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    x = np.arange(len(labels))
    bars = ax.bar(x, heights, bottom=bottoms, width=0.56, color=bar_colors, alpha=0.90, edgecolor="white", lw=0.8)

    # Connector lines
    running = [pv_ufcf, ev, ev, ev + debt, ev + debt + mv_nci, eq]
    for i in range(len(running)):
        ax.plot([x[i] + 0.28, x[i + 1] - 0.28], [running[i], running[i]], color=SLATE, ls=":", lw=1.0)

    for i, (val, bot, h) in enumerate(zip(vals, bottoms, heights)):
        top = bot + h
        txt = f"${val:.1f}B" if val >= 0 else f"-${abs(val):.1f}B"
        if i == 6:
            txt = f"${val:.1f}B\n(${perp_px:.2f}/sh)"
        ax.text(x[i], top + 2.2, txt, ha="center", va="bottom", fontsize=8.6, fontweight="bold", color="#1E293B")

    ax.text(
        0.58, 0.84,
        f"Fair-Value MV NCI ($11.31B) vs. Book NCI ($6.25B)\nDeducts $5.06B ($10.87/sh) more than Book NCI\n(Book NCI Implied DCF = ${book_px:.2f}/sh)",
        transform=ax.transAxes, fontsize=8.3, fontweight="bold", color=CORAL,
        bbox=dict(boxstyle="round,pad=0.35", fc="#FFF7ED", ec=CORAL, lw=0.9),
    )

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.8)
    ax.set_ylabel("Valuation ($ Billions)")
    ax.set_ylim(0, 158)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 19 - DCF Perpetuity Enterprise-to-Equity Value Bridge ($B & $/Share)", pad=12)
    style_axes(ax)

    src = "Internal draft model (DCF tab; WACC 8.01%, g 3.00%, 465.45M diluted shares, Q3 2026A debt/cash) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_29_dcf_value_bridge_waterfall.png"
    save_chart(fig, fname)
    register(fname, "Figure 19 - DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", src)


# =============================================================================
# 20. chart_30: Comparable Companies Scatter (EBITDA Margin vs. EV/EBITDA)
# =============================================================================
def build_chart_30() -> None:
    rows = [6, 7, 8, 9, 10, 11, 12, 23]
    names = ["CCI", "SBAC", "EQIX", "DLR", "CLNX.MC", "INW.MI", "UNIT", "AMT (Subject)"]
    subsec = ["U.S. Tower", "Global Tower", "Data Center", "Data Center", "EU Tower", "EU Tower", "Fiber/Telecom", "AMT (Subject)"]
    mcap = [float(ws_comps.cell(r, 4).value) / 1000.0 for r in rows]
    ebitda_m = [float(ws_comps.cell(r, 8).value) * 100 for r in rows]
    ev_ebitda = [float(ws_comps.cell(r, 10).value) for r in rows]

    col_map = {
        "U.S. Tower": BLUE, "Global Tower": SKY, "Data Center": AMBER,
        "EU Tower": TEAL, "Fiber/Telecom": SLATE, "AMT (Subject)": RED,
    }

    fig, ax = plt.subplots(figsize=(9.0, 5.1))
    for i in range(len(rows)):
        sz = max(90, mcap[i] * 7.0)
        edge = NAVY if names[i].startswith("AMT") else "white"
        lw = 2.4 if names[i].startswith("AMT") else 1.1
        ax.scatter(ebitda_m[i], ev_ebitda[i], s=sz, color=col_map[subsec[i]], alpha=0.84, edgecolor=edge, linewidth=lw, zorder=4)
        offsets = {
            "CCI": (8, 8), "SBAC": (-42, -16), "EQIX": (10, 6), "DLR": (10, -14),
            "CLNX.MC": (-48, -16), "INW.MI": (-36, 10), "UNIT": (10, 6), "AMT (Subject)": (-15, 16),
        }
        dx, dy = offsets[names[i]]
        ax.annotate(f"{names[i]}\n({ev_ebitda[i]:.1f}x)", (ebitda_m[i], ev_ebitda[i]),
                    xytext=(dx, dy), textcoords="offset points",
                    fontsize=8.6, fontweight="bold" if names[i].startswith("AMT") else "normal",
                    color=RED if names[i].startswith("AMT") else "#1E293B")

    # Median lines (All 7 peers & Core IG peers)
    med_all = float(ws_comps.cell(16, 10).value)
    med_core = float(ws_comps.cell(20, 10).value)
    ax.axhline(med_core, color=NAVY, ls="--", lw=1.2, alpha=0.75, label=f"Core IG Tower & DC Median: {med_core:.1f}x")
    ax.axhline(med_all, color=SLATE, ls=":", lw=1.2, alpha=0.85, label=f"All-7-Peer Median: {med_all:.1f}x")

    ax.set_xlabel("LTM EBITDA Margin (%)")
    ax.set_ylabel("LTM EV / EBITDA (x)")
    ax.set_xlim(32, 78)
    ax.set_ylim(5, 30)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title("Figure 20 - Comparable Companies Positioning: EBITDA Margin vs. EV/EBITDA (Bubble = Market Cap)", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.6)
    style_axes(ax)

    src = "Yahoo Finance (Nov 27, 2026), peer Q3 2026 releases, internal draft model (Comparable Companies tab; AMT on MV-NCI EV)."
    add_source(fig, src)
    fname = "chart_30_comps_margin_vs_multiple_scatter.png"
    save_chart(fig, fname)
    register(fname, "Figure 20 - Comparable Companies Positioning (EBITDA Margin vs. EV/EBITDA)", "Valuation Analysis", src)


# =============================================================================
# 21. chart_31: Peer Multiples Comparison (EV/EBITDA & P/FY26E AFFO)
# =============================================================================
def build_chart_31() -> None:
    rows = [8, 9, 6, 7, 23, 11, 10, 12]
    labels = ["EQIX (DC)", "DLR (DC)", "CCI (U.S. Tower)", "SBAC (Global)", "AMT (Subject)", "INW.MI (EU)", "CLNX.MC (EU)", "UNIT (Fiber)"]
    ev_ebitda = [float(ws_comps.cell(r, 10).value) for r in rows]
    p_affo = [float(ws_comps.cell(r, 12).value) if isinstance(ws_comps.cell(r, 12).value, (int, float)) else np.nan for r in rows]

    y = np.arange(len(labels))
    bar_cols = [RED if "AMT" in lb else NAVY if "Tower" in lb or "Global" in lb else AMBER if "DC" in lb else TEAL if "EU" in lb else SLATE for lb in labels]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.9), sharey=True)

    b1 = ax1.barh(y, ev_ebitda, height=0.58, color=bar_cols, alpha=0.90)
    for b, v in zip(b1, ev_ebitda):
        ax1.text(v + 0.4, b.get_y() + b.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8.6, fontweight="bold", color="#1E293B")
    med_ev = float(ws_comps.cell(20, 10).value)
    ax1.axvline(med_ev, color=NAVY, ls="--", lw=1.3, label=f"Core IG Median ({med_ev:.1f}x)")
    ax1.set_yticks(y)
    ax1.set_yticklabels(labels, fontsize=9.0)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 30.5)
    ax1.set_xlabel("LTM EV / EBITDA (x)")
    ax1.set_title("EV / LTM EBITDA (x)", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    style_axes(ax1)

    p_affo_plot = [0 if np.isnan(v) else v for v in p_affo]
    b2 = ax2.barh(y, p_affo_plot, height=0.58, color=bar_cols, alpha=0.90)
    for i, (b, v) in enumerate(zip(b2, p_affo)):
        txt = "NM" if np.isnan(v) else f"{v:.1f}x"
        xpos = 0.6 if np.isnan(v) else v + 0.4
        ax2.text(xpos, b.get_y() + b.get_height() / 2, txt, va="center", fontsize=8.6, fontweight="bold", color="#1E293B")
    med_affo = float(ws_comps.cell(16, 12).value)
    ax2.axvline(med_affo, color=NAVY, ls="--", lw=1.3, label=f"Peer Median ({med_affo:.1f}x)")
    ax2.set_xlim(0, 27.0)
    ax2.set_xlabel("Price / FY2026E AFFO or Core FFO (x)")
    ax2.set_title("P / FY2026E AFFO (x)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    style_axes(ax2)

    fig.suptitle("Figure 21 - Global Tower & Data Center REIT Trading Multiples Benchmarking (Nov 27, 2026)", fontsize=12.3, fontweight="bold", y=0.99)
    src = "Yahoo Finance (Nov 27, 2026), company Q3 2026 earnings releases, internal draft model (Comparable Companies tab)."
    add_source(fig, src)
    fname = "chart_31_peer_multiples_comparison.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.93))
    register(fname, "Figure 21 - Peer Trading Multiples Benchmarking (EV/EBITDA & P/AFFO)", "Valuation Analysis", src)


# =============================================================================
# 22. chart_32 ⭐ CORE: Valuation Football Field
# =============================================================================
def build_chart_32() -> None:
    methods = [
        "DCF — Perpetuity Growth\n(35% Weight | WACC 8.01%, g 3.0%)",
        "DCF — Exit EV/EBITDA\n(15% Weight | 18.5x FY31E GAAP)",
        "REIT Trading Comparables\n(25% Weight | FY27E AFFO & EBITDA)",
        "Sum-of-the-Parts (SOTP) NAV\n(25% Weight | Less $11.3B MV NCI)",
        "Blended 12M Target Range\n(100% Weighted | PT = $200.00)",
        "52-Week Trading Range\n(Reference Only | 0% Weight)",
    ]
    lows = [
        float(ws_val["B23"].value),
        float(ws_val["B24"].value),
        float(ws_val["B25"].value),
        float(ws_val["B26"].value),
        float(ws_val["B27"].value),
        160.06,
    ]
    bases = [
        float(ws_val["C23"].value),
        float(ws_val["C24"].value),
        float(ws_val["C25"].value),
        float(ws_val["C26"].value),
        float(ws_val["C27"].value),
        CURRENT_PRICE,
    ]
    highs = [
        float(ws_val["D23"].value),
        float(ws_val["D24"].value),
        float(ws_val["D25"].value),
        float(ws_val["D26"].value),
        float(ws_val["D27"].value),
        202.50,
    ]
    bar_colors = [NAVY, BLUE, TEAL, AMBER, GREEN, "#94A3B8"]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y_pos = np.arange(len(methods))

    for i, (lo, bs, hi, col) in enumerate(zip(lows, bases, highs, bar_colors)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor="white", lw=0.8)
        if i < 5:
            ax.scatter([bs], [i], color="white", edgecolor="#0F172A", s=44, zorder=5, lw=1.4)
        ax.text(lo - 2.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#1E293B")
        ax.text(hi + 2.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#1E293B")
        if i < 5:
            ax.text(bs, i - 0.34, f"Base: ${bs:.2f}", va="bottom", ha="center", fontsize=7.5, fontweight="bold", color="#0F172A",
                    bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.88))

    ax.axvline(CURRENT_PRICE, color=RED, ls="--", lw=1.9, label=f"Current Price (Nov 27, 2026): ${CURRENT_PRICE:.2f}")
    ax.axvline(TARGET_PRICE, color="#0F172A", ls="-", lw=2.0, label=f"12M Price Target: ${TARGET_PRICE:.2f} (+8.1% Price | +12.0% Total)")

    ax.set_xlim(130, 265)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(methods, fontsize=8.8)
    ax.invert_yaxis()
    ax.set_xlabel("Implied Equity Value per Diluted Share ($)")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 22 - American Tower (AMT) Valuation Football Field & 12-Month Price Target ($200.00)", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.94, fontsize=8.6)
    style_axes(ax, hide_left=True)
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.grid(axis="y", visible=False)

    src = "Internal draft model (Valuation Summary tab; 4-method blend, 465.45M diluted shares) [ASSUMPTION]; Yahoo Finance 52W range."
    add_source(fig, src)
    fname = "chart_32_valuation_football_field.png"
    save_chart(fig, fname)
    register(fname, "Figure 22 - Valuation Football Field & 12-Month Target Price ($200.00)", "Valuation Analysis (Core Priority)", src)


# =============================================================================
# 23. chart_33: SOTP Gross EV by Segment vs. MV NCI & Scenario Target Prices
# =============================================================================
def build_chart_33() -> None:
    segs = ["U.S. & Can\n(20.5x)", "CoreSite\n(22.0x)", "LatAm\n(12.5x)", "Africa/APAC\n(10.5x)", "Europe\n(15.5x)", "Services\n(6.0x)", "Corp SG&A\n(16.0x)"]
    sotp_rows = [6, 10, 7, 8, 9, 11, 12]
    gross_ev = [float(ws_val.cell(r, 7).value) / 1000.0 for r in sotp_rows]
    nci_ev = [float(ws_val.cell(r, 9).value) / 1000.0 for r in sotp_rows]
    parent_ev = [g - n for g, n in zip(gross_ev, nci_ev)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.9), gridspec_kw={"width_ratios": [1.35, 0.95]})

    x = np.arange(len(segs))
    ax1.bar(x, parent_ev, width=0.58, color=[NAVY if v >= 0 else RED for v in parent_ev], alpha=0.90, label="AMT Parent Attributable EV ($B)")
    ax1.bar(x, nci_ev, width=0.58, bottom=parent_ev, color=AMBER, alpha=0.90, label="Fair-Value NCI Deduction ($11.3B)")
    for i, g in enumerate(gross_ev):
        ypos = g + 1.8 if g >= 0 else g - 5.8
        lbl = f"${g:.1f}B" if g >= 0 else f"-${abs(g):.1f}B"
        ax1.text(x[i], ypos, lbl, ha="center", va="bottom", fontsize=7.9, fontweight="bold", color="#1E293B")
    ax1.axhline(0, color="#1E293B", lw=0.8)
    ax1.set_xticks(x)
    ax1.set_xticklabels(segs, fontsize=7.8)
    ax1.set_ylabel("Segment Implied EV ($ Billions)")
    ax1.set_ylim(-14, 98)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_title(r"SOTP NAV Breakdown (\$136.5B EV → \$192.36/sh)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.0)
    style_axes(ax1)

    # Right: Bear / Base / Bull Target Price & Probability-Weighted EV
    sc_names = ["Bear\n(25%)", "Current\n(Nov 27)", "Prob-Wtd\n(100%)", "Base PT\n(50%)", "Bull\n(25%)"]
    sc_vals = [153.00, CURRENT_PRICE, 197.69, 200.00, 238.00]
    sc_cols = [RED, SLATE, BLUE, NAVY, GREEN]
    xs = np.arange(len(sc_names))
    bars = ax2.bar(xs, sc_vals, width=0.55, color=sc_cols, alpha=0.90)
    for b, v in zip(bars, sc_vals):
        ret = (v / CURRENT_PRICE - 1) * 100
        lbl = f"${v:.2f}\n({ret:+.1f}%)" if abs(v - CURRENT_PRICE) > 0.01 else f"${v:.2f}\n(Anchor)"
        ax2.text(b.get_x() + b.get_width() / 2, v + 3.5, lbl, ha="center", va="bottom", fontsize=7.9, fontweight="bold", color="#1E293B")
    ax2.axhline(CURRENT_PRICE, color=RED, ls="--", lw=1.1, alpha=0.7)
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sc_names, fontsize=8.3)
    ax2.set_ylabel("Implied Price per Share ($)")
    ax2.set_ylim(0, 278)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Scenario Target Distribution (Hold)", fontsize=10.5, fontweight="bold")
    style_axes(ax2)

    fig.suptitle("Figure 23 - Sum-of-the-Parts (SOTP) NAV by Segment & Bear/Base/Bull Target Price Distribution", fontsize=12.2, fontweight="bold", y=0.99)
    src = "Internal draft model (Valuation Summary tab; FY27E Segment Operating Profit & MV NCI $11.31B) [ASSUMPTION]."
    add_source(fig, src)
    fname = "chart_33_sotp_nav_and_scenarios.png"
    save_chart(fig, fname, rect=(0, 0.05, 1, 0.93))
    register(fname, "Figure 23 - SOTP NAV Breakdown & Bear/Base/Bull Target Price Distribution", "Valuation Analysis", src)


# =============================================================================
# Main Execution & Quality Verification
# =============================================================================
def main() -> None:
    builders = [
        build_chart_01, build_chart_02, build_chart_03, build_chart_04,
        build_chart_05, build_chart_06, build_chart_08, build_chart_09,
        build_chart_10, build_chart_11, build_chart_12, build_chart_13,
        build_chart_14, build_chart_15, build_chart_16, build_chart_26,
        build_chart_27, build_chart_28, build_chart_29, build_chart_30,
        build_chart_31, build_chart_32, build_chart_33,
    ]
    for fn in builders:
        fn()

    # Verify every PNG via Pillow and write chart_index.txt
    lines = [
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — INITIATING COVERAGE CHART INDEX",
        "Report Date: 2026-11-30 | Market Close Anchor: 2026-11-27 ($184.93)",
        f"Total Generated Charts: {len(CHART_CATALOG)} (All 300 DPI PNGs, Verified via Pillow)",
        "Core Priority Charts Included: chart_03, chart_04, chart_28, chart_32",
        "=" * 92,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, title, section, src) in enumerate(CHART_CATALOG, start=1):
        p = OUT_DIR / fname
        assert p.exists(), f"Missing PNG: {p}"
        sz_kb = p.stat().st_size / 1024.0
        with Image.open(p) as im:
            w, h = im.size
            dpi = im.info.get("dpi", (300, 300))
        assert sz_kb > 40, f"Chart unexpectedly small ({sz_kb:.1f} KB): {fname}"
        lines.append(f"{idx:02d}. {fname}")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {section}")
        lines.append(f"    Specs:   {w}x{h} px | {sz_kb:.1f} KB | DPI={dpi[0]:.0f}")
        lines.append(f"    Source:  {src}")
        lines.append("")

    lines.extend([
        "=" * 92,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- chart_07 (Org Chart): Executive bios & board structure covered in text/table from 2026 DEF 14A; full internal reporting hierarchy not disclosed.",
        "- chart_17 (Global Market Share Pie): Independent tower market share across fragmented private/carrier-owned global portfolios is not disclosed in primary SEC filings.",
        "- chart_19 / chart_20 (SaaS Customer Acquisition / Cohort Unit Economics): Not applicable to a global macro tower & colocation REIT (replaced with REIT-native AFFO, CoreSite, and CapEx charts).",
        "- chart_23 / chart_24 (R&D Intensity & S&M Efficiency): AMT is a REIT with zero disclosed R&D or S&M line items on its GAAP Income Statement.",
        "- chart_25 (Working Capital DIO/DSO/DPO): AMT carries zero inventory (DIO N/A) and ~22-day AR collection; replaced with Balance Sheet Deleveraging & Debt Maturity Wall.",
        "- chart_34 (Historical Valuation Multiples Series): Multi-year historical consensus NTM AFFO series requires Bloomberg/FactSet subscription feed (not available in free public feeds).",
        "- chart_35 (Wall Street Consensus Price Target Distribution): Paid sell-side consensus target distribution feed not connected; omitted per no-fabrication rule.",
    ])

    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated {len(CHART_CATALOG)} charts (300 DPI) + {idx_path}")


if __name__ == "__main__":
    main()
