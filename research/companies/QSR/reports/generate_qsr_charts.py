#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator — Restaurant Brands International Inc. (NYSE: QSR)
Generates 22 publication-grade 300 DPI PNG charts directly from audited Excel model & live market data.
Includes all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32.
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
import seaborn as sns
import openpyxl
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
QSR_DIR = REPO_ROOT / "research" / "companies" / "QSR"
DATA_DIR = QSR_DIR / "data"
OUT_DIR = QSR_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = QSR_DIR / "models" / "QSR_Financial_Model_2026-11-30.xlsx"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

# Institutional QSR Palette (Navy / Blues / Accents)
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
ICE = "#9DC3E6"
TEAL = "#2F8F9D"
GREEN = "#4F8A5B"
AMBER = "#D97706"
RED = "#C00000"
GREY = "#7F7F7F"
LT_GREY = "#BFBFBF"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rm = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_dc = wb["DCF"]
ws_cp = wb["Comparable Companies"]
ws_vs = wb["Valuation Summary"]

summary = json.loads((DATA_DIR / "model_summary.json").read_text())
mp = json.loads((DATA_DIR / "market_and_peers.json").read_text())

# Annual periods (exclude LTM col F=6 for smooth annual trendlines; cols B,C,D,E,G,H,I,J,K,L = 2,3,4,5,7,8,9,10,11,12)
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
ANN_LABELS = [ws_is.cell(4, c).value for c in ANN_COLS]  # FY2022A..FY2025A, FY2026E..FY2031E
LAST_ACT_IDX = 3  # FY2025A index in ANN_LABELS


def get_series(ws, row: int, cols=ANN_COLS) -> np.ndarray:
    return np.array([float(ws.cell(row, c).value or 0.0) for c in cols], dtype=float)


def finalize(fig, fname: str, source: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.035, 1, 0.98))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def load_price_csv(fname: str) -> pd.DataFrame:
    df = pd.read_csv(DATA_DIR / fname, index_col=0)
    df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)
    return df


qsr_px = load_price_csv("qsr_history_5y.csv")
sp_px = load_price_csv("sp500_5y.csv")
xly_px = load_price_csv("xly_5y.csv")

chart_log = []


def reg(fig_num: int, fname: str, title: str, source: str):
    chart_log.append((fig_num, fname, title, source))


# -----------------------------------------------------------------------------
# FIGURE 1: 2-Year Stock Price Performance vs. S&P 500 & XLY (Page 1 Chart!)
# -----------------------------------------------------------------------------
def make_chart_01():
    start_dt = qsr_px.index[-1] - pd.Timedelta(days=730)
    q = qsr_px[qsr_px.index >= start_dt]["Close"]
    s = sp_px[sp_px.index >= start_dt]["Close"].reindex(q.index).ffill()
    x = xly_px[xly_px.index >= start_dt]["Close"].reindex(q.index).ffill()
    q_idx = q / q.iloc[0] * 100
    s_idx = s / s.iloc[0] * 100
    x_idx = x / x.iloc[0] * 100

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(q_idx.index, q_idx, color=NAVY, lw=2.3, label=f"QSR ({q_idx.iloc[-1]-100:+.1f}%)")
    ax.plot(s_idx.index, s_idx, color=LT_BLUE, lw=1.6, ls="--", label=f"S&P 500 ({s_idx.iloc[-1]-100:+.1f}%)")
    ax.plot(x_idx.index, x_idx, color=AMBER, lw=1.5, ls=":", label=f"XLY Cons. Disc. ({x_idx.iloc[-1]-100:+.1f}%)")
    ax.axhline(100, color=LT_GREY, lw=0.9, ls="-")

    # Key catalyst markers
    for dt_s, lbl, dx, dy in [
        ("2025-11-10", "BK China JV\nAnnounced", -34, -26),
        ("2026-08-10", "3G $214M Unit\nBuyback", -28, 22),
        ("2026-10-29", "Q3'26: BK US\n+8.4% SSS", -8, -28),
    ]:
        dt = pd.Timestamp(dt_s)
        pos = q_idx.index.searchsorted(dt)
        if 0 <= pos < len(q_idx):
            yv = q_idx.iloc[pos]
            ax.scatter([q_idx.index[pos]], [yv], color=RED, s=32, zorder=6)
            ax.annotate(lbl, (q_idx.index[pos], yv), xytext=(dx, dy), textcoords="offset points",
                        ha="center", fontsize=7.5, fontweight="bold", color="#1E293B",
                        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#CBD5E1", alpha=0.95),
                        arrowprops=dict(arrowstyle="-", color=RED, lw=0.9), zorder=7)

    ax.set_title("Figure 1 - Restaurant Brands International (QSR) 2-Year Indexed Price Performance vs. Benchmarks", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_ylabel("Indexed Price (Nov 2024 = 100)", fontsize=9.5, fontweight="bold")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Yahoo Finance daily closing prices through 2026-11-27; RBI SEC Form 8-K filings."
    finalize(fig, "chart_01_stock_price_performance.png", src)
    reg(1, "chart_01_stock_price_performance.png", "QSR 2-Year Stock Price Performance vs. S&P 500 & XLY", src)


# -----------------------------------------------------------------------------
# FIGURE 2: 5-Year Share Price, 50/200-Day Moving Averages & Volume
# -----------------------------------------------------------------------------
def make_chart_02():
    df = qsr_px.copy()
    df["MA50"] = df["Close"].rolling(50).mean()
    df["MA200"] = df["Close"].rolling(200).mean()
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.2), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(df.index, df["Close"], color=NAVY, lw=1.8, label=f"QSR Close (${df['Close'].iloc[-1]:.2f})")
    ax1.plot(df.index, df["MA50"], color=AMBER, lw=1.2, ls="--", label="50-Day SMA")
    ax1.plot(df.index, df["MA200"], color=TEAL, lw=1.3, ls="-.", label="200-Day SMA")
    ax1.axhline(90.00, color=GREEN, lw=1.3, ls=":", label="12M Price Target ($90.00)")
    ax1.set_ylabel("Share Price ($)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Figure 2 - QSR 5-Year Share Price History, Moving Averages & Trading Volume (2021–2026)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.bar(df.index, df["Volume"] / 1e6, color=LT_BLUE, alpha=0.65, width=2.0)
    ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    src = "Yahoo Finance daily OHLCV market data (2021-11-01 through 2026-11-27); internal draft Price Target [ASSUMPTION]."
    finalize(fig, "chart_02_5y_stock_price_and_volume.png", src)
    reg(2, "chart_02_5y_stock_price_and_volume.png", "QSR 5-Year Share Price History, Moving Averages & Volume", src)


# -----------------------------------------------------------------------------
# FIGURE 3 (CORE PRIORITY ⭐): GAAP Revenue by Operating Segment — Stacked Area
# -----------------------------------------------------------------------------
def make_chart_03():
    # Stack the 6 gross segments (TH, BK, PLK, FHS, INTL, RH) and overlay Consolidated Net Revenue line (post-elim)!
    x = np.arange(len(ANN_LABELS))
    segs = {
        "Tim Hortons (TH)": get_series(ws_rm, 6),
        "Burger King (BK)": get_series(ws_rm, 7),
        "International (INTL)": get_series(ws_rm, 10),
        "Popeyes (PLK)": get_series(ws_rm, 8),
        "Firehouse Subs (FHS)": get_series(ws_rm, 9),
        "Restaurant Holdings (RH — Refranchising)": get_series(ws_rm, 11),
    }
    cons_rev = get_series(ws_rm, 13)
    colors = [NAVY, BLUE, TEAL, GREEN, AMBER, LT_GREY]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *segs.values(), labels=list(segs.keys()), colors=colors, alpha=0.88)
    ax.plot(x, cons_rev, color="#111111", lw=2.0, ls="--", marker="o", ms=4, label="Consolidated Net Revenue (Post-Elim)")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.2)
    ax.text(LAST_ACT_IDX + 0.65, ax.get_ylim()[1] * 0.94, "Projected (RH Sunset ->)", fontsize=8.5, fontweight="bold", color="#444444")

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 3 - GAAP Revenue by Operating Segment (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.0, ncol=2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI FY2023 & FY2025 Form 10-K Note 4/17, Q3 2026 Form 10-Q, internal draft model (Revenue Model tab) [ASSUMPTION]."
    finalize(fig, "chart_03_revenue_by_product_stacked_area.png", src)
    reg(3, "chart_03_revenue_by_product_stacked_area.png", "GAAP Revenue by Operating Segment (FY2022A–FY2031E)", src)


# -----------------------------------------------------------------------------
# FIGURE 4 (CORE PRIORITY ⭐): GAAP Revenue by Geography — Stacked Bar
# -----------------------------------------------------------------------------
def make_chart_04():
    x = np.arange(len(ANN_LABELS))
    us = get_series(ws_rm, 27)
    ca = get_series(ws_rm, 28)
    oth = get_series(ws_rm, 29)
    tot = us + ca + oth

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    w = 0.60
    ax.bar(x, us, w, label="United States", color=NAVY)
    ax.bar(x, ca, w, bottom=us, label="Canada", color=LT_BLUE)
    ax.bar(x, oth, w, bottom=us + ca, label="Other / International", color=TEAL)
    for i, tv in enumerate(tot):
        ax.text(i, tv + 140, f"${tv/1000:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#222222")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.2)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(tot) * 1.15)
    ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 4 - Consolidated GAAP Revenue by Geography (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI FY2023 & FY2025 Form 10-K Geographic Footnotes (p. 73/103), Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]."
    finalize(fig, "chart_04_revenue_by_geography_stacked_bar.png", src)
    reg(4, "chart_04_revenue_by_geography_stacked_bar.png", "Consolidated GAAP Revenue by Geography (FY2022A–FY2031E)", src)


# -----------------------------------------------------------------------------
# FIGURE 5: Revenue Stream Architecture (Franchise/Property vs. Supply Chain vs. Co. Rest vs. Ad Pass-Through)
# -----------------------------------------------------------------------------
def make_chart_05():
    x = np.arange(len(ANN_LABELS))
    fp = get_series(ws_rm, 21)
    sc = get_series(ws_rm, 19)
    cr = get_series(ws_rm, 20)
    ad = get_series(ws_rm, 22)
    tot = fp + sc + cr + ad

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.60
    ax.bar(x, fp, w, label="Franchise & Property (~82% Margin)", color=NAVY)
    ax.bar(x, sc, w, bottom=fp, label="Supply Chain (~19% Margin)", color=BLUE)
    ax.bar(x, ad, w, bottom=fp + sc, label="ASC 606 Ad Pass-Through (~0% Margin)", color=ICE)
    ax.bar(x, cr, w, bottom=fp + sc + ad, label="Company Restaurants (RH Sunset)", color=AMBER)
    ax2 = ax.twinx()
    fp_share = fp / tot * 100
    ax2.plot(x, fp_share, color=RED, lw=2.0, marker="s", ms=4.5, label="Franchise & Property % of Total Rev")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Franchise & Property Share (%)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.set_ylim(20, 55)
    ax2.grid(False)

    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("GAAP Revenue ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 5 - Revenue Stream Mix Shift Toward High-Margin Franchisor Royalties (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=7.8, ncol=2)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Revenue Model tab) [ASSUMPTION]."
    finalize(fig, "chart_05_revenue_stream_mix.png", src)
    reg(5, "chart_05_revenue_stream_mix.png", "GAAP Revenue Stream Mix & Franchisor Royalty Shift", src)


# -----------------------------------------------------------------------------
# FIGURE 6: Global System-Wide Sales Trajectory by Brand ($38.7B -> $69.0B)
# -----------------------------------------------------------------------------
def make_chart_06():
    x = np.arange(len(ANN_LABELS))
    th = get_series(ws_rm, 34) / 1000
    bk = get_series(ws_rm, 35) / 1000
    plk = get_series(ws_rm, 36) / 1000
    fhs = get_series(ws_rm, 37) / 1000
    intl = get_series(ws_rm, 38) / 1000
    tot = th + bk + plk + fhs + intl

    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    w = 0.62
    ax.bar(x, intl, w, label="International (INTL)", color=NAVY)
    ax.bar(x, bk, w, bottom=intl, label="Burger King (U.S. & Canada)", color=BLUE)
    ax.bar(x, th, w, bottom=intl + bk, label="Tim Hortons (Canada & U.S.)", color=TEAL)
    ax.bar(x, plk, w, bottom=intl + bk + th, label="Popeyes (U.S. & Canada)", color=AMBER)
    ax.bar(x, fhs, w, bottom=intl + bk + th + plk, label="Firehouse Subs (U.S. & Canada)", color=GREEN)
    for i, tv in enumerate(tot):
        ax.text(i, tv + 1.0, f"${tv:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, max(tot) * 1.15)
    ax.set_ylabel("System-Wide Sales ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 6 - Global System-Wide Sales Evolution by Segment (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI FY2023–FY2025 Form 10-K MD&A, Q3 2026 Earnings Release, internal draft model [ASSUMPTION]."
    finalize(fig, "chart_06_system_wide_sales_trajectory.png", src)
    reg(6, "chart_06_system_wide_sales_trajectory.png", "Global System-Wide Sales Trajectory by Brand", src)


# -----------------------------------------------------------------------------
# FIGURE 7: Global Restaurant Footprint Evolution (29,902 -> 40,047)
# -----------------------------------------------------------------------------
def make_chart_07():
    x = np.arange(len(ANN_LABELS))
    intl = get_series(ws_rm, 45) / 1000
    bk = get_series(ws_rm, 42) / 1000
    th = get_series(ws_rm, 41) / 1000
    plk = get_series(ws_rm, 43) / 1000
    fhs = get_series(ws_rm, 44) / 1000
    tot = intl + bk + th + plk + fhs

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.62
    ax.bar(x, intl, w, label="INTL (16.8K Q3'26)", color=NAVY)
    ax.bar(x, bk, w, bottom=intl, label="BK NA (7.0K)", color=BLUE)
    ax.bar(x, th, w, bottom=intl + bk, label="TH NA (4.6K)", color=TEAL)
    ax.bar(x, plk, w, bottom=intl + bk + th, label="PLK NA (3.5K)", color=AMBER)
    ax.bar(x, fhs, w, bottom=intl + bk + th + plk, label="FHS NA (1.5K)", color=GREEN)
    for i, tv in enumerate(tot):
        ax.text(i, tv + 0.6, f"{tv:.1f}K", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}K"))
    ax.set_ylim(0, max(tot) * 1.15)
    ax.set_ylabel("System Restaurants (Thousands)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 7 - Global System Restaurant Count Evolution by Segment (FY2022A–FY2031E)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0, ncol=3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI FY2023–FY2025 Form 10-K, Q3 2026 Earnings Release (33,401 units), internal draft model [ASSUMPTION]."
    finalize(fig, "chart_07_global_restaurant_footprint.png", src)
    reg(7, "chart_07_global_restaurant_footprint.png", "Global System Restaurant Count Evolution", src)


# -----------------------------------------------------------------------------
# FIGURE 8: Comparable Sales Inflection by Brand (FY24, FY25, 9M26, Q3'26)
# -----------------------------------------------------------------------------
def make_chart_08():
    brands = ["Consolidated", "Tim Hortons\n(TH)", "Burger King\n(BK US/CA)", "Popeyes\n(PLK)", "Firehouse Subs\n(FHS)", "International\n(INTL)"]
    fy24 = [2.3, 3.9, 1.0, 0.4, -1.1, 3.3]
    fy25 = [2.4, 2.7, 1.5, -3.2, 1.1, 4.9]
    m926 = [3.6, 1.0, 7.6, -4.5, 0.5, 5.0]
    q326 = [3.8, 1.5, 8.3, -1.8, 1.5, 3.9]

    x = np.arange(len(brands))
    w = 0.20
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.bar(x - 1.5*w, fy24, w, label="FY2024A", color=LT_GREY)
    ax.bar(x - 0.5*w, fy25, w, label="FY2025A", color=LT_BLUE)
    ax.bar(x + 0.5*w, m926, w, label="9M 2026A", color=BLUE)
    bars_q3 = ax.bar(x + 1.5*w, q326, w, label="Q3 2026A", color=NAVY)
    for b in bars_q3:
        h = b.get_height()
        ax.text(b.get_x() + b.get_width()/2, h + (0.25 if h >= 0 else -0.65), f"{h:+.1f}%",
                ha="center", va="bottom" if h >= 0 else "top", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.axhline(0, color="#333333", lw=0.9)
    ax.axhline(3.0, color=GREEN, lw=1.1, ls="--", label="Long-Term Algorithm (3%+ SSS)")
    ax.set_xticks(x)
    ax.set_xticklabels(brands, fontsize=8.8, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(-6.5, 10.5)
    ax.set_ylabel("Comparable Sales Growth (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 8 - Comparable Sales Inflection by Segment: Burger King Surge vs. Popeyes Reset", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.0, ncol=3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI FY2025 & Q3 2026 Earnings Releases (Form 8-K filed 2026-02-12 & 2026-10-29)."
    finalize(fig, "chart_08_segment_sss_comparison.png", src)
    reg(8, "chart_08_segment_sss_comparison.png", "Comparable Sales Inflection Across All Five Franchisor Segments", src)


# -----------------------------------------------------------------------------
# FIGURE 9: Segment AOI ($M) & AOI Margin (%) — FY2025A & 9M 2026
# -----------------------------------------------------------------------------
def make_chart_09():
    segs = ["Tim Hortons\n(TH)", "International\n(INTL)", "Burger King\n(BK)", "Popeyes\n(PLK)", "Firehouse\n(FHS)", "Restaurant\nHoldings (RH)"]
    aoi_25 = [1077, 690, 468, 250, 56, 44]
    rev_25 = [4247, 998, 1514, 800, 232, 1840]
    mgn_25 = [a/r*100 for a, r in zip(aoi_25, rev_25)]
    aoi_9m = [833, 596, 388, 177, 47, 21]
    rev_9m = [3270, 817, 1157, 593, 186, 1441]
    mgn_9m = [a/r*100 for a, r in zip(aoi_9m, rev_9m)]

    x = np.arange(len(segs))
    w = 0.34
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    b1 = ax.bar(x - w/2, aoi_25, w, label="FY2025A AOI ($M)", color=LT_BLUE)
    b2 = ax.bar(x + w/2, aoi_9m, w, label="9M 2026A AOI ($M)", color=NAVY)
    for b in b1:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+18, f"${b.get_height():,.0f}", ha="center", fontsize=7.5, color="#444444")
    for b in b2:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+18, f"${b.get_height():,.0f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)

    ax2 = ax.twinx()
    ax2.plot(x, mgn_9m, color=RED, lw=2.0, marker="D", ms=6, label="9M 2026 AOI Margin (%)")
    for i, m in enumerate(mgn_9m):
        ax2.text(i, m + 3.2, f"{m:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 88)
    ax2.set_ylabel("Segment AOI Margin (%)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.grid(False)

    ax.set_xticks(x)
    ax.set_xticklabels(segs, fontsize=8.8, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 1280)
    ax.set_ylabel("Adjusted Operating Income ($M, Non-GAAP)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 9 - Segment Adjusted Operating Income ($M) & Margin Profile (FY2025A & 9M 2026)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.0)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "RBI FY2025 Form 10-K Note 4 & Q3 2026 Form 10-Q Note 3 (Non-GAAP AOI reconciled to GAAP EBIT in model)."
    finalize(fig, "chart_09_segment_aoi_and_margins.png", src)
    reg(9, "chart_09_segment_aoi_and_margins.png", "Segment Adjusted Operating Income & Margin Profile", src)


# -----------------------------------------------------------------------------
# FIGURE 10: Home Market Franchisee Four-Wall Profitability (FY2023–FY2025)
# -----------------------------------------------------------------------------
def make_chart_10():
    brands = ["Tim Hortons\nCanada (C$K)", "Popeyes\nU.S. ($K)", "Burger King\nU.S. ($K)", "Firehouse Subs\nU.S. ($K)"]
    y23 = [280, 245, 205, 110]
    y24 = [305, 255, 205, 90]
    y25 = [295, 235, 185, 100]

    x = np.arange(len(brands))
    w = 0.25
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.bar(x - w, y23, w, label="FY2023", color=LT_GREY)
    ax.bar(x, y24, w, label="FY2024", color=LT_BLUE)
    b25 = ax.bar(x + w, y25, w, label="FY2025", color=NAVY)
    for i, b in enumerate(b25):
        prefix = "C$" if i == 0 else "$"
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+6, f"{prefix}{b.get_height():,.0f}K",
                ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(brands, fontsize=9.2, fontweight="bold")
    ax.set_ylim(0, 360)
    ax.set_ylabel("Avg. Four-Wall Store Profit (000s, Local Ccy)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 10 - Home Market Franchisee Four-Wall Restaurant Profitability (FY2023–FY2025)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI FY2025 Full-Year Earnings Release Form 8-K Exhibit 99 (filed 2026-02-12, p. 1; self-reported unaudited franchisee estimates)."
    finalize(fig, "chart_10_franchisee_four_wall_profitability.png", src)
    reg(10, "chart_10_franchisee_four_wall_profitability.png", "Home Market Franchisee Four-Wall Profitability (FY2023–FY2025)", src)


# -----------------------------------------------------------------------------
# FIGURE 11: Carrols / RH Refranchising Glidepath vs. GAAP EBIT Margin Expansion
# -----------------------------------------------------------------------------
def make_chart_11():
    x = np.arange(len(ANN_LABELS))
    rh_rev = get_series(ws_rm, 11)
    ebit_mgn = get_series(ws_is, 23) * 100

    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    bars = ax.bar(x, rh_rev, 0.56, color=AMBER, alpha=0.82, label="Restaurant Holdings (RH) Revenue ($M)")
    for i, b in enumerate(bars):
        if b.get_height() > 10:
            ax.text(i, b.get_height() + 45, f"${b.get_height():,.0f}", ha="center", fontsize=7.6, color="#7C2D12")
    ax2 = ax.twinx()
    ax2.plot(x, ebit_mgn, color=NAVY, lw=2.4, marker="o", ms=5.5, label="Consolidated GAAP EBIT Margin (%)")
    for i, m in enumerate(ebit_mgn):
        ax2.text(i, m + 1.0, f"{m:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(18, 42)
    ax2.set_ylabel("Consolidated GAAP EBIT Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.grid(False)

    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 2350)
    ax.set_ylabel("RH Company-Operated Revenue ($M)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax.set_title("Figure 11 - Carrols / RH Refranchising Sunset Drives +818 bps GAAP EBIT Margin Expansion", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "RBI FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Revenue Model & Income Statement tabs) [ASSUMPTION]."
    finalize(fig, "chart_11_carrols_rh_refranchising_bridge.png", src)
    reg(11, "chart_11_carrols_rh_refranchising_bridge.png", "Carrols / RH Refranchising Glidepath vs. GAAP EBIT Margin Expansion", src)


# -----------------------------------------------------------------------------
# FIGURE 12: GAAP EBIT, GAAP EBITDA (SBC Expensed) & Non-GAAP Adj. EBITDA
# -----------------------------------------------------------------------------
def make_chart_12():
    x = np.arange(len(ANN_LABELS))
    ebit = get_series(ws_is, 22)
    geb = get_series(ws_is, 45)
    aeb = get_series(ws_is, 49)
    geb_mgn = get_series(ws_is, 46) * 100

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.26
    ax.bar(x - w, ebit, w, label="GAAP EBIT (SBC Expensed)", color=NAVY)
    ax.bar(x, geb, w, label="GAAP EBITDA (SBC Expensed)", color=BLUE)
    ax.bar(x + w, aeb, w, label="Non-GAAP Adj. EBITDA (Excl. SBC)", color=ICE)
    ax2 = ax.twinx()
    ax2.plot(x, geb_mgn, color=RED, lw=2.0, marker="s", ms=4.5, label="GAAP EBITDA Margin (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(20, 48)
    ax2.set_ylabel("GAAP EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.grid(False)

    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 5100)
    ax.set_ylabel("Earnings ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 12 - GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted EBITDA Trajectory (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q/PR, internal draft model (Income Statement tab) [ASSUMPTION]."
    finalize(fig, "chart_12_ebit_and_ebitda_margins.png", src)
    reg(12, "chart_12_ebit_and_ebitda_margins.png", "GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted EBITDA Trajectory", src)


# -----------------------------------------------------------------------------
# FIGURE 13: GAAP Diluted EPS (Cont. Ops) & Annual Dividend per Share Compounding
# -----------------------------------------------------------------------------
def make_chart_13():
    x = np.arange(len(ANN_LABELS))
    eps = get_series(ws_is, 38)
    dps = get_series(ws_is, 40)

    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    w = 0.48
    bars = ax.bar(x, eps, w, color=NAVY, alpha=0.88, label="GAAP Diluted EPS — Cont. Ops ($/sh)")
    for i, b in enumerate(bars):
        ax.text(i, b.get_height() + 0.14, f"${b.get_height():.2f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.plot(x, dps, color=AMBER, lw=2.3, marker="o", ms=5.5, label="Dividend / Unit Distribution ($/sh)")
    for i, d in enumerate(dps):
        ax.text(i, d - 0.42, f"${d:.2f}", ha="center", fontsize=7.6, fontweight="bold", color="#92400E")
    ax.annotate("FY26E incl. -$168M 9M26\nreorg. tax benefit", xy=(4, eps[4]), xytext=(4.3, 6.2),
                fontsize=7.6, color="#444444", arrowprops=dict(arrowstyle="->", color="#666666", lw=0.8))
    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax.set_ylim(0, 7.2)
    ax.set_ylabel("Per Share / Partnership Unit ($)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 13 - GAAP Diluted EPS (Cont. Ops) & Dividend per Share Compounding (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q Note 2/13, internal draft model [ASSUMPTION]."
    finalize(fig, "chart_13_eps_and_dividend_compounding.png", src)
    reg(13, "chart_13_eps_and_dividend_compounding.png", "GAAP Diluted EPS & Dividend per Share Compounding", src)


# -----------------------------------------------------------------------------
# FIGURE 14: Levered Free Cash Flow vs. Dividends & Share/Unit Repurchases
# -----------------------------------------------------------------------------
def make_chart_14():
    x = np.arange(len(ANN_LABELS))
    fcf = get_series(ws_cf, 34)
    divs = np.abs(get_series(ws_cf, 24))
    buyb = np.abs(get_series(ws_cf, 25))

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.54
    ax.bar(x, divs, w, label="Dividends & Partnership Distributions ($M)", color=BLUE)
    ax.bar(x, buyb, w, bottom=divs, label="Common Share & Partnership Unit Buybacks ($M)", color=TEAL)
    ax.plot(x, fcf, color=NAVY, lw=2.5, marker="o", ms=5.5, label="Levered Free Cash Flow (CFO - CapEx, $M)")
    for i, fv in enumerate(fcf):
        ax.text(i, fv + 80, f"${fv:,.0f}", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, max(fcf) * 1.18)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 14 - Levered Free Cash Flow Generation vs. Shareholder Capital Returns (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Cash Flow Statement tab) [ASSUMPTION]."
    finalize(fig, "chart_14_fcf_and_capital_returns.png", src)
    reg(14, "chart_14_fcf_and_capital_returns.png", "Levered Free Cash Flow vs. Dividends & Share/Unit Repurchases", src)


# -----------------------------------------------------------------------------
# FIGURE 15: Debt Maturity Profile Post-November 2026 $1.0B Refinancing
# -----------------------------------------------------------------------------
def make_chart_15():
    # Exact Q3 2026 Form 10-Q Note 9 Debt Schedule adjusted pro forma for Nov 24, 2026 8-K ($1.0B Notes repaying TLB due 2030!):
    # 2027: $56M scheduled TLA/TLB amort
    # 2028: $1,219M TLA (Sep 2028) + $1,550M 3.875% 1L Notes (Jan 2028) + $750M 4.375% 2L Notes (Jan 2028) = $3,519M (net of 2027 amort ~$3,463M)
    # 2029: $750M 3.500% 1L + $1,200M 6.125% 1L + $500M 5.625% 1L = $2,450M
    # 2030: $3,443M TLB (pro forma after $1.0B Nov 2026 repayment!) + $2,900M 4.000% 2L Notes (Oct 2030) = $6,343M
    # 2031: $500M 6.000% 1L Notes (NEW Nov 24, 2026!)
    # 2036: $500M 6.400% 1L Notes (NEW Nov 24, 2026!)
    years = ["2027\n(Amort.)", "2028", "2029", "2030\n(Pro Forma)", "2031\n(New Notes)", "2036\n(New Notes)"]
    tla_tlb = [56, 1163, 0, 3443, 0, 0]
    first_lien = [0, 1550, 2450, 0, 500, 500]
    second_lien = [0, 750, 0, 2900, 0, 0]
    tot = [a+b+c for a, b, c in zip(tla_tlb, first_lien, second_lien)]

    x = np.arange(len(years))
    w = 0.54
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x, tla_tlb, w, label="Term Loans A & B (Pro Forma)", color=NAVY)
    ax.bar(x, first_lien, w, bottom=tla_tlb, label="First Lien Senior Secured Notes", color=BLUE)
    ax.bar(x, second_lien, w, bottom=np.array(tla_tlb)+np.array(first_lien), label="Second Lien Senior Notes", color=LT_BLUE)
    for i, tv in enumerate(tot):
        ax.text(i, tv + 140, f"${tv:,.0f}M", ha="center", fontsize=8.3, fontweight="bold", color="#222222")
    ax.axhline(2222, color=GREEN, lw=1.6, ls="--", label="Q3'26 Total Liquidity: $2,222M ($974M Cash + $1,248M Revolver)")
    ax.set_xticks(x)
    ax.set_xticklabels(years, fontsize=9.0, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 7300)
    ax.set_ylabel("Principal Maturing ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 15 - Pro Forma Debt Maturity Wall Post-November 2026 $1.0B Senior Secured Notes Refinancing", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "RBI Q3 2026 Form 10-Q Note 9 ($13,312M principal ex-$276M fin. leases) adjusted pro forma for Nov 24, 2026 Form 8-K."
    finalize(fig, "chart_15_debt_maturity_schedule.png", src)
    reg(15, "chart_15_debt_maturity_schedule.png", "Pro Forma Debt Maturity Schedule Post-Nov 2026 Refinancing", src)


# -----------------------------------------------------------------------------
# FIGURE 16: Net Debt, Net Leverage & Interest Coverage Deleveraging Trajectory
# -----------------------------------------------------------------------------
def make_chart_16():
    x = np.arange(len(ANN_LABELS))
    nd = get_series(ws_bs, 42) / 1000
    lev = get_series(ws_bs, 43)
    cov = get_series(ws_bs, 45)

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    bars = ax.bar(x, nd, 0.52, color=LT_BLUE, alpha=0.82, label="Net Debt ($B)")
    for i, b in enumerate(bars):
        ax.text(i, b.get_height() + 0.25, f"${b.get_height():.1f}B", ha="center", fontsize=7.6, color="#333333")
    ax2 = ax.twinx()
    ax2.plot(x, lev, color=RED, lw=2.3, marker="o", ms=5.5, label="Net Debt / Adj. EBITDA (x)")
    ax2.plot(x, cov, color=GREEN, lw=2.0, ls="--", marker="s", ms=4.5, label="GAAP EBIT / Net Interest Coverage (x)")
    for i, lv in enumerate(lev):
        ax2.text(i, lv + 0.25, f"{lv:.1f}x", ha="center", fontsize=7.6, fontweight="bold", color=RED)
    ax2.axhline(3.5, color=NAVY, lw=1.0, ls=":", label="Investment-Grade Target Threshold (~3.5x)")
    ax2.set_ylim(0, 9.5)
    ax2.set_ylabel("Leverage & Coverage Multiples (x)", fontsize=9.5, fontweight="bold")
    ax2.grid(False)

    ax.axvline(LAST_ACT_IDX + 0.5, color="#444444", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, 16.5)
    ax.set_ylabel("Net Debt ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 16 - Net Debt Reduction, Net Leverage Deleveraging & Interest Coverage (FY2022A–FY2031E)", fontsize=11.2, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=7.8, ncol=2)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "RBI FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q/PR, internal draft model (Balance Sheet tab) [ASSUMPTION]."
    finalize(fig, "chart_16_leverage_and_coverage.png", src)
    reg(16, "chart_16_leverage_and_coverage.png", "Net Debt, Net Leverage & Interest Coverage Trajectory", src)


# -----------------------------------------------------------------------------
# FIGURE 17: Up-C Partnership Structure & Share Count / 3G Overhang Reduction
# -----------------------------------------------------------------------------
def make_chart_17():
    yrs = ["YE 2021", "YE 2022", "YE 2023", "YE 2024", "YE 2025", "Oct 2026\n(Q3 10-Q)"]
    common = [309.0, 307.1, 312.5, 324.4, 346.3, 348.4]
    exch   = [150.0, 143.0, 133.6, 127.0, 109.4, 102.9]
    lp_pct = [e/(c+e)*100 for c, e in zip(common, exch)]

    x = np.arange(len(yrs))
    w = 0.54
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.bar(x, common, w, label="RBI Common Shares (NYSE/TSX: QSR)", color=NAVY)
    ax.bar(x, exch, w, bottom=common, label="RBI LP Class B Exchangeable Units (TSX: QSP — Primarily 3G)", color=AMBER)
    for i, (c, e) in enumerate(zip(common, exch)):
        ax.text(i, c + e + 8, f"{c+e:.1f}M", ha="center", fontsize=8.2, fontweight="bold", color="#222222")
    ax2 = ax.twinx()
    ax2.plot(x, lp_pct, color=RED, lw=2.2, marker="D", ms=5.5, label="Partnership Exchangeable Units % of Total")
    for i, p in enumerate(lp_pct):
        ax2.text(i, p + 1.5, f"{p:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(10, 42)
    ax2.set_ylabel("Partnership Unit Economic Share (%)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.grid(False)

    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.0, fontweight="bold")
    ax.set_ylim(0, 540)
    ax.set_ylabel("Basic Economic Shares & Units (Millions)", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 17 - Up-C Economic Share Structure & Steady 3G Capital Partnership Unit Reduction (2021–2026)", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.0)
    ax.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    src = "RBI FY2023 & FY2025 Form 10-K Note 14, Q3 2026 Form 10-Q Cover Page & Note 11 (as of Oct 23, 2026)."
    finalize(fig, "chart_17_upc_ownership_structure.png", src)
    reg(17, "chart_17_upc_ownership_structure.png", "Up-C Share Structure & 3G Capital Overhang Reduction", src)


# -----------------------------------------------------------------------------
# FIGURE 18: Bear / Base / Bull Scenario Comparison & Probability-Weighted Target
# -----------------------------------------------------------------------------
def make_chart_18():
    scens = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)", "Prob.-Weighted\nExpected Value"]
    ebitda_31 = [3264, 4052, 4870, 4058]
    prices    = [58.77, 90.21, 123.44, 90.57]
    colors    = [RED, NAVY, GREEN, TEAL]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
    b1 = ax1.bar(scens, ebitda_31, width=0.55, color=colors, alpha=0.86)
    for b in b1:
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+90, f"${b.get_height():,.0f}M", ha="center", fontsize=8.3, fontweight="bold")
    ax1.set_ylim(0, 5600)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("FY2031E GAAP EBITDA ($M)", fontsize=9.5, fontweight="bold")
    ax1.set_title("FY2031E GAAP EBITDA by Scenario", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.tick_params(axis="x", labelsize=8.2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(scens, prices, width=0.55, color=colors, alpha=0.86)
    for b in b2:
        ret = (b.get_height() / 76.66 - 1) * 100
        ax2.text(b.get_x()+b.get_width()/2, b.get_height()+2.5, f"${b.get_height():.2f}\n({ret:+.1f}%)",
                 ha="center", fontsize=8.0, fontweight="bold")
    ax2.axhline(76.66, color="#222222", lw=1.5, ls="--", label="Current Price ($76.66)")
    ax2.set_ylim(0, 148)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylabel("Blended Implied Price ($/sh)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Blended Target Price & Upside/Downside", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.tick_params(axis="x", labelsize=8.2)
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 18 - Bear / Base / Bull Scenario Outputs & 2.6:1 Asymmetric Risk/Reward", fontsize=12, fontweight="bold", color=NAVY, y=0.99)
    src = "Internal draft financial model (Scenarios & Valuation Summary tabs; live Case 1/2/3 toggle) [ASSUMPTION]."
    finalize(fig, "chart_18_scenario_comparison.png", src)
    reg(18, "chart_18_scenario_comparison.png", "Bear / Base / Bull Scenario Financial & Implied Price Comparison", src)


# -----------------------------------------------------------------------------
# FIGURE 19: Global QSR Peer Benchmarking Scatter — EV/LTM EBITDA vs. EBITDA Margin
# -----------------------------------------------------------------------------
def make_chart_19():
    tickers, margins, mults, is_qsr = [], [], [], []
    for r in range(6, 16):
        lbl = ws_cp.cell(r, 1).value
        tk = lbl.split("(")[-1].rstrip(")")
        m = float(ws_cp.cell(r, 9).value) * 100
        e = float(ws_cp.cell(r, 11).value)
        tickers.append(tk); margins.append(m); mults.append(e); is_qsr.append(False)
    # Add QSR Target row (Row 25)
    tickers.append("QSR"); margins.append(float(ws_cp.cell(25, 9).value) * 100); mults.append(float(ws_cp.cell(25, 11).value)); is_qsr.append(True)

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    for tk, m, e, qf in zip(tickers, margins, mults, is_qsr):
        ax.scatter(m, e, s=160 if qf else 85, color=RED if qf else NAVY, marker="*" if qf else "o",
                   edgecolors="white", lw=0.8, zorder=5 if qf else 3)
        ox, oy = (8, -12) if tk in ("QSR", "DPZ") else (7, 5)
        if tk == "MCD": ox, oy = (-28, 7)
        if tk == "WING": ox, oy = (7, -10)
        ax.annotate(f"{tk} ({e:.1f}x)", (m, e), xytext=(ox, oy), textcoords="offset points",
                    fontsize=8.5, fontweight="bold" if qf or tk in ("MCD", "YUM", "DPZ") else "normal",
                    color=RED if qf else "#222222")
    core_med = float(ws_cp.cell(23, 11).value)
    ax.axhline(core_med, color=TEAL, lw=1.3, ls="--", label=f"Core Franchised QSR Median EV/EBITDA ({core_med:.1f}x)")
    ax.axvline(float(ws_cp.cell(23, 9).value)*100, color=LT_GREY, lw=1.1, ls=":", label="Core Franchised Median EBITDA Margin")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(5, 60)
    ax.set_ylim(5, 28)
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 19 - Global QSR Peer Benchmarking: EV/LTM EBITDA vs. EBITDA Margin", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    src = "Yahoo Finance live market close 2026-11-27 & latest SEC 10-K/10-Q filings; QSR shown on Up-C GAAP EBITDA basis."
    finalize(fig, "chart_19_peer_ev_ebitda_vs_margin.png", src)
    reg(19, "chart_19_peer_ev_ebitda_vs_margin.png", "Global QSR Peer Scatter: EV/LTM EBITDA vs. EBITDA Margin", src)


# -----------------------------------------------------------------------------
# FIGURE 20: Comparable Companies Valuation Multiples Bar Chart (EV/EBITDA & Fwd P/E)
# -----------------------------------------------------------------------------
def make_chart_20():
    rows_data = []
    for r in range(6, 16):
        tk = ws_cp.cell(r, 1).value.split("(")[-1].rstrip(")")
        rows_data.append((tk, float(ws_cp.cell(r, 11).value), float(ws_cp.cell(r, 12).value), False))
    rows_data.append(("QSR", float(ws_cp.cell(25, 11).value), float(ws_cp.cell(25, 12).value), True))
    rows_data.sort(key=lambda z: z[1], reverse=True)

    tks = [z[0] for z in rows_data]
    ev_eb = [z[1] for z in rows_data]
    fpe = [z[2] for z in rows_data]
    cols_eb = [RED if z[3] else NAVY for z in rows_data]
    cols_pe = [RED if z[3] else BLUE for z in rows_data]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.9))
    y = np.arange(len(tks))
    ax1.barh(y, ev_eb, color=cols_eb, height=0.62, alpha=0.88)
    for i, v in enumerate(ev_eb):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.0, fontweight="bold" if tks[i] == "QSR" else "normal")
    core_med = float(ws_cp.cell(23, 11).value)
    ax1.axvline(core_med, color=AMBER, lw=1.4, ls="--", label=f"Core QSR Med: {core_med:.1f}x")
    ax1.set_yticks(y); ax1.set_yticklabels(tks, fontsize=8.5, fontweight="bold"); ax1.invert_yaxis()
    ax1.set_xlim(0, 29); ax1.set_xlabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax1.set_title("EV / LTM EBITDA", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.barh(y, fpe, color=cols_pe, height=0.62, alpha=0.88)
    for i, v in enumerate(fpe):
        ax2.text(v + 0.8, i, f"{v:.1f}x", va="center", fontsize=8.0, fontweight="bold" if tks[i] == "QSR" else "normal")
    core_pe = float(ws_cp.cell(23, 12).value)
    ax2.axvline(core_pe, color=AMBER, lw=1.4, ls="--", label=f"Core QSR Med: {core_pe:.1f}x")
    ax2.set_yticks(y); ax2.set_yticklabels(tks, fontsize=8.5, fontweight="bold"); ax2.invert_yaxis()
    ax2.set_xlim(0, 64); ax2.set_xlabel("Forward P/E (NTM, x)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Forward P/E (NTM)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 20 - Global QSR & Restaurant Peer Valuation Multiples (as of 2026-11-27)", fontsize=12, fontweight="bold", color=NAVY, y=0.99)
    src = "Yahoo Finance live close 2026-11-27; QSR EV/LTM GAAP EBITDA (16.1x) & FY27E GAAP P/E (18.0x) on Up-C basis."
    finalize(fig, "chart_20_peer_multiples_bar.png", src)
    reg(20, "chart_20_peer_multiples_bar.png", "Comparable Companies Valuation Multiples (EV/EBITDA & Fwd P/E)", src)


# -----------------------------------------------------------------------------
# FIGURE 21 (CORE PRIORITY ⭐ chart_28): DCF Sensitivity 5x5 Heatmap (Float-Safe!)
# -----------------------------------------------------------------------------
def make_chart_28():
    wacc_vals = [float(ws_dc.cell(r, 1).value) * 100 for r in range(64, 69)]
    g_vals = [float(ws_dc.cell(63, c).value) * 100 for c in range(2, 7)]
    mat = np.array([[float(ws_dc.cell(r, c).value) for c in range(2, 7)] for r in range(64, 69)], dtype=float)
    df = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(8.2, 5.3))
    sns.heatmap(df, annot=True, fmt=".2f", cmap="RdYlGn", center=76.66,
                cbar_kws={"label": "Implied Share Price ($/sh)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    # Highlight center Base Case cell (row 2, col 2) with crisp dark navy box!
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 21 - DCF Sensitivity Analysis: Implied Share Price ($/sh) by WACC & Terminal Growth (g)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    src = "Internal draft model (DCF tab live SUMPRODUCT grid; EOY t=1..5, SBC expensed, Up-C 454.28M shares; Base = $95.07) [ASSUMPTION]."
    finalize(fig, "chart_28_dcf_sensitivity_heatmap.png", src)
    reg(21, "chart_28_dcf_sensitivity_heatmap.png", "DCF 2-Way Sensitivity Heatmap (WACC vs. Terminal Growth g)", src)


# -----------------------------------------------------------------------------
# FIGURE 22 (CORE PRIORITY ⭐ chart_32): Valuation Football Field
# -----------------------------------------------------------------------------
def make_chart_32():
    methods = [
        "DCF — Perpetuity Growth\n(50% Wt | 7.42% WACC, 2.5% g)",
        "DCF — Exit EV/EBITDA\n(25% Wt | 15.0x FY31E EBITDA)",
        "Global Franchised QSR Comps\n(25% Wt | 14.0x–17.0x FY27E)",
        "Blended 12M Price Target\n(50% / 25% / 25% Weighted)",
        "52-Week Trading Range\n(Ref. Only — 0% Weight)",
    ]
    lows = [float(ws_vs.cell(6, 2).value), float(ws_vs.cell(7, 2).value), float(ws_vs.cell(8, 2).value),
            float(ws_vs.cell(10, 2).value), float(ws_vs.cell(9, 2).value)]
    bases = [float(ws_vs.cell(6, 3).value), float(ws_vs.cell(7, 3).value), float(ws_vs.cell(8, 3).value),
             float(ws_vs.cell(10, 3).value), float(ws_vs.cell(9, 3).value)]
    highs = [float(ws_vs.cell(6, 4).value), float(ws_vs.cell(7, 4).value), float(ws_vs.cell(8, 4).value),
             float(ws_vs.cell(10, 4).value), float(ws_vs.cell(9, 4).value)]
    colors = [NAVY, BLUE, TEAL, GREEN, LT_GREY]

    cur_px = float(ws_dc["B8"].value)
    tgt_px = float(ws_vs["C11"].value)

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    y = np.arange(len(methods))
    for i, (lo, ba, hi, col) in enumerate(zip(lows, bases, highs, colors)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor="white")
        ax.scatter([ba], [i], color="white", edgecolors="#111111", s=45, zorder=5)
        ax.text(lo - 1.3, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#1E293B",
                bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.92), zorder=6)
        ax.text(hi + 1.3, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#1E293B",
                bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.92), zorder=6)

    ax.axvline(cur_px, color=RED, lw=1.8, ls="--", label=f"Current Price (2026-11-27): ${cur_px:.2f}")
    ax.axvline(tgt_px, color="#111111", lw=2.0, ls="-", label=f"12M Price Target (Buy): ${tgt_px:.2f} (+17.4%)")
    ax.set_xlim(52, 140)
    ax.set_yticks(y)
    ax.set_yticklabels(methods, fontsize=8.8, fontweight="bold")
    ax.invert_yaxis()
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Equity Value per Share ($)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 22 - Valuation Football Field Summary: Restaurant Brands International (NYSE: QSR)", fontsize=11.8, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    src = "Internal draft financial model (Valuation Summary tab) & Yahoo Finance market close 2026-11-27 [ASSUMPTION]."
    finalize(fig, "chart_32_valuation_football_field.png", src)
    reg(22, "chart_32_valuation_football_field.png", "Valuation Football Field Summary Across DCF, Comps & 52W Range", src)


def main():
    makers = [
        make_chart_01, make_chart_02, make_chart_03, make_chart_04, make_chart_05,
        make_chart_06, make_chart_07, make_chart_08, make_chart_09, make_chart_10,
        make_chart_11, make_chart_12, make_chart_13, make_chart_14, make_chart_15,
        make_chart_16, make_chart_17, make_chart_18, make_chart_19, make_chart_20,
        make_chart_28, make_chart_32,
    ]
    for fn in makers:
        fn()

    # Verify every PNG via Pillow & write chart_index.txt
    lines = [
        "RESTAURANT BRANDS INTERNATIONAL INC. (NYSE: QSR) — CHART INDEX (TASK 4 DELIVERABLE)",
        "Report Date: 2026-11-30 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 95,
        f"Total Charts Generated: {len(chart_log)} (including all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for fig_num, fname, title, src in chart_log:
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        kb = p.stat().st_size / 1024.0
        assert w > 1200 and h > 600 and kb > 35, f"Chart QA failed for {fname}: {w}x{h}, {kb:.1f}KB"
        lines.append(f"Figure {fig_num:02d} | {fname} ({w}x{h}px, {kb:.0f} KB)")
        lines.append(f"          Title : {title}")
        lines.append(f"          Source: {src}")
        lines.append("")

    lines.extend([
        "=" * 95,
        "OMISSIONS LOG (No-Fabrication Policy):",
        "- Customer cohort LTV/CAC, digital order frequency cohorts, and granular store-level franchisee P&L distributions are omitted because RBI does not disclose customer cohorts or individual franchisee P&Ls in SEC Form 10-K/10-Q filings.",
        "- Precedent M&A valuation bar is omitted from the Football Field because RBI is a $47.4B enterprise-value franchisor with no near-term takeover catalyst (0% target weight per initiating-coverage guardrails).",
        "- Sell-side analyst price target distribution chart is omitted because third-party Wall Street consensus feeds are not connected in this workspace.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated & verified all {len(chart_log)} 300 DPI PNG charts + chart_index.txt successfully!")


if __name__ == "__main__":
    main()
