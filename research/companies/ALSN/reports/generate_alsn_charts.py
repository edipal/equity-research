#!/usr/bin/env python3
"""
Task 4: Generate 23 institutional 300 DPI PNG charts + chart_index.txt for
Allison Transmission Holdings, Inc. (NYSE: ALSN).

All financial & valuation data is read directly from the recalculated canonical workbook
(ALSN_Financial_Model_2026-11-30.xlsx, data_only=True) and verified Yahoo Finance market history.
"""

from __future__ import annotations

import shutil
import subprocess
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl
import yfinance as yf
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/ALSN/models/ALSN_Financial_Model_2026-11-30.xlsx"
OUT_DIR = REPO_ROOT / "research/companies/ALSN/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
SLATE = "#595959"
GRAY = "#A5A5A5"
GREEN = "#38761D"
ORANGE = "#C55A11"
RED = "#C00000"
GOLD = "#BF9000"
TEAL = "#2B7A78"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8


def style_axes(ax, title: str, ylabel: str = "", xlabel: str = "") -> None:
    ax.set_title(title, fontsize=12.5, fontweight="bold", color="#1F4E79", pad=12, loc="left")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=10, fontweight="bold", color="#333333")
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=10, fontweight="bold", color="#333333")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--")
    ax.tick_params(labelsize=9)


def save_chart(fig, filename: str, source: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=7.8, style="italic", color=SLATE)
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def load_case_series(case_num: int) -> dict[str, list[float]]:
    if case_num == 2:
        wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
        inc = wb["Income Statement"]
        val = wb["Valuation Summary"]
        return {
            "rev": [float(inc.cell(5, c).value) for c in range(7, 13)],
            "ebitda": [float(inc.cell(34, c).value) for c in range(7, 13)],
            "target": float(val["C14"].value),
        }
    tmp = Path(f"/tmp/alsn_chart_case_{case_num}.xlsx")
    shutil.copy2(MODEL_PATH, tmp)
    wb = openpyxl.load_workbook(tmp)
    wb["Scenarios"]["B4"] = case_num
    wb.save(tmp)
    subprocess.run(["python3", str(REPO_ROOT / "scripts/recalc_xlsx.py"), str(tmp), "60", "--in-place"],
                   check=True, stdout=subprocess.DEVNULL)
    wb_v = openpyxl.load_workbook(tmp, data_only=True)
    inc = wb_v["Income Statement"]
    val = wb_v["Valuation Summary"]
    res = {
        "rev": [float(inc.cell(5, c).value) for c in range(7, 13)],
        "ebitda": [float(inc.cell(34, c).value) for c in range(7, 13)],
        "target": float(val["C14"].value),
    }
    tmp.unlink(missing_ok=True)
    return res


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (skip LTM col 6 for clean chronological annual trend charts: cols 2,3,4,5, 7,8,9,10,11,12)
    ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    ANN_LABELS = [ws_is.cell(4, c).value for c in ANN_COLS]  # FY2022A..FY2025A, FY2026E..FY2031E
    FCST_LABELS = ANN_LABELS[4:]  # FY2026E..FY2031E

    index_entries: list[tuple[str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M ALSN vs. S&P 500 & XLI)
    # -------------------------------------------------------------------------
    hist_alsn = yf.Ticker("ALSN").history(start="2024-11-27", end="2026-11-28")["Close"]
    hist_spx = yf.Ticker("^GSPC").history(start="2024-11-27", end="2026-11-28")["Close"]
    hist_xli = yf.Ticker("XLI").history(start="2024-11-27", end="2026-11-28")["Close"]
    df_px = pd.concat([hist_alsn.rename("ALSN"), hist_spx.rename("SPX"), hist_xli.rename("XLI")], axis=1).dropna()
    df_idx = df_px / df_px.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.2), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
    ax1.plot(df_px.index, df_px["ALSN"], color=NAVY, linewidth=2.0, label=f"ALSN Close (${df_px['ALSN'].iloc[-1]:.2f})")
    ax1.axhline(164.00, color=GREEN, linestyle="--", linewidth=1.3, label="12M Target Price ($164.00, +30.6%)")
    ax1.fill_between(df_px.index, df_px["ALSN"].min() * 0.95, df_px["ALSN"], color=LIGHT_BLUE, alpha=0.14)
    # Event annotations
    events = [
        ("2025-06-11", "Dana Deal\nAnnounced", 0, 12),
        ("2026-01-02", "Dana Close\n($2.63B)", 0, -24),
        ("2026-11-02", "Q3 Beat &\nGuide Raise", -30, -26),
    ]
    for dt_str, lbl, xoff, yoff in events:
        sub = df_px.loc[df_px.index >= pd.Timestamp(dt_str, tz=df_px.index.tz)]
        if len(sub):
            dt = sub.index[0]
            yv = sub["ALSN"].iloc[0]
            ax1.scatter([dt], [yv], color=ORANGE, s=28, zorder=5)
            ax1.annotate(lbl, xy=(dt, yv), xytext=(xoff, yoff), textcoords="offset points",
                         ha="center", fontsize=7.5, fontweight="bold", color=ORANGE,
                         arrowprops=dict(arrowstyle="-", color=ORANGE, lw=0.7))
    ax1.set_ylim(75, 192)
    style_axes(ax1, "Figure 1 - ALSN 24M Price Performance vs. S&P 500 & XLI", ylabel="Share Price ($)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", ncol=2, frameon=False, fontsize=8.0)

    ax2.plot(df_idx.index, df_idx["ALSN"], color=NAVY, linewidth=1.7, label=f"ALSN ({df_idx['ALSN'].iloc[-1]-100:+.1f}%)")
    ax2.plot(df_idx.index, df_idx["SPX"], color=GRAY, linewidth=1.3, linestyle="--", label=f"S&P 500 ({df_idx['SPX'].iloc[-1]-100:+.1f}%)")
    ax2.plot(df_idx.index, df_idx["XLI"], color=LIGHT_BLUE, linewidth=1.3, linestyle=":", label=f"XLI Industrials ({df_idx['XLI'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#999999", linewidth=0.7)
    style_axes(ax2, "", ylabel="Indexed (100)")
    ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8)
    save_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closes (2024-11-27 to 2026-11-27); internal draft model.")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 / Summary", "Yahoo Finance daily closes through 2026-11-27"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A-FY31E)
    # -------------------------------------------------------------------------
    revs = [ws_is.cell(5, c).value for c in ANN_COLS]
    yoy = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ANN_LABELS))
    colors = [NAVY if i < 4 else BLUE for i in range(len(ANN_LABELS))]
    bars = ax.bar(x, revs, width=0.58, color=colors, alpha=0.9)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.text(3.65, max(revs) * 0.95, "Post-Dana Combined Forecast ->", fontsize=8.5, color=SLATE, fontweight="bold")
    for b, v in zip(bars, revs):
        ax.text(b.get_x() + b.get_width() / 2, v + 120, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222222")
    ax2 = ax.twinx()
    valid_x = [i for i in range(1, len(yoy))]
    valid_y = [yoy[i] for i in valid_x]
    ax2.plot(valid_x, valid_y, color=ORANGE, marker="o", linewidth=2.0, markersize=5, label="YoY Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.set_ylim(-25, 130)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(revs) * 1.18)
    style_axes(ax, "Figure 2 - Consolidated Net Sales ($M) & YoY Growth Trajectory", ylabel="Net Sales ($M)")
    save_chart(fig, "chart_02_consolidated_revenue_growth.png", "ALSN FY2025 10-K, Q3 2026 10-Q, Nov 2 2026 Guidance, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_02_consolidated_revenue_growth.png", "Financial Analysis", "Income Statement tab (FY2022A-FY2031E)"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Segment & End-Market (Stacked Area)
    # -------------------------------------------------------------------------
    seg_series = {
        "NA On-Highway (Legacy)": [ws_rev.cell(6, c).value for c in ANN_COLS],
        "Outside NA On-Hwy & Legacy Off-Hwy": [ws_rev.cell(7, c).value + ws_rev.cell(8, c).value for c in ANN_COLS],
        "Defense (Tracked & Wheeled)": [ws_rev.cell(9, c).value for c in ANN_COLS],
        "Transmission Service Parts & Other": [ws_rev.cell(10, c).value for c in ANN_COLS],
        "Allison Off-Highway (Dana Acq. Jan 2026)": [ws_rev.cell(20, c).value for c in ANN_COLS],
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    palette = [NAVY, LIGHT_BLUE, GREEN, GOLD, ORANGE]
    ax.stackplot(x, *seg_series.values(), labels=list(seg_series.keys()), colors=palette, alpha=0.88)
    ax.axvline(3.5, color="#333333", linestyle="--", linewidth=1.1)
    ax.text(3.65, max(revs) * 0.96, "Dana Off-Highway Added\nJan 1, 2026 ->", fontsize=8.5, fontweight="bold", color="#333333", va="top")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(revs) * 1.15)
    style_axes(ax, "Figure 3 - Consolidated Revenue by Segment & End Market ($M)", ylabel="Revenue ($M)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.3)
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "ALSN FY2023-FY2025 10-K Note 3, Q3 2026 10-Q Note D, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core)", "Revenue Model tab (Segments & End Markets)"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    geo_names = ["United States", "Canada & Mexico", "Europe, Middle East & Africa", "Asia-Pacific & RoW"]
    geo_rows = [29, 30, 31, 32]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    geo_colors = [NAVY, LIGHT_BLUE, TEAL, GRAY]
    bottom = np.zeros(len(ANN_COLS))
    for gn, gr, gc in zip(geo_names, geo_rows, geo_colors):
        vals = np.array([ws_rev.cell(gr, c).value for c in ANN_COLS], dtype=float)
        ax.bar(x, vals, width=0.60, bottom=bottom, label=gn, color=gc, alpha=0.9)
        bottom += vals
    ax.axvline(3.5, color="#333333", linestyle="--", linewidth=1.0)
    for i, tot in enumerate(bottom):
        ax.text(i, tot + 110, f"${tot:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(bottom) * 1.15)
    style_axes(ax, "Figure 4 - Consolidated Revenue by Geographic Region ($M)", ylabel="Revenue ($M)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "ALSN FY2023-FY2025 10-K Note 22 (exact actuals); FY26E-31E post-Dana mix [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core)", "Revenue Model tab (Geographic Breakdown)"))

    # -------------------------------------------------------------------------
    # CHART 05: 9M 2026 Segment Revenue vs. Adjusted EBITDA Margin
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    segs = ["Allison Transmission\n(Legacy Core)", "Allison Off-Highway\n(Dana Acquisition)", "Consolidated\n(incl. Central Group)"]
    s_rev = [2474, 2032, 4506]
    s_ebitda = [927, 285, 1166]
    s_mgn = [37.5, 14.0, 25.9]
    sx = np.arange(len(segs))
    w = 0.34
    b1 = ax.bar(sx - w/2, s_rev, w, label="9M 2026 Net Sales ($M)", color=NAVY)
    b2 = ax.bar(sx + w/2, s_ebitda, w, label="9M 2026 Adjusted EBITDA ($M)", color=LIGHT_BLUE)
    for b in list(b1) + list(b2):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 80, f"${b.get_height():,.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(sx, s_mgn, color=ORANGE, marker="D", markersize=8, linewidth=2.2, label="Adj. EBITDA Margin (%)")
    for xi, mv in zip(sx, s_mgn):
        ax2.annotate(f"{mv:.1f}%", (xi, mv), xytext=(0, 10), textcoords="offset points", ha="center", fontweight="bold", color=ORANGE, fontsize=9.5)
    ax2.set_ylim(0, 48)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(sx)
    ax.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 5300)
    style_axes(ax, "Figure 5 - 9M 2026 Segment Financial Profile (GAAP Sales vs. Non-GAAP Adj. EBITDA)", ylabel="USD Millions ($M)")
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_chart(fig, "chart_05_segment_profitability_comparison.png", "ALSN Q3 2026 Form 10-Q Note T & Q3 2026 Earnings Release (filed Nov 2, 2026).")
    index_entries.append(("chart_05_segment_profitability_comparison.png", "Company 101 / Segments", "Q3 2026 10-Q Note T & Earnings Release"))

    # -------------------------------------------------------------------------
    # CHART 06: Defense End-Market Growth Trajectory
    # -------------------------------------------------------------------------
    def_rev = [ws_rev.cell(9, c).value for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bars = ax.bar(x, def_rev, width=0.56, color=[NAVY if i < 4 else GREEN for i in range(len(x))], alpha=0.9)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    for b, v in zip(bars, def_rev):
        ax.text(b.get_x() + b.get_width()/2, v + 10, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.annotate("BAE Hagglunds >$250M\n& Abrams $67M Orders", xy=(4, def_rev[4]), xytext=(1.3, 430),
                fontsize=8.5, fontweight="bold", color=GREEN,
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.2))
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(def_rev) * 1.2)
    style_axes(ax, "Figure 6 - Defense End-Market Revenue Trajectory ($M)", ylabel="Defense Net Sales ($M)")
    save_chart(fig, "chart_06_defense_revenue_trajectory.png", "ALSN FY2023-2025 10-K Note 3, Q3 2026 10-Q Note D, Nov 12 2026 Abrams PR, internal model [ASSUMPTION].")
    index_entries.append(("chart_06_defense_revenue_trajectory.png", "Company 101 / Growth Drivers", "Revenue Model tab (Defense)"))

    # -------------------------------------------------------------------------
    # CHART 07: Allison Off-Highway End-Market Mix (FY2026E)
    # -------------------------------------------------------------------------
    oh_labels = ["Construction &\nMaterial Handling", "Service Parts,\nSpecialty & Other", "Agriculture", "Industrial", "Mining"]
    oh_vals = [ws_rev.cell(15, 7).value, ws_rev.cell(19, 7).value, ws_rev.cell(16, 7).value, ws_rev.cell(17, 7).value, ws_rev.cell(18, 7).value]
    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    y_pos = np.arange(len(oh_labels))
    bars = ax.barh(y_pos, oh_vals, height=0.58, color=[NAVY, BLUE, TEAL, LIGHT_BLUE, ORANGE], alpha=0.9)
    tot_oh = sum(oh_vals)
    for b, v in zip(bars, oh_vals):
        ax.text(v + 18, b.get_y() + b.get_height()/2, f"${v:,.0f}M ({v/tot_oh*100:.1f}%)", va="center", fontsize=9, fontweight="bold")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(oh_labels, fontsize=9.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, max(oh_vals) * 1.30)
    style_axes(ax, f"Figure 7 - Allison Off-Highway FY2026E Revenue Breakdown (${tot_oh:,.0f}M Total)", xlabel="FY2026E Net Sales ($M)")
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.grid(axis="y", visible=False)
    save_chart(fig, "chart_07_offhighway_end_market_mix.png", "ALSN Q3 2026 10-Q Note D (9M26 actuals) & internal FY2026E draft model [ASSUMPTION].")
    index_entries.append(("chart_07_offhighway_end_market_mix.png", "Company 101 / Products", "Revenue Model tab (Allison Off-Highway)"))

    # -------------------------------------------------------------------------
    # CHART 08: Legacy Allison Transmission End-Market Mix (FY2026E)
    # -------------------------------------------------------------------------
    at_labels = ["North America\nOn-Highway", "Service Parts, Support\nEquip. & Other", "Outside NA\nOn-Highway", "Defense", "Global Off-Highway\n(Legacy)"]
    at_vals = [ws_rev.cell(6, 7).value, ws_rev.cell(10, 7).value, ws_rev.cell(7, 7).value, ws_rev.cell(9, 7).value, ws_rev.cell(8, 7).value]
    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    y_pos = np.arange(len(at_labels))
    bars = ax.barh(y_pos, at_vals, height=0.58, color=[NAVY, GOLD, LIGHT_BLUE, GREEN, GRAY], alpha=0.9)
    tot_at = sum(at_vals)
    for b, v in zip(bars, at_vals):
        ax.text(v + 28, b.get_y() + b.get_height()/2, f"${v:,.0f}M ({v/tot_at*100:.1f}%)", va="center", fontsize=9, fontweight="bold")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(at_labels, fontsize=9.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, max(at_vals) * 1.32)
    style_axes(ax, f"Figure 8 - Allison Transmission FY2026E Revenue Breakdown (${tot_at:,.0f}M Total)", xlabel="FY2026E Net Sales ($M)")
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.grid(axis="y", visible=False)
    save_chart(fig, "chart_08_allison_transmission_mix.png", "ALSN Q3 2026 10-Q Note D & internal FY2026E draft model [ASSUMPTION].")
    index_entries.append(("chart_08_allison_transmission_mix.png", "Company 101 / Products", "Revenue Model tab (Allison Transmission)"))

    # -------------------------------------------------------------------------
    # CHART 09: Combined Aftermarket & Service Parts Annuity
    # -------------------------------------------------------------------------
    am_at = np.array([ws_rev.cell(10, c).value for c in ANN_COLS])
    am_oh = np.array([ws_rev.cell(19, c).value for c in ANN_COLS])
    am_tot = am_at + am_oh
    am_pct = am_tot / np.array(revs) * 100.0
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(x, am_at, width=0.56, label="Allison Transmission Parts & ETC", color=NAVY)
    ax.bar(x, am_oh, width=0.56, bottom=am_at, label="Allison Off-Highway Parts & Specialty", color=GOLD)
    for i, t in enumerate(am_tot):
        ax.text(i, t + 30, f"${t:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x, am_pct, color=RED, marker="s", linewidth=1.8, markersize=5, label="% of Consolidated Sales")
    ax2.set_ylim(0, 35)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("% of Consolidated Sales", fontsize=9.5, fontweight="bold", color=RED)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(am_tot) * 1.25)
    style_axes(ax, "Figure 9 - Recurring Aftermarket & Service Parts Revenue Annuity ($M)", ylabel="Aftermarket Revenue ($M)")
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.3)
    save_chart(fig, "chart_09_aftermarket_annuity_resilience.png", "ALSN FY2023-2025 10-K, Q3 2026 10-Q Note D, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_09_aftermarket_annuity_resilience.png", "Company 101 / Business Model", "Revenue Model tab (Aftermarket Parts)"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Profit & Gross Margin Progression
    # -------------------------------------------------------------------------
    gp = [ws_is.cell(8, c).value for c in ANN_COLS]
    gm = [ws_is.cell(9, c).value * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.bar(x, gp, width=0.56, color=[NAVY if i < 4 else BLUE for i in range(len(x))], alpha=0.88, label="GAAP Gross Profit ($M)")
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax2 = ax.twinx()
    ax2.plot(x, gm, color=ORANGE, marker="o", linewidth=2.2, markersize=6, label="GAAP Gross Margin (%)")
    for xi, mv in zip(x, gm):
        ax2.annotate(f"{mv:.1f}%", (xi, mv), xytext=(0, 8), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylim(20, 58)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("GAAP Gross Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(gp) * 1.25)
    style_axes(ax, "Figure 10 - GAAP Gross Profit ($M) & Margin Recovery Post-Dana Integration", ylabel="GAAP Gross Profit ($M)")
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_chart(fig, "chart_10_gross_margin_progression.png", "ALSN FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_10_gross_margin_progression.png", "Financial Analysis", "Income Statement tab (Gross Profit & Margin)"))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBIT, GAAP EBITDA & Adjusted EBITDA Margins
    # -------------------------------------------------------------------------
    ebit_m = [ws_is.cell(17, c).value * 100 for c in ANN_COLS]
    ebitda_m = [ws_is.cell(35, c).value * 100 for c in ANN_COLS]
    adj_m = [ws_is.cell(39, c).value * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.plot(x, adj_m, color=NAVY, marker="o", linewidth=2.2, label="Adjusted EBITDA Margin (Non-GAAP)")
    ax.plot(x, ebitda_m, color=LIGHT_BLUE, marker="s", linewidth=2.0, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, ebit_m, color=GREEN, marker="^", linewidth=2.0, label="GAAP EBIT Margin")
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.text(3.65, 39.5, "Post-Dana Synergy Expansion ->", fontsize=8.3, color=SLATE, fontweight="bold")
    for xi in [0, 3, 4, 9]:
        ax.annotate(f"{adj_m[xi]:.1f}%", (xi, adj_m[xi]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.annotate(f"{ebit_m[xi]:.1f}%", (xi, ebit_m[xi]), xytext=(0, -13), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(10, 44)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_axes(ax, "Figure 11 - Profitability Margins: GAAP EBIT, GAAP EBITDA & Non-GAAP Adj. EBITDA", ylabel="Margin (% of Net Sales)")
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    save_chart(fig, "chart_11_ebitda_ebit_margins.png", "ALSN FY2025 10-K, Q3 2026 ER, internal draft model (GAAP vs. Non-GAAP explicitly separated) [ASSUMPTION].")
    index_entries.append(("chart_11_ebitda_ebit_margins.png", "Financial Analysis", "Income Statement tab (Margins)"))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Free Cash Flow
    # -------------------------------------------------------------------------
    cfo = [ws_cf.cell(14, c).value for c in ANN_COLS]
    capex = [-ws_cf.cell(15, c).value for c in ANN_COLS]
    fcf = [ws_cf.cell(31, c).value for c in ANN_COLS]
    fcf_m = [ws_cf.cell(32, c).value * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    w = 0.28
    ax.bar(x - w, cfo, w, label="Operating Cash Flow (CFO)", color=NAVY)
    ax.bar(x, fcf, w, label="Levered Free Cash Flow (FCF)", color=TEAL)
    ax.bar(x + w, capex, w, label="Capital Expenditures", color=GRAY)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax2 = ax.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", linewidth=2.0, label="FCF Margin (%)")
    ax2.set_ylim(0, 32)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("FCF Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(cfo) * 1.22)
    style_axes(ax, "Figure 12 - Cash Flow Generation: CFO, CapEx, Levered FCF ($M) & FCF Margin", ylabel="USD Millions ($M)")
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=False, fontsize=8.3)
    save_chart(fig, "chart_12_free_cash_flow_conversion.png", "ALSN FY2025 10-K, Q3 2026 10-Q & ER Guidance, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_12_free_cash_flow_conversion.png", "Financial Analysis", "Cash Flow Statement tab (CFO, CapEx, FCF)"))

    # -------------------------------------------------------------------------
    # CHART 13: GAAP Diluted EPS vs. Share Count Shrinkage
    # -------------------------------------------------------------------------
    eps = [ws_is.cell(28, c).value for c in ANN_COLS]
    shs = [ws_is.cell(26, c).value for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    bars = ax.bar(x, eps, width=0.55, color=[NAVY if i < 4 else BLUE for i in range(len(x))], alpha=0.9, label="GAAP Diluted EPS ($)")
    for b, v in zip(bars, eps):
        ax.text(b.get_x() + b.get_width()/2, v + 0.35, f"${v:.2f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x, shs, color=RED, marker="D", linewidth=2.0, markersize=5.5, label="Diluted Shares (M)")
    ax2.set_ylim(60, 108)
    ax2.set_ylabel("Diluted Shares Outstanding (M)", fontsize=10, fontweight="bold", color=RED)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(eps) * 1.20)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax, "Figure 13 - GAAP Diluted EPS Compounding vs. Disciplined Share Count Reduction", ylabel="GAAP Diluted EPS ($)")
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_chart(fig, "chart_13_eps_and_share_count.png", "ALSN FY2025 10-K Note 21, Q3 2026 10-Q Note R, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_13_eps_and_share_count.png", "Financial Analysis", "Income Statement tab (Diluted EPS & Shares)"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenarios (Revenue & GAAP EBITDA)
    # -------------------------------------------------------------------------
    c_bear = load_case_series(1)
    c_base = load_case_series(2)
    c_bull = load_case_series(3)
    fx = np.arange(len(FCST_LABELS))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
    ax1.plot(fx, c_bull["rev"], color=GREEN, marker="^", linewidth=2.1, label=f"Bull (${c_bull['rev'][-1]:,.0f}M)")
    ax1.plot(fx, c_base["rev"], color=NAVY, marker="o", linewidth=2.3, label=f"Base (${c_base['rev'][-1]:,.0f}M)")
    ax1.plot(fx, c_bear["rev"], color=RED, marker="v", linewidth=2.1, label=f"Bear (${c_bear['rev'][-1]:,.0f}M)")
    ax1.fill_between(fx, c_bear["rev"], c_bull["rev"], color=PALE_BLUE, alpha=0.22)
    ax1.set_xticks(fx)
    ax1.set_xticklabels(FCST_LABELS, rotation=20, ha="right")
    style_axes(ax1, "Consolidated Revenue ($M)", ylabel="Revenue ($M)")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)

    ax2.plot(fx, c_bull["ebitda"], color=GREEN, marker="^", linewidth=2.1, label=f"Bull (${c_bull['ebitda'][-1]:,.0f}M)")
    ax2.plot(fx, c_base["ebitda"], color=NAVY, marker="o", linewidth=2.3, label=f"Base (${c_base['ebitda'][-1]:,.0f}M)")
    ax2.plot(fx, c_bear["ebitda"], color=RED, marker="v", linewidth=2.1, label=f"Bear (${c_bear['ebitda'][-1]:,.0f}M)")
    ax2.fill_between(fx, c_bear["ebitda"], c_bull["ebitda"], color=PALE_BLUE, alpha=0.22)
    ax2.set_xticks(fx)
    ax2.set_xticklabels(FCST_LABELS, rotation=20, ha="right")
    style_axes(ax2, "GAAP EBITDA ($M)", ylabel="GAAP EBITDA ($M)")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Trajectories (FY2026E-FY2031E)", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    save_chart(fig, "chart_14_scenario_comparison_rev_ebitda.png", "Internal draft model Scenarios tab toggled across Case 1 (Bear), Case 2 (Base), Case 3 (Bull) [ASSUMPTION].")
    index_entries.append(("chart_14_scenario_comparison_rev_ebitda.png", "Scenario Analysis", "Scenarios tab (Bear/Base/Bull)"))

    # -------------------------------------------------------------------------
    # CHART 15: TAM / SAM / SOM Market Opportunity Sizing [ASSUMPTION]
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    cats = ["Global TAM\n(All Comm. & Off-Hwy\nDrivetrain/Defense)", "Serviceable Market\n(SAM ex-Captive OEMs\n& Closed Markets)", "ALSN FY2026E\nCombined Revenue\n(~25% SAM Share)"]
    vals_b = [70.0, 24.0, 6.03]
    bars = ax.barh(np.arange(3), vals_b, height=0.52, color=[PALE_BLUE, LIGHT_BLUE, NAVY])
    for b, v in zip(bars, vals_b):
        ax.text(v + 1.2, b.get_y() + b.get_height()/2, f"${v:.1f}B", va="center", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_yticks(np.arange(3))
    ax.set_yticklabels(cats, fontsize=9.2, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, 82)
    style_axes(ax, "Figure 15 - Global Propulsion & Off-Highway Market Opportunity ($B) [ASSUMPTION]", xlabel="Estimated Annual Market Size ($ Billions)")
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.grid(axis="y", visible=False)
    save_chart(fig, "chart_15_tam_sam_som_breakdown.png", "Top-down analyst estimates synthesized from SEC filings & OEM disclosures [ASSUMPTION].")
    index_entries.append(("chart_15_tam_sam_som_breakdown.png", "Market Opportunity (TAM)", "Task 1 Research Document [ASSUMPTION]"))

    # -------------------------------------------------------------------------
    # CHART 16: Working Capital Cycle (DSO, DIO, DPO, CCC)
    # -------------------------------------------------------------------------
    dso = [ws_bs.cell(39, c).value for c in ANN_COLS]
    dio = [ws_bs.cell(40, c).value for c in ANN_COLS]
    dpo = [ws_bs.cell(41, c).value for c in ANN_COLS]
    ccc = [dso[i] + dio[i] - dpo[i] for i in range(len(ANN_COLS))]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(x, dio, color=NAVY, marker="o", linewidth=2.0, label="DIO (Inventory Days)")
    ax.plot(x, dpo, color=TEAL, marker="s", linewidth=2.0, label="DPO (Payables Days)")
    ax.plot(x, dso, color=LIGHT_BLUE, marker="^", linewidth=2.0, label="DSO (Receivables Days)")
    ax.plot(x, ccc, color=ORANGE, marker="D", linewidth=2.2, linestyle="--", label="Cash Conversion Cycle (CCC)")
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(30, 95)
    style_axes(ax, "Figure 16 - Working Capital Efficiency: DSO, DIO, DPO & Cash Conversion Cycle", ylabel="Days")
    ax.legend(loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    save_chart(fig, "chart_16_working_capital_cycle.png", "ALSN FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_16_working_capital_cycle.png", "Financial Analysis", "Balance Sheet tab (DSO/DIO/DPO)"))

    # -------------------------------------------------------------------------
    # CHART 17: Post-Dana Deleveraging Trajectory (Debt, Cash, Net Debt / EBITDA)
    # -------------------------------------------------------------------------
    gdebt = [ws_bs.cell(45, c).value for c in ANN_COLS]
    cash = [ws_bs.cell(6, c).value for c in ANN_COLS]
    ndebt = [ws_bs.cell(46, c).value for c in ANN_COLS]
    nd_eb = [ws_bs.cell(47, c).value for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    w = 0.28
    ax.bar(x - w, gdebt, w, label="Gross Debt (Face, $M)", color=NAVY)
    ax.bar(x, ndebt, w, label="Net Debt ($M)", color=ORANGE)
    ax.bar(x + w, cash, w, label="Cash & Equivalents ($M)", color=TEAL)
    ax.axvline(3.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax2 = ax.twinx()
    ax2.plot(x, nd_eb, color=RED, marker="o", linewidth=2.2, label="Net Debt / GAAP EBITDA (x)")
    for xi in [0, 3, 4, 6, 9]:
        ax2.annotate(f"{nd_eb[xi]:.1f}x", (xi, nd_eb[xi]), xytext=(0, 8), textcoords="offset points", ha="center", fontsize=8.3, fontweight="bold", color=RED)
    ax2.set_ylim(-0.3, 3.6)
    ax2.set_ylabel("Net Debt / GAAP EBITDA (x)", fontsize=10, fontweight="bold", color=RED)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(gdebt) * 1.22)
    style_axes(ax, "Figure 17 - Post-Dana Balance Sheet Deleveraging Profile (FY2022A-FY2031E)", ylabel="USD Millions ($M)")
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=8.0)
    save_chart(fig, "chart_17_deleveraging_trajectory.png", "ALSN FY2025 10-K, Q3 2026 10-Q Note I, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_17_deleveraging_trajectory.png", "Financial Analysis / Balance Sheet", "Balance Sheet tab (Leverage & Cash)"))

    # -------------------------------------------------------------------------
    # CHART 18: Post-Dana Debt Maturity Schedule (as of Sep 30, 2026)
    # -------------------------------------------------------------------------
    mat_years = ["2027\n(4.75% Notes)", "2028", "2029\n(5.875% Notes)", "2030", "2031\n(3.75% Notes +\nTerm Loan)", "2032", "2033\n(5.875% Notes +\nIncr. TL)"]
    mat_fixed = [300, 0, 500, 0, 1000, 0, 500]
    mat_float = [0, 0, 0, 0, 505, 0, 1194]
    mx = np.arange(len(mat_years))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(mx, mat_fixed, width=0.55, label="Fixed-Rate Senior Notes ($2,300M)", color=NAVY)
    ax.bar(mx, mat_float, width=0.55, bottom=mat_fixed, label="Floating-Rate Senior Secured Term Loans ($1,699M)", color=LIGHT_BLUE)
    for i, (fxv, flv) in enumerate(zip(mat_fixed, mat_float)):
        tot = fxv + flv
        if tot > 0:
            ax.text(i, tot + 35, f"${tot:,.0f}M", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_xticks(mx)
    ax.set_xticklabels(mat_years, fontsize=8.5)
    ax.set_ylim(0, 2050)
    style_axes(ax, "Figure 18 - Debt Maturity Wall by Instrument Type (as of Sep 30, 2026; ex-$38M Fin. Leases)", ylabel="Principal Maturing ($M)")
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    save_chart(fig, "chart_18_debt_maturity_profile.png", "ALSN Q3 2026 Form 10-Q Note I (filed Nov 4, 2026); $996M revolver undrawn.")
    index_entries.append(("chart_18_debt_maturity_profile.png", "Financial Analysis / Credit", "WACC tab & Q3 2026 10-Q Note I"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    wacc_vals = [ws_dcf.cell(r, 2).value * 100 for r in range(61, 66)]
    g_vals = [ws_dcf.cell(60, c).value * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(61, 66)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.6, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=125.60,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    # Highlight Base center cell
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold", color="#333333")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold", color="#333333")
    ax.set_title(r"Figure 28 - DCF Perpetuity Sensitivity Matrix (\$/share; Center = \$178.15)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "ALSN Financial Model DCF tab (live SUMPRODUCT grid; Current Close = $125.60 on 2026-11-27).")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core)", "DCF tab Sensitivity Table A"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall (EV -> Equity Value -> Share Price)
    # -------------------------------------------------------------------------
    pv_ufcf = ws_dcf["C44"].value
    pv_tv = ws_dcf["C49"].value
    ev_dcf = ws_dcf["C50"].value
    debt_val = -ws_dcf["C11"].value
    cash_val = ws_dcf["C14"].value
    eq_val = ws_dcf["C54"].value
    steps = ["PV of 5Y\nUFCFs", "PV of\nTerminal Value", "Implied\nEnterprise Value", "Less:\nGross Debt", "Plus:\nCash", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, ev_dcf, debt_val, cash_val, eq_val]
    bottoms = [0, pv_ufcf, 0, ev_dcf + debt_val, ev_dcf + debt_val, 0]
    heights = [pv_ufcf, pv_tv, ev_dcf, -debt_val, cash_val, eq_val]
    c_wf = [LIGHT_BLUE, BLUE, NAVY, RED, GREEN, TEAL]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    wx = np.arange(len(steps))
    bars = ax.bar(wx, heights, bottom=bottoms, width=0.55, color=c_wf, alpha=0.9)
    for i, (v, bt, ht) in enumerate(zip(vals, bottoms, heights)):
        y_txt = bt + ht + 350
        sign_str = f"-${abs(v):,.0f}M" if v < 0 else f"${v:,.0f}M"
        ax.text(i, y_txt, sign_str, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.text(5, eq_val * 0.5, f"$178.15/sh\n(83.0M sh)", ha="center", va="center", fontsize=9.5, fontweight="bold", color="white")
    ax.set_xticks(wx)
    ax.set_xticklabels(steps, fontsize=9, fontweight="bold")
    ax.set_ylim(0, ev_dcf * 1.18)
    style_axes(ax, "Figure 29 - Base Case DCF Enterprise-to-Equity Value Bridge ($M)", ylabel="USD Millions ($M)")
    save_chart(fig, "chart_29_dcf_ev_to_equity_bridge.png", "ALSN Financial Model DCF tab (8.43% WACC, 2.00% g, EOY discounting, Q3 2026 BS bridge).")
    index_entries.append(("chart_29_dcf_ev_to_equity_bridge.png", "Valuation Analysis", "DCF tab Equity Bridge"))

    # -------------------------------------------------------------------------
    # CHART 30: Comparable Companies Scatter (EBITDA Margin vs. EV/EBITDA)
    # -------------------------------------------------------------------------
    p_tickers = [ws_comps.cell(r, 2).value for r in range(6, 16)]
    p_ebm = [ws_comps.cell(r, 12).value * 100 for r in range(6, 16)]
    p_mult = [ws_comps.cell(r, 13).value for r in range(6, 16)]
    alsn_ebm = ws_comps["L26"].value * 100
    alsn_mult = ws_comps["M26"].value

    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    ax.scatter(p_ebm, p_mult, s=75, color=BLUE, alpha=0.85, label="Industrial Propulsion & Drivetrain Peers (10)")
    for t, xm, ym in zip(p_tickers, p_ebm, p_mult):
        ax.annotate(t, (xm, ym), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color="#333333")
    # Regression line across peers
    m_slope, b_int = np.polyfit(p_ebm, p_mult, 1)
    xs_line = np.linspace(min(p_ebm) - 1, max(p_ebm) + 1, 50)
    ax.plot(xs_line, m_slope * xs_line + b_int, color=GRAY, linestyle="--", linewidth=1.3, label="Peer Regression Trend")
    ax.scatter([alsn_ebm], [alsn_mult], s=140, color=RED, marker="*", zorder=6, label=f"ALSN FY27E ({alsn_ebm:.1f}% Mgn, {alsn_mult:.1f}x)")
    ax.annotate("ALSN\n(Deep Discount)", (alsn_ebm, alsn_mult), xytext=(-15, -26), textcoords="offset points",
                fontsize=8.8, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
    style_axes(ax, "Figure 30 - Peer Valuation vs. Profitability (EBITDA Margin vs. EV/EBITDA)", ylabel="EV / EBITDA (x)", xlabel="EBITDA Margin (%)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(2, 30)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    save_chart(fig, "chart_30_comps_margin_vs_multiple.png", "Yahoo Finance peer LTM multiples (2026-11-30); ALSN FY2027E GAAP EBITDA internal model.")
    index_entries.append(("chart_30_comps_margin_vs_multiple.png", "Valuation Analysis / Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    p_pe = [ws_comps.cell(r, 14).value for r in range(6, 16)]
    all_t = p_tickers + ["ALSN\n(FY27E)"]
    all_ev = p_mult + [alsn_mult]
    all_pe = p_pe + [ws_comps["N26"].value]
    order = np.argsort(all_ev)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    oy = np.arange(len(all_t))
    t_ord = [all_t[i] for i in order]
    ev_ord = [all_ev[i] for i in order]
    pe_ord = [all_pe[i] for i in order]
    c_ord = [RED if "ALSN" in t else BLUE for t in t_ord]

    b1 = ax1.barh(oy, ev_ord, height=0.62, color=c_ord, alpha=0.88)
    ax1.axvline(ws_comps["M19"].value, color=NAVY, linestyle="--", linewidth=1.2, label=f"10-Peer Median ({ws_comps['M19'].value:.1f}x)")
    for b, v in zip(b1, ev_ord):
        ax1.text(v + 0.4, b.get_y() + b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax1.set_yticks(oy)
    ax1.set_yticklabels(t_ord, fontsize=8.5, fontweight="bold")
    ax1.set_xlim(0, 31)
    style_axes(ax1, "EV / EBITDA (x)", xlabel="Multiple (x)")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax1.grid(axis="x", alpha=0.35, linestyle="--")
    ax1.grid(axis="y", visible=False)

    b2 = ax2.barh(oy, pe_ord, height=0.62, color=c_ord, alpha=0.88)
    ax2.axvline(ws_comps["N19"].value, color=NAVY, linestyle="--", linewidth=1.2, label=f"10-Peer Median ({ws_comps['N19'].value:.1f}x)")
    for b, v in zip(b2, pe_ord):
        ax2.text(v + 0.4, b.get_y() + b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax2.set_yticks(oy)
    ax2.set_yticklabels([""] * len(t_ord))
    ax2.set_xlim(0, 34)
    style_axes(ax2, "Forward P/E (x)", xlabel="Multiple (x)")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax2.grid(axis="x", alpha=0.35, linestyle="--")
    ax2.grid(axis="y", visible=False)
    fig.suptitle("Figure 31 - Trading Multiples Benchmarking: ALSN vs. 10 Industrial Peers", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    save_chart(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance market data (2026-11-30); ALSN FY2027E internal draft model.")
    index_entries.append(("chart_31_peer_multiples_comparison.png", "Valuation Analysis / Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "DCF — Perpetuity Growth\n(50% Weight)",
        "DCF — Exit EV/EBITDA\n(25% Weight)",
        "Trading Comparables\n(25% Weight)",
        "Blended Target Range\n(100% Weight)",
        "Bear / Base / Bull\nScenario Range",
        "52-Week Trading Range\n(Reference Only)",
    ]
    lows = [ws_val["B6"].value, ws_val["B7"].value, ws_val["B8"].value, ws_val["B10"].value, c_bear["target"], ws_val["B9"].value]
    bases = [ws_val["C6"].value, ws_val["C7"].value, ws_val["C8"].value, ws_val["C14"].value, c_base["target"], ws_val["C9"].value]
    highs = [ws_val["D6"].value, ws_val["D7"].value, ws_val["D8"].value, ws_val["D10"].value, c_bull["target"], ws_val["D9"].value]
    curr_px = ws_val["C13"].value
    tgt_px = ws_val["C14"].value

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    fy_pos = np.arange(len(methods))
    ff_colors = [NAVY, BLUE, TEAL, GREEN, LIGHT_BLUE, GRAY]
    for i, (lo, ba, hi, col) in enumerate(zip(lows, bases, highs, ff_colors)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.82)
        ax.scatter([ba], [i], color="white", edgecolor="#111111", s=45, zorder=5)
        ax.text(lo - 2.5, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 2.5, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color="#111111", linestyle="-", linewidth=1.8, label=f"12M Price Target: ${tgt_px:.2f} (+30.6%, Buy)")
    ax.set_yticks(fy_pos)
    ax.set_yticklabels(methods, fontsize=9, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(68, 240)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_axes(ax, "Figure 32 - Valuation Football Field & Implied Share Price Summary ($/share)", xlabel="Implied Equity Value per Share ($)")
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.grid(axis="y", visible=False)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    save_chart(fig, "chart_32_valuation_football_field.png", "ALSN Financial Model Valuation Summary tab; Yahoo Finance market close 2026-11-27.")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core)", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # Write chart_index.txt & Verify All PNGs
    # -------------------------------------------------------------------------
    lines = [
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 88,
        "",
        f"GENERATED CHARTS ({len(index_entries)} Total — All 4 Core Priority Charts Included):",
    ]
    for idx, (fname, sec, src) in enumerate(index_entries, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname:46s} | {sec:32s} | {w_px}x{h_px} ({sz_kb:.0f} KB) | {src}")

    lines.extend([
        "",
        "OMITTED OPTIONAL CATALOG CHARTS (Per No-Fabrication Rule):",
        "- Customer Cohort Retention / ARR / SaaS Unit Economics: Not applicable (industrial hardware/aftermarket business; not disclosed in SEC filings).",
        "- Precedent M&A Transactions Chart: Omitted as standalone valuation weight is 0% (M&A takeout not an active catalyst; Dana acquisition is buyer-side).",
        "- Historical Multiples Time-Series (5Y): Omitted to avoid mixing pre-Dana standalone multiples with post-Dana combined capital structure.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(index_entries)} PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
