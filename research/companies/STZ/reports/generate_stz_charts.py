#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator for Constellation Brands, Inc. (NYSE: STZ).
Generates 22 crisp 300 DPI PNG charts directly from the LibreOffice-recalculated
STZ_Financial_Model_2026-11-30.xlsx workbook, verified yfinance CSVs, and primary SEC filings.
"""

from __future__ import annotations

import json
import subprocess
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
STZ_DIR = REPO_ROOT / "research" / "companies" / "STZ"
MODEL_PATH = STZ_DIR / "models" / "STZ_Financial_Model_2026-11-30.xlsx"
DATA_DIR = STZ_DIR / "data"
OUT_DIR = STZ_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
GREEN = "#3B7D23"
ORANGE = "#D96B27"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
LIGHT_GREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "text.parse_math": False,
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10.5,
    "axes.labelweight": "bold",
    "xtick.labelsize": 9.5,
    "ytick.labelsize": 9.5,
})


def finish_chart(fig, out_path: Path, source_text: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    fig.tight_layout(rect=(0.0, 0.035, 1.0, 0.98))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def load_case_series(case_num: int) -> dict:
    """Temporarily evaluate Bear/Bull case in /tmp to plot exact 3-scenario trajectories."""
    tmp = Path(f"/tmp/stz_chart_case_{case_num}.xlsx")
    wb = openpyxl.load_workbook(MODEL_PATH)
    wb["Scenarios"]["B4"].value = case_num
    wb.save(tmp)
    subprocess.run(["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(tmp), "60", "--in-place"],
                   check=True, capture_output=True)
    wbd = openpyxl.load_workbook(tmp, data_only=True)
    ws_is, ws_cf = wbd["Income Statement"], wbd["Cash Flow Statement"]
    res = {
        "rev": [ws_is.cell(8, c).value for c in range(6, 11)],
        "eps": [ws_is.cell(35, c).value for c in range(6, 11)],
        "fcf": [ws_cf.cell(33, c).value for c in range(6, 11)],
    }
    tmp.unlink(missing_ok=True)
    return res


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    # Annual columns: FY24A(2), FY25A(3), FY26A(4), FY27E(6), FY28E(7), FY29E(8), FY30E(9), FY31E(10)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10]
    ann_labels = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    proj_labels = ["FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    def row_vals(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value) for c in cols]

    chart_log: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500 & XLP)
    # -------------------------------------------------------------------------
    stz_px = pd.read_csv(DATA_DIR / "price_history_daily.csv", index_col=0, parse_dates=True)
    spx_px = pd.read_csv(DATA_DIR / "sp500_history_daily.csv", index_col=0, parse_dates=True)
    xlp_px = pd.read_csv(DATA_DIR / "xlp_history_daily.csv", index_col=0, parse_dates=True)
    for df in (stz_px, spx_px, xlp_px):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)
    cutoff = pd.Timestamp("2026-11-27")
    start_dt = pd.Timestamp("2024-11-27")
    df_m = pd.DataFrame({
        "STZ": stz_px.loc[(stz_px.index >= start_dt) & (stz_px.index <= cutoff), "Close"],
        "SPX": spx_px.loc[(spx_px.index >= start_dt) & (spx_px.index <= cutoff), "Close"],
        "XLP": xlp_px.loc[(xlp_px.index >= start_dt) & (xlp_px.index <= cutoff), "Close"],
    }).dropna()
    df_idx = df_m / df_m.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [2.2, 1.0]}, sharex=True)
    ax1.plot(df_m.index, df_m["STZ"], color=NAVY, lw=2.2, label="STZ Share Price ($)")
    ax1.axhline(188.0, color=GREEN, ls="--", lw=1.4, label="12M Price Target: $188.00 (+33.4%)")
    ax1.axhline(140.98, color=RED, ls=":", lw=1.2, label="Close (2026-11-27): $140.98")
    min_dt = df_m["STZ"].idxmin()
    ax1.annotate(f"52W Low\n$110.60", xy=(min_dt, df_m["STZ"].min()), xytext=(min_dt - pd.Timedelta(days=95), df_m["STZ"].min() + 18),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0), fontsize=8.5, fontweight="bold", color=RED)
    ax1.set_ylabel("STZ Price ($/sh)")
    ax1.set_title("Figure 1 - Constellation Brands (STZ) 24-Month Share Price & Relative Performance")
    ax1.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(df_idx.index, df_idx["STZ"], color=NAVY, lw=1.8, label="STZ (Indexed=100)")
    ax2.plot(df_idx.index, df_idx["XLP"], color=ORANGE, lw=1.4, ls="--", label="Consumer Staples (XLP)")
    ax2.plot(df_idx.index, df_idx["SPX"], color=GREY, lw=1.4, ls=":", label="S&P 500 (^GSPC)")
    ax2.set_ylabel("Indexed (100)")
    ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_01_stock_price_performance.png",
                     "Yahoo Finance daily closing prices through 2026-11-27; internal draft target price ($188.00).")
    chart_log.append((p.name, "Page 1 Summary", "STZ 24M Price vs. XLP & S&P 500", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Net Sales & YoY Growth
    # -------------------------------------------------------------------------
    revs = row_vals(ws_is, 8)
    rev_g = [None] + [revs[i] / revs[i - 1] - 1.0 for i in range(1, len(revs))]
    x = np.arange(len(ann_labels))
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    colors = [NAVY if i < 3 else LIGHT_BLUE for i in range(len(ann_labels))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, edgecolor="white", label="Consolidated Net Sales ($M)")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 180, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.text(2.6, max(revs) * 1.09, "Projected [ASSUMPTION] ->", fontsize=8.5, color=GREY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_ylabel("Consolidated Net Sales ($M)")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels)
    ax1.set_title("Figure 2 - Consolidated Net Sales ($M) & YoY Growth Trajectory (FY24A–FY31E)")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], [g * 100 for g in rev_g[1:]], color=ORANGE, marker="o", lw=2.2, label="YoY Net Sales Growth (%)")
    ax2.axhline(0, color=DARK_GREY, lw=0.7, ls=":")
    ax2.set_ylabel("YoY Growth (%)", color=ORANGE)
    ax2.set_ylim(-15, 10)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=8.8)
    p = finish_chart(fig, OUT_DIR / "chart_02_consolidated_revenue_growth.png",
                     "FY2026 Form 10-K (filed 2026-04-22); internal draft model FY27E–FY31E [ASSUMPTION]. FY26 reflects 2025 Wine/SVEDKA divestitures.")
    chart_log.append((p.name, "Financial Analysis", "Consolidated Net Sales & YoY Growth", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE): Revenue by Product/Segment — Stacked Area
    # -------------------------------------------------------------------------
    beer_rev = row_vals(ws_rev, 6)
    ws_rev_s = row_vals(ws_rev, 8)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(x, beer_rev, ws_rev_s, labels=["Beer Segment (~92%–93% of Sales)", "Wine & Spirits (Fine Wine & Craft Spirits)"],
                 colors=[NAVY, ORANGE], alpha=0.88)
    ax.axvline(2.5, color=DARK_GREY, ls="--", lw=1.2)
    ax.text(2.6, 10600, "Projected [ASSUMPTION] ->", fontsize=8.8, color=DARK_GREY)
    for i in [0, 2, 3, 7]:
        pct_b = beer_rev[i] / (beer_rev[i] + ws_rev_s[i]) * 100
        ax.text(i, beer_rev[i] * 0.5, f"Beer\n{pct_b:.1f}%", ha="center", va="center", color="white", fontsize=8.8, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 11600)
    ax.set_ylabel("Net Sales ($M)")
    ax.set_title("Figure 3 - Revenue by Operating Segment (Stacked Area, FY24A–FY31E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_03_revenue_by_product_stacked_area.png",
                     "FY2026 Form 10-K Note 23; internal draft model (Revenue Model tab) [ASSUMPTION].")
    chart_log.append((p.name, "Financial Analysis (CORE)", "Revenue by Product/Segment (Stacked Area)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    us_rev = row_vals(ws_rev, 23)
    nonus_rev = row_vals(ws_rev, 24)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.bar(x, us_rev, width=0.58, label="United States (98.5% FY26A / 98.8% Projected)", color=NAVY)
    ax.bar(x, nonus_rev, width=0.58, bottom=us_rev, label="Non-U.S. (Canada, Italy, NZ, Australia)", color=ORANGE)
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    for i, (u, nu) in enumerate(zip(us_rev, nonus_rev)):
        ax.text(i, u + nu + 170, f"{u/(u+nu)*100:.1f}% US", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 11500)
    ax.set_ylabel("Net Sales ($M)")
    ax.set_title("Figure 4 - Revenue by Geography (Stacked Bar, FY24A–FY31E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_04_revenue_by_geography_stacked_bar.png",
                     "FY2026 Form 10-K Note 23; internal draft model (Revenue Model tab) [ASSUMPTION].")
    chart_log.append((p.name, "Financial Analysis (CORE)", "Revenue by Geography (Stacked Bar)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 05: Geographic Asymmetry (98.5% U.S. Revenue vs. 89.4% Mexico PP&E)
    # -------------------------------------------------------------------------
    fig, axes = plt.subplots(1, 2, figsize=(9.0, 4.4))
    axes[0].pie([9005.7, 133.3], labels=["United States\n$9,005.7M (98.5%)", "Non-U.S.\n$133.3M (1.5%)"],
                colors=[NAVY, ORANGE], startangle=140, textprops={"fontsize": 9.5, "fontweight": "bold"},
                wedgeprops={"edgecolor": "white", "linewidth": 1.5})
    axes[0].set_title("FY2026 Net Sales by Geography\n(Total: $9,139.0M)", fontsize=11, fontweight="bold", color=NAVY)
    axes[1].pie([7620.0, 900.9], labels=["Non-U.S. (Primarily Mexico)\n$7,620.0M (89.4%)", "United States\n$900.9M (10.6%)"],
                colors=[RED, LIGHT_BLUE], startangle=140, textprops={"fontsize": 9.5, "fontweight": "bold"},
                wedgeprops={"edgecolor": "white", "linewidth": 1.5})
    axes[1].set_title("FY2026 Net PP&E by Geography\n(Total: $8,520.9M)", fontsize=11, fontweight="bold", color=RED)
    fig.suptitle("Figure 5 - Core Structural Asymmetry: U.S. Demand vs. Mexican Production Footprint", fontsize=12.5, fontweight="bold", y=1.02)
    p = finish_chart(fig, OUT_DIR / "chart_05_us_sales_vs_mexico_ppe_asymmetry.png",
                     "Constellation Brands FY2026 Form 10-K, Note 23 Geographic Data (as of February 28, 2026).")
    chart_log.append((p.name, "Company 101", "U.S. Revenue vs. Mexico PP&E Asymmetry", "FY2026 10-K Note 23"))

    # -------------------------------------------------------------------------
    # CHART 06: Strategic Evolution Milestones Timeline
    # -------------------------------------------------------------------------
    milestones = [
        (1945, "Founded as Canandaigua\nIndustries (Marvin Sands)"),
        (2004, "Acquires Robert Mondavi\n($1.36B Wine Roll-Up)"),
        (2013, "Acquires U.S. Modelo Rights\n& Nava Brewery ($4.75B)"),
        (2018, "Canopy Growth ($4B+)\nCannabis Investment"),
        (2022, "Eliminates Dual-Class B\nStock ($1.5B Governance)"),
        (2024, "Converts Canopy to Non-Voting\nExchangeable Shares ($21M)"),
        (2025, "Divests SVEDKA ($409M) &\nMainstream Wine ($846M)"),
        (2026, "Nicholas Fink CEO (Apr) &\nSpikedAde RTD ($75M, Oct)"),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 4.4))
    xs = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
    for i, (yr, desc) in enumerate(milestones):
        y_off = 0.65 if i % 2 == 0 else -0.65
        ax.plot([i, i], [0, y_off * 0.72], color=BLUE, lw=1.4)
        ax.scatter(i, 0, s=90, color=ORANGE if yr >= 2025 else NAVY, zorder=3, edgecolors="white", lw=1.5)
        ax.text(i, y_off * 0.85, f"{yr}\n{desc}", ha="center", va="bottom" if y_off > 0 else "top",
                fontsize=8.2, fontweight="bold" if yr in (2013, 2025, 2026) else "normal",
                bbox=dict(boxstyle="round,pad=0.25", fc=PALE_BLUE if yr in (2013, 2025, 2026) else "#F7F9FC", ec=BLUE, lw=0.7))
    ax.set_xlim(-0.7, len(milestones) - 0.3); ax.set_ylim(-1.6, 1.6)
    ax.axis("off")
    ax.set_title("Figure 6 - Constellation Brands Strategic Transformation Timeline (1945–2026)", pad=12)
    p = finish_chart(fig, OUT_DIR / "chart_06_company_milestones_timeline.png",
                     "Constellation Brands SEC filings (FY2026 10-K, Q2 FY2027 10-Q/8-K, 2026 DEF 14A) & company history.")
    chart_log.append((p.name, "Company 101", "Company Milestones Timeline", "FY2026 10-K & Q2 FY27 8-K"))

    # -------------------------------------------------------------------------
    # CHART 07: Beer Shipments (M Cases) & Realized Revenue per Case ($/Case)
    # -------------------------------------------------------------------------
    ship = row_vals(ws_rev, 16)
    rev_case = row_vals(ws_rev, 20)
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bars = ax1.bar(x, ship, width=0.55, color=[NAVY if i < 3 else LIGHT_BLUE for i in range(len(ann_labels))], label="Beer Shipments (M Cases)")
    for b, v in zip(bars, ship):
        ax1.text(b.get_x() + b.get_width() / 2, v + 6, f"{v:.1f}M", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=DARK_GREY)
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.set_ylim(0, max(ship) * 1.20)
    ax1.set_ylabel("Beer Shipments (M 24-Pack Cases)")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels)
    ax1.set_title("Figure 7 - Beer Segment Volume (M Cases) & Realized Net Sales per Case ($/Case)")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, rev_case, color=ORANGE, marker="s", lw=2.3, label="Realized Net Sales / Case ($)")
    for xi, v in zip(x, rev_case):
        ax2.text(xi, v + 0.35, f"${v:.2f}", ha="center", va="bottom", fontsize=8.3, color=ORANGE, fontweight="bold")
    ax2.set_ylim(18.0, 23.5)
    ax2.set_ylabel("Realized Net Sales per Case ($)", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    p = finish_chart(fig, OUT_DIR / "chart_07_beer_shipments_depletions_pricing.png",
                     "FY2025/FY2026 Form 10-K MD&A; internal draft model (Revenue Model tab) [ASSUMPTION].")
    chart_log.append((p.name, "Products & Operations", "Beer Shipments & Realized $/Case", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 08: Q2 FY2027 Brand Portfolio Depletion Momentum
    # -------------------------------------------------------------------------
    brands = ["Mi CAMPO\nTequila (W&S)", "Pacifico\n(#2 Share Gainer)", "Victoria\n(#10 Share Gainer)",
              "Kim Crawford\nWine (W&S)", "Modelo Chelada\n(#6 Share Gainer)", "Total Beer\nSegment",
              "Modelo Especial\n(#1 U.S. Beer)", "Corona Extra\n(Top-5 U.S. Beer)"]
    depls = [51.0, 19.0, 15.0, 11.0, 5.0, -0.6, -2.0, -5.0]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    bcolors = [GREEN if v > 0 else RED for v in depls]
    y_pos = np.arange(len(brands))[::-1]
    bars = ax.barh(y_pos, depls, height=0.6, color=bcolors, alpha=0.88)
    ax.axvline(0, color=DARK_GREY, lw=1.0)
    for bar, v in zip(bars, depls):
        off = 1.2 if v >= 0 else -1.2
        ax.text(v + off, bar.get_y() + bar.get_height() / 2, f"{v:+.1f}%", va="center",
                ha="left" if v >= 0 else "right", fontsize=9.2, fontweight="bold", color=GREEN if v > 0 else RED)
    ax.set_yticks(y_pos); ax.set_yticklabels(brands)
    ax.set_xlim(-12, 60)
    ax.set_xlabel("Q2 FY2027 YoY Depletion Volume Growth (%)")
    ax.set_title("Figure 8 - Q2 FY2027 Brand Depletion Momentum: Next-Wave Growth Offsetting Core Softness")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_08_q2_fy27_brand_depletion_momentum.png",
                     "Constellation Brands Q2 FY2027 Earnings Release (Form 8-K, Exhibit 99.1, filed October 6, 2026).")
    chart_log.append((p.name, "Products & Operations", "Q2 FY2027 Brand Depletion Momentum", "Q2 FY27 Form 8-K"))

    # -------------------------------------------------------------------------
    # CHART 09: Customer/Distributor Concentration & Beneficial Ownership
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    dist_lbl = ["Reyes Beer\nDivision", "Southern\nGlazer's", "Next 8 Top\nDistributors", "All Other\nDistributors"]
    dist_val = [27.5, 6.7, 25.8, 40.0]
    ax1.barh(dist_lbl[::-1], dist_val[::-1], color=[LIGHT_GREY, LIGHT_BLUE, ORANGE, NAVY], height=0.55)
    for i, v in enumerate(dist_val[::-1]):
        ax1.text(v + 0.8, i, f"{v:.1f}%", va="center", fontsize=9.0, fontweight="bold")
    ax1.set_xlim(0, 48); ax1.set_xlabel("% of FY2026 Consolidated Net Sales")
    ax1.set_title("Top Customer Concentration (FY26)", fontsize=11, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    own_lbl = ["Sands Family\n(11.5M pledged)", "Capital World\nInvestors", "BlackRock,\nInc.", "Vanguard\nCapital Mgmt", "Other Public\nShareholders"]
    own_val = [12.4, 7.3, 6.1, 6.1, 68.1]
    ax2.barh(own_lbl[::-1], own_val[::-1], color=[LIGHT_GREY, LIGHT_BLUE, BLUE, BLUE, RED], height=0.55)
    for i, v in enumerate(own_val[::-1]):
        ax2.text(v + 1.0, i, f"{v:.1f}%", va="center", fontsize=9.0, fontweight="bold")
    ax2.set_xlim(0, 80); ax2.set_xlabel("% of Class A Voting Shares")
    ax2.set_title("Major Beneficial Ownership (2026)", fontsize=11, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 9 - Distributor Concentration & Beneficial Ownership Structure", fontsize=12.5, fontweight="bold", y=1.02)
    p = finish_chart(fig, OUT_DIR / "chart_09_distributor_concentration_and_ownership.png",
                     "FY2026 Form 10-K Note 22 (Customers) & 2026 DEF 14A Proxy Statement (Beneficial Ownership, filed 2026-06-08).")
    chart_log.append((p.name, "Customers & Governance", "Distributor Concentration & Ownership", "FY26 10-K Note 22 & DEF 14A"))

    # -------------------------------------------------------------------------
    # CHART 10: Consolidated Gross, Comparable EBIT & GAAP EBIT Margins
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in row_vals(ws_is, 12)]
    gaap_ebit_m = [v * 100 for v in row_vals(ws_is, 20)]
    comp_ebit_m = [ws_is.cell(41, c).value / ws_is.cell(8, c).value * 100 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.3, label="GAAP Gross Margin (%)")
    ax.plot(x, comp_ebit_m, color=GREEN, marker="s", lw=2.3, label="Comparable Operating Margin (%) [Non-GAAP]")
    ax.plot(x, gaap_ebit_m, color=ORANGE, marker="^", lw=2.0, ls="--", label="GAAP Operating Margin (%)")
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax.annotate("FY25 Wine Goodwill\nImpairment ($2.8B)", xy=(1, gaap_ebit_m[1]), xytext=(1.35, 11),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1), fontsize=8.5, fontweight="bold", color=RED)
    for i in [0, 2, 3, 7]:
        ax.text(i, gm[i] + 1.4, f"{gm[i]:.1f}%", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax.text(i, comp_ebit_m[i] + 1.4, f"{comp_ebit_m[i]:.1f}%", ha="center", fontsize=8.3, color=GREEN, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 62)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Net Sales)")
    ax.set_title("Figure 10 - Consolidated Gross Margin & GAAP vs. Comparable Operating Margin (FY24A–FY31E)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_10_gross_and_operating_margins.png",
                     "FY2026 Form 10-K; internal draft model (Income Statement tab) [ASSUMPTION].")
    chart_log.append((p.name, "Financial Analysis", "Gross & Operating Margin Trajectory", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 11: Segment Comparable EBIT Margins (Beer vs. Wine & Spirits)
    # -------------------------------------------------------------------------
    beer_m = [v * 100 for v in row_vals(ws_rev, 31)]
    ws_m = [v * 100 for v in row_vals(ws_rev, 33)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    w = 0.36
    b1 = ax.bar(x - w / 2, beer_m, width=w, color=NAVY, label="Beer Comparable EBIT Margin (%)")
    b2 = ax.bar(x + w / 2, ws_m, width=w, color=ORANGE, label="Wine & Spirits Comparable EBIT Margin (%)")
    for b, v in zip(b1, beer_m):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.8, f"{v:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    for b, v in zip(b2, ws_m):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.8, f"{v:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=ORANGE)
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, 46)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Segment Comparable EBIT Margin (%)")
    ax.set_title("Figure 11 - Segment Profitability: Best-in-Class Beer Margins vs. Wine & Spirits Recovery")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_11_segment_ebit_margins.png",
                     "FY2026 Form 10-K Note 23; internal draft model (Revenue Model tab) [ASSUMPTION].")
    chart_log.append((p.name, "Financial Analysis", "Segment Comparable EBIT Margins", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 12: Post-Veracruz CapEx Moderation & FCF Inflection
    # -------------------------------------------------------------------------
    cfo = row_vals(ws_cf, 15)
    capex = [abs(v) for v in row_vals(ws_cf, 18)]
    fcf = row_vals(ws_cf, 33)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 34)]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.1))
    w = 0.27
    ax1.bar(x - w, cfo, width=w, color=LIGHT_BLUE, label="Operating Cash Flow (CFO, $M)")
    ax1.bar(x, capex, width=w, color=RED, alpha=0.82, label="Capital Expenditures ($M)")
    b_fcf = ax1.bar(x + w, fcf, width=w, color=NAVY, label="Levered Free Cash Flow ($M)")
    for b, v in zip(b_fcf, fcf):
        ax1.text(b.get_x() + b.get_width() / 2, v + 55, f"${v:,.0f}", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.set_ylim(0, 3800)
    ax1.set_ylabel("Cash Flow ($M)")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels)
    ax1.set_title("Figure 12 - The Veracruz CapEx Inflection: Stepping Down to ~$540M Unlocks $2.36B FCF")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=GREEN, marker="o", lw=2.3, label="FCF Margin (% of Net Sales)")
    ax2.set_ylim(0, 32)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("FCF Margin (%)", color=GREEN)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    p = finish_chart(fig, OUT_DIR / "chart_12_capex_moderation_and_fcf_inflection.png",
                     "FY2026 Form 10-K; Q2 FY2027 8-K guidance ($1.6B–$1.7B FY27 FCF); internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Analysis", "CapEx Step-Down & FCF Inflection", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Capital Allocation & Diluted Share Count Shrinkage
    # -------------------------------------------------------------------------
    buyb = [abs(v) for v in row_vals(ws_cf, 26)]
    divs = [abs(v) for v in row_vals(ws_cf, 27)]
    shs = row_vals(ws_is, 34)
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    ax1.bar(x, capex, width=0.55, color=LIGHT_GREY, label="Capital Expenditures ($M)")
    ax1.bar(x, divs, width=0.55, bottom=capex, color=BLUE, label="Cash Dividends Paid ($M)")
    ax1.bar(x, buyb, width=0.55, bottom=np.array(capex) + np.array(divs), color=NAVY, label="Share Repurchases ($M)")
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.set_ylim(0, 3600)
    ax1.set_ylabel("Annual Capital Deployment ($M)")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels)
    ax1.set_title("Figure 13 - Capital Allocation Mix & Buyback-Driven Diluted Share Count Shrinkage")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, shs, color=RED, marker="D", lw=2.4, label="Weighted Avg. Diluted Shares (M)")
    for xi, v in zip(x, shs):
        ax2.text(xi, v + 2.0, f"{v:.1f}M", ha="center", fontsize=8.2, fontweight="bold", color=RED)
    ax2.set_ylim(130, 198)
    ax2.set_ylabel("Diluted Shares (Millions)", color=RED)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    p = finish_chart(fig, OUT_DIR / "chart_13_capital_allocation_and_share_count.png",
                     "FY2026 Form 10-K; Q2 FY2027 10-Q ($4.0B 2025 Authorization); internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Analysis", "Capital Allocation & Share Count", "CF & IS tabs"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Trajectories (Revenue, EPS, FCF)
    # -------------------------------------------------------------------------
    bear_s = load_case_series(1)
    base_s = {
        "rev": [ws_is.cell(8, c).value for c in range(6, 11)],
        "eps": [ws_is.cell(35, c).value for c in range(6, 11)],
        "fcf": [ws_cf.cell(33, c).value for c in range(6, 11)],
    }
    bull_s = load_case_series(3)
    xp = np.arange(5)
    fig, axes = plt.subplots(1, 3, figsize=(10.5, 4.2))
    panels = [
        ("rev", "Net Sales ($M)", "${:,.0f}"),
        ("eps", "GAAP Diluted EPS ($)", "${:.2f}"),
        ("fcf", "Levered FCF ($M)", "${:,.0f}"),
    ]
    for ax, (key, title, fmt) in zip(axes, panels):
        ax.plot(xp, bull_s[key], color=GREEN, marker="^", lw=2.2, label="Bull ($244)")
        ax.plot(xp, base_s[key], color=NAVY, marker="o", lw=2.4, label="Base ($188)")
        ax.plot(xp, bear_s[key], color=RED, marker="v", lw=2.2, ls="--", label="Bear ($126)")
        ax.fill_between(xp, bear_s[key], bull_s[key], color=PALE_BLUE, alpha=0.28)
        ax.set_xticks(xp); ax.set_xticklabels(proj_labels, rotation=25)
        ax.set_title(title, fontsize=10.5, fontweight="bold")
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    axes[0].legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    fig.suptitle("Figure 14 - Bear / Base / Bull Financial Trajectories (FY27E–FY31E) [ASSUMPTION]", fontsize=12.5, fontweight="bold", y=1.03)
    p = finish_chart(fig, OUT_DIR / "chart_14_bear_base_bull_scenarios.png",
                     "Internal draft financial model (Scenarios tab live toggle Cases 1/2/3) [ASSUMPTION].")
    chart_log.append((p.name, "Scenario Analysis", "Bear/Base/Bull Financial Trajectories", "Scenarios tab"))

    # -------------------------------------------------------------------------
    # CHART 15: GAAP Diluted EPS vs. Comparable Diluted EPS Trajectory
    # -------------------------------------------------------------------------
    gaap_eps = row_vals(ws_is, 35)
    comp_eps = row_vals(ws_is, 44)
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    w = 0.36
    b1 = ax.bar(x - w / 2, gaap_eps, width=w, color=LIGHT_BLUE, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x + w / 2, comp_eps, width=w, color=NAVY, label="Comparable Diluted EPS ($) [Non-GAAP]")
    ax.axhline(0, color=DARK_GREY, lw=0.8)
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    for b, v in zip(b1, gaap_eps):
        ax.text(b.get_x() + b.get_width() / 2, v + (0.35 if v >= 0 else -0.85), f"${v:.2f}", ha="center", fontsize=7.8, color=BLUE, fontweight="bold")
    for b, v in zip(b2, comp_eps):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.35, f"${v:.2f}", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_labels)
    ax.set_ylim(-2.5, 19.0)
    ax.set_ylabel("Diluted EPS ($/share)")
    ax.set_title("Figure 15 - GAAP vs. Comparable Diluted EPS: Convergence Post Wine Impairments")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_15_gaap_vs_comparable_eps_bridge.png",
                     "FY2026 Form 10-K; Q2 FY2027 8-K Guidance ($11.85–$12.55 GAAP / $11.20–$11.90 Comp.); internal draft model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Analysis", "GAAP vs. Comparable Diluted EPS", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 16: Net Leverage Deleveraging & Senior Note Maturity Wall
    # -------------------------------------------------------------------------
    net_lev = row_vals(ws_bs, 47)
    net_debt = row_vals(ws_bs, 45)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.6))
    ax1.bar(x, [v / 1000.0 for v in net_debt], width=0.55, color=LIGHT_BLUE, label="Net Debt ($B)")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, rotation=30)
    ax1.set_ylabel("Net Debt ($ Billions)"); ax1.set_ylim(0, 14.5)
    ax1.set_title("Deleveraging Trajectory (FY24A–FY31E)", fontsize=10.8, fontweight="bold")
    ax1.spines["top"].set_visible(False)
    ax1b = ax1.twinx()
    ax1b.plot(x, net_lev, color=NAVY, marker="o", lw=2.3, label="Net Debt / Comp. EBITDA (x)")
    ax1b.axhline(3.0, color=RED, ls="--", lw=1.1, label="Target ~3.0x")
    ax1b.set_ylim(1.5, 3.8); ax1b.set_ylabel("Net Leverage (x)", color=NAVY)
    ax1b.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax1b.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True, facecolor="white", fontsize=7.8)

    mat_yrs = ["FY27", "FY28", "FY29", "FY30", "FY31", "Thereafter\n(FY32–FY50)"]
    mat_vals = [604.1, 1802.6, 901.2, 801.3, 1101.4, 5150.6]
    bars2 = ax2.bar(np.arange(len(mat_yrs)), [v / 1000.0 for v in mat_vals], width=0.58, color=[BLUE, RED, BLUE, BLUE, BLUE, NAVY])
    for b, v in zip(bars2, mat_vals):
        ax2.text(b.get_x() + b.get_width() / 2, v / 1000.0 + 0.12, f"${v/1000:.2f}B", ha="center", fontsize=8.3, fontweight="bold")
    ax2.set_xticks(np.arange(len(mat_yrs))); ax2.set_xticklabels(mat_yrs, fontsize=8.5)
    ax2.set_ylim(0, 6.2); ax2.set_ylabel("Principal Maturities ($ Billions)")
    ax2.set_title("Long-Term Debt Maturity Wall (FY26 10-K)", fontsize=10.8, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 16 - Balance Sheet Deleveraging & Senior Notes Maturity Schedule", fontsize=12.5, fontweight="bold", y=1.02)
    p = finish_chart(fig, OUT_DIR / "chart_16_leverage_and_debt_maturity_profile.png",
                     "FY2026 Form 10-K Note 13 (Debt Payments as of Feb 28, 2026); Balance Sheet tab [ASSUMPTION].")
    chart_log.append((p.name, "Balance Sheet & Credit", "Net Leverage & Debt Maturity Wall", "Balance Sheet tab & 10-K Note 13"))

    # -------------------------------------------------------------------------
    # CHART 17: Peer Scatter — EBITDA Margin vs. LTM EV/EBITDA
    # -------------------------------------------------------------------------
    peer_rows = list(range(5, 14))
    p_names = [ws_c.cell(r, 1).value.split("(")[-1].rstrip(")") for r in peer_rows]
    p_margins = [ws_c.cell(r, 9).value * 100 for r in peer_rows]
    p_eveb = [ws_c.cell(r, 11).value for r in peer_rows]
    p_fpe = [ws_c.cell(r, 12).value for r in peer_rows]
    stz_m = ws_c.cell(21, 9).value * 100
    stz_eveb = ws_c.cell(21, 11).value
    stz_fpe = ws_c.cell(21, 12).value
    med_eveb = ws_c.cell(17, 11).value
    med_m = ws_c.cell(17, 9).value * 100

    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    ax.scatter(p_margins, p_eveb, s=110, color=BLUE, alpha=0.85, edgecolors="white", lw=1.2, label="Global Beverage Alcohol Peers (n=9)")
    for nm, xm, ym in zip(p_names, p_margins, p_eveb):
        ax.annotate(nm, (xm, ym), textcoords="offset points", xytext=(6, 4), fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.scatter([stz_m], [stz_eveb], s=220, color=RED, marker="*", zorder=5, edgecolors="black", lw=0.8, label=f"STZ (36.8% Margin, {stz_eveb:.1f}x EV/EBITDA)")
    ax.annotate("STZ (Value Disconnect:\n#1 Margin, Below-Median Multiple)", (stz_m, stz_eveb),
                textcoords="offset points", xytext=(-135, -34), fontsize=8.8, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))
    ax.axvline(med_m, color=GREY, ls="--", lw=1.0, label=f"Peer Median Margin ({med_m:.1f}%)")
    ax.axhline(med_eveb, color=ORANGE, ls="--", lw=1.0, label=f"Peer Median EV/EBITDA ({med_eveb:.1f}x)")
    # Linear regression trendline over alcohol peers
    z = np.polyfit(p_margins, p_eveb, 1)
    xs_fit = np.linspace(8, 39, 50)
    ax.plot(xs_fit, np.polyval(z, xs_fit), color=LIGHT_BLUE, ls=":", lw=1.4, label="Peer Regression Line")
    ax.set_xlim(7, 41); ax.set_ylim(4.5, 16.0)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("LTM EBITDA Margin (%)")
    ax.set_ylabel("LTM EV / EBITDA (x)")
    ax.set_title("Figure 17 - Global Beverage Alcohol Comps: Profitability vs. EV/EBITDA Multiple")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_17_peer_ebitda_margin_vs_ev_ebitda.png",
                     "Comparable Companies tab; Yahoo Finance audited statements & market close 2026-11-27.")
    chart_log.append((p.name, "Valuation / Comps", "Peer EBITDA Margin vs. EV/EBITDA Scatter", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 18: Peer Trading Multiples Horizontal Bar (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    all_lbls = p_names + ["STZ"]
    all_ev = p_eveb + [stz_eveb]
    all_pe = p_fpe + [stz_fpe]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 5.0))

    order1 = np.argsort(all_ev)
    cols1 = [RED if all_lbls[i] == "STZ" else NAVY for i in order1]
    ax1.barh(np.arange(len(order1)), [all_ev[i] for i in order1], color=cols1, height=0.62)
    ax1.axvline(med_eveb, color=ORANGE, ls="--", lw=1.5, label=f"Peer Median: {med_eveb:.1f}x")
    for idx_y, i in enumerate(order1):
        ax1.text(all_ev[i] + 0.2, idx_y, f"{all_ev[i]:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(np.arange(len(order1))); ax1.set_yticklabels([all_lbls[i] for i in order1], fontweight="bold")
    ax1.set_xlim(0, 16.5); ax1.set_xlabel("LTM EV / EBITDA (x)"); ax1.set_title("LTM EV / EBITDA", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    med_pe = ws_c.cell(17, 12).value
    order2 = np.argsort(all_pe)
    cols2 = [RED if all_lbls[i] == "STZ" else BLUE for i in order2]
    ax2.barh(np.arange(len(order2)), [all_pe[i] for i in order2], color=cols2, height=0.62)
    ax2.axvline(med_pe, color=ORANGE, ls="--", lw=1.5, label=f"Peer Median: {med_pe:.1f}x")
    for idx_y, i in enumerate(order2):
        ax2.text(all_pe[i] + 0.25, idx_y, f"{all_pe[i]:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(np.arange(len(order2))); ax2.set_yticklabels([all_lbls[i] for i in order2], fontweight="bold")
    ax2.set_xlim(0, 24.0); ax2.set_xlabel("Forward P/E (x)"); ax2.set_title("Forward P/E (NTM / FY27E)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 18 - Global Beverage Alcohol Peer Trading Multiples vs. STZ", fontsize=12.5, fontweight="bold", y=1.02)
    p = finish_chart(fig, OUT_DIR / "chart_18_peer_multiples_comparison.png",
                     "Comparable Companies tab; Yahoo Finance market close 2026-11-27; STZ FY27E Comparable EPS $11.81.")
    chart_log.append((p.name, "Valuation / Comps", "Peer EV/EBITDA & Forward P/E Bar Chart", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE): DCF Perpetuity Growth 5x5 Sensitivity Heatmap (Float-Safe!)
    # -------------------------------------------------------------------------
    w_vals = [ws_dcf.cell(r, 1).value * 100 for r in range(58, 63)]
    g_vals = [ws_dcf.cell(57, c).value * 100 for c in range(2, 7)]
    mat_pgr = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(58, 63)], dtype=float)
    df_pgr = pd.DataFrame(mat_pgr, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(df_pgr, annot=True, fmt=".2f", cmap="RdYlGn", center=140.98,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10.0, "weight": "bold"}, ax=ax)
    # Highlight Base Center cell (row=2, col=2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)")
    ax.set_title("Figure 19 - DCF Perpetuity Growth 5×5 Sensitivity Heatmap ($/share; Center = $206.70)")
    plt.yticks(rotation=0)
    p = finish_chart(fig, OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png",
                     "DCF tab live SUMPRODUCT sensitivity matrix (EOY discounting); centered on WACC 6.73% & g 1.50%.")
    chart_log.append((p.name, "Valuation / DCF (CORE)", "DCF Perpetuity Growth 5x5 Sensitivity Heatmap", "DCF tab rows 57-62"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = ws_dcf["B41"].value / 1000.0
    pv_tv = ws_dcf["B44"].value / 1000.0
    ev_v = ws_dcf["B45"].value / 1000.0
    debt_v = ws_dcf["B48"].value / 1000.0   # negative
    nci_v = ws_dcf["B49"].value / 1000.0    # negative
    cash_eq_v = ws_dcf["B50"].value / 1000.0
    eq_v = ws_dcf["B51"].value / 1000.0

    wf_lbls = ["PV of Explicit\nUFCF (5Y)", "PV of Terminal\nValue (EOY)", "Implied\nEnterprise Value",
               "Less: Gross\nDebt", "Less: NCI\n(O-I JV)", "Plus: Cash &\nOpus One JV", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_v, debt_v, nci_v, cash_eq_v, eq_v]
    bottoms = [0.0, pv_ufcf, 0.0, ev_v + debt_v, ev_v + debt_v + nci_v, ev_v + debt_v + nci_v, 0.0]
    heights = [pv_ufcf, pv_tv, ev_v, abs(debt_v), abs(nci_v), cash_eq_v, eq_v]
    wf_cols = [LIGHT_BLUE, BLUE, NAVY, RED, ORANGE, GREEN, GREEN]

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    xw = np.arange(len(wf_lbls))
    bars = ax.bar(xw, heights, bottom=bottoms, width=0.58, color=wf_cols, edgecolor="white")
    for i, (b, h, bot, raw) in enumerate(zip(bars, heights, bottoms, wf_vals)):
        top_y = bot + h
        lbl_str = f"${raw:+.2f}B" if i in (3, 4, 5) else f"${raw:.2f}B"
        if i == 6:
            lbl_str += f"\n(${ws_dcf['B52'].value:.2f}/sh)"
        ax.text(b.get_x() + b.get_width() / 2, top_y + 0.9, lbl_str, ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.6)
    ax.set_ylim(0, 52.0)
    ax.set_ylabel("Valuation ($ Billions)")
    ax.set_title("Figure 20 - Base Case DCF Perpetuity Growth Enterprise-to-Equity Value Bridge ($B)")
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_29_dcf_value_bridge_waterfall.png",
                     "DCF tab (Perpetuity Growth Method; WACC 6.73%, g 1.50%, 169.82M diluted shares).")
    chart_log.append((p.name, "Valuation / DCF", "DCF Enterprise-to-Equity Value Bridge", "DCF tab rows 41-52"))

    # -------------------------------------------------------------------------
    # CHART 30: DCF Exit EV/EBITDA 5x5 Sensitivity Heatmap
    # -------------------------------------------------------------------------
    m_vals = [ws_dcf.cell(65, c).value for c in range(2, 7)]
    mat_ex = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(66, 71)], dtype=float)
    df_ex = pd.DataFrame(mat_ex, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{m:.1f}x" for m in m_vals])

    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(df_ex, annot=True, fmt=".2f", cmap="RdYlGn", center=140.98,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10.0, "weight": "bold"}, ax=ax)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
    ax.set_xlabel("Terminal Exit EV / FY31E GAAP EBITDA Multiple")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)")
    ax.set_title("Figure 21 - DCF Exit Multiple 5×5 Sensitivity Heatmap ($/share; Center = $174.04)")
    plt.yticks(rotation=0)
    p = finish_chart(fig, OUT_DIR / "chart_30_dcf_exit_multiple_heatmap.png",
                     "DCF tab live SUMPRODUCT exit-multiple sensitivity matrix (EOY discounting); centered on 6.73% WACC & 11.0x Exit.")
    chart_log.append((p.name, "Valuation / DCF", "DCF Exit Multiple 5x5 Sensitivity Heatmap", "DCF tab rows 65-70"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE): Institutional Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "DCF — Perpetuity Growth\n(50% Wt | WACC ±50bps, g ±25bps)",
        "DCF — Exit EV/EBITDA\n(25% Wt | 10.0x–12.0x Exit)",
        "Global Alcohol Comps (Blended)\n(25% Wt | 25th–75th Pctile)",
        "Comps — EV / FY27E EBITDA Only\n(Cross-Check | 10.6x–12.8x)",
        "Bear / Base / Bull Scenarios\n(Case 1 / Case 2 / Case 3)",
        "52-Week Trading Range\n(Market Reference)",
    ]
    lows = [ws_v["B16"].value, ws_v["B17"].value, ws_v["B18"].value, ws_v["B19"].value, ws_v["E26"].value, ws_v["B20"].value]
    bases = [ws_v["C16"].value, ws_v["C17"].value, ws_v["C18"].value, ws_v["C19"].value, ws_v["E27"].value, ws_v["C20"].value]
    highs = [ws_v["D16"].value, ws_v["D17"].value, ws_v["D18"].value, ws_v["D19"].value, ws_v["E28"].value, ws_v["D20"].value]

    curr_px = ws_v["B6"].value
    tgt_px = ws_v["B8"].value

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    yf_pos = np.arange(len(methods))[::-1]
    fcols = [NAVY, BLUE, GREEN, LIGHT_BLUE, ORANGE, GREY]
    for i, (yp, lo, bs, hi, col) in enumerate(zip(yf_pos, lows, bases, highs, fcols)):
        ax.barh(yp, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor="white")
        ax.scatter([bs], [yp], color="white", edgecolors="black", s=55, zorder=4)
        ax.text(lo - 2.5, yp, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 2.5, yp, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)

    ax.axvline(curr_px, color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): ${curr_px:.2f}")
    ax.axvline(tgt_px, color="black", ls="-", lw=2.0, label=f"12M Blended Price Target: ${tgt_px:.2f} (+33.4%)")
    ax.set_xlim(90, 278)
    ax.set_ylim(-0.6, 5.85)
    ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per Diluted Share ($)")
    ax.set_title("Figure 22 - Constellation Brands (STZ) Valuation Football Field ($/share)", pad=28)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    p = finish_chart(fig, OUT_DIR / "chart_32_valuation_football_field.png",
                     "Valuation Summary tab (STZ_Financial_Model_2026-11-30.xlsx); Yahoo Finance close 2026-11-27.")
    chart_log.append((p.name, "Valuation Summary (CORE)", "Valuation Football Field", "Valuation Summary tab"))

    # Write chart_index.txt & verify every PNG via PIL
    idx_lines = [
        "CONSTELLATION BRANDS, INC. (NYSE: STZ) — CHART INDEX (TASK 4)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 92,
        f"Total Generated Charts: {len(chart_log)}",
        "",
    ]
    for fig_num, (fname, sec, desc, src) in enumerate(chart_log, 1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        kb = fpath.stat().st_size / 1024.0
        idx_lines.append(f"Figure {fig_num:02d} | {fname} | {sec} | {desc} | Source: {src} | {w_px}x{h_px}px ({kb:.1f} KB)")

    idx_lines.extend([
        "",
        "=" * 92,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- SaaS / Customer Cohort Retention & CAC/LTV Charts (chart_19/20): Not applicable; STZ operates a 3-tier CPG wholesale beverage alcohol model without subscription cohorts.",
        "- R&D Intensity Chart (chart_23): Not disclosed as a separate GAAP P&L line in STZ's Form 10-K.",
        "- Precedent M&A Transactions Chart: Omitted as primary valuation methodology (0% weight; change-of-control M&A unlikely).",
        "- Sell-Side Street Target Distribution (chart_35): Omitted due to lack of paid FactSet/Bloomberg consensus distribution feed.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(chart_log)} charts @ 300 DPI and wrote chart_index.txt cleanly.")


if __name__ == "__main__":
    main()
