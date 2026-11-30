#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for The TJX Companies, Inc. (NYSE: TJX).
Reads all financial & valuation metrics live from the LibreOffice-recalculated
research/companies/TJX/models/TJX_Financial_Model_2026-11-28.xlsx (data_only=True)
and market price histories from research/companies/TJX/data/.
"""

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
MODEL_PATH = REPO_ROOT / "research/companies/TJX/models/TJX_Financial_Model_2026-11-28.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/TJX/data"
OUT_DIR = REPO_ROOT / "research/companies/TJX/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
MED_BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2F8F9D"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
GOLD = "#BF9000"


def save_fig(fig, filename: str, source: str):
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def load_model():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    return wb


def get_row_vals(ws, row, cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]


def main():
    wb = load_model()
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    scen = wb["Scenarios"]
    wacc_ws = wb["WACC"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    # Annual columns (excluding LTM col 8): FY22A..FY26A (cols 3..7) and FY27E..FY32E (cols 9..14)
    ann_cols = [3, 4, 5, 6, 7, 9, 10, 11, 12, 13, 14]
    ann_labels = ["FY22A", "FY23A", "FY24A*", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "FY32E"]
    last_actual_idx = 4  # FY26A

    curr_px = float(dcf["C7"].value)
    target_px = float(vs["C15"].value)
    wacc_val = float(wacc_ws["C30"].value)
    tg_val = float(dcf["F24"].value)

    index_entries = []

    # ------------------------------------------------------------------
    # CHART 01: Stock Price Performance (2Y Indexed vs S&P 500 & ROST + TJX Price Panel)
    # ------------------------------------------------------------------
    tjx_df = pd.read_csv(DATA_DIR / "tjx_5y_prices.csv", parse_dates=["Date"]).set_index("Date")
    sp_df = pd.read_csv(DATA_DIR / "sp500_5y_prices.csv", parse_dates=["Date"]).set_index("Date")
    rost_df = pd.read_csv(DATA_DIR / "rost_5y_prices.csv", parse_dates=["Date"]).set_index("Date")
    # Make tz-naive for clean alignment
    for df in (tjx_df, sp_df, rost_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    # Last 2 years
    cutoff = tjx_df.index.max() - pd.Timedelta(days=730)
    t2 = tjx_df.loc[tjx_df.index >= cutoff, "Close"]
    s2 = sp_df.loc[sp_df.index >= cutoff, "Close"].reindex(t2.index, method="ffill")
    r2 = rost_df.loc[rost_df.index >= cutoff, "Close"].reindex(t2.index, method="ffill")

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.8), gridspec_kw={"height_ratios": [1.3, 1.0]}, sharex=True)
    ax1.plot(t2.index, t2.values, color=NAVY, linewidth=2.0, label=f"TJX Close (${curr_px:.2f} on Nov 27, 2026)")
    ax1.axhline(target_px, color=GREEN, linestyle="--", linewidth=1.3, label=f"12M Price Target (${target_px:.2f})")
    ax1.axhline(170.00, color=GREY, linestyle=":", linewidth=1.0, label="52W High ($170.00)")
    ax1.axhline(122.78, color=RED, linestyle=":", linewidth=1.0, label="52W Low ($122.78)")
    ax1.set_ylabel("TJX Share Price ($)", fontsize=10, fontweight="bold")
    ax1.set_title("Figure 1 - TJX Stock Price Performance & Relative Return vs. S&P 500 and Ross Stores (2Y)", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5, ncol=2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(t2.index, (t2 / t2.iloc[0]) * 100, color=NAVY, linewidth=1.8, label=f"TJX ({(t2.iloc[-1]/t2.iloc[0]-1)*100:+.1f}%)")
    ax2.plot(s2.index, (s2 / s2.iloc[0]) * 100, color=GREY, linewidth=1.5, linestyle="--", label=f"S&P 500 ({(s2.iloc[-1]/s2.iloc[0]-1)*100:+.1f}%)")
    ax2.plot(r2.index, (r2 / r2.iloc[0]) * 100, color=ORANGE, linewidth=1.5, alpha=0.85, label=f"Ross Stores ({(r2.iloc[-1]/r2.iloc[0]-1)*100:+.1f}%)")
    ax2.set_ylabel("Indexed (Start = 100)", fontsize=10, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5, ncol=3)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily adjusted closing prices through Nov 27, 2026; internal draft estimates.")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 — Stock Price Performance (2Y vs. S&P 500 & ROST)", "Yahoo Finance (Nov 27, 2026)"))

    # ------------------------------------------------------------------
    # CHART 02: Consolidated Net Sales & YoY Growth (FY22A-FY32E)
    # ------------------------------------------------------------------
    revs = np.array(get_row_vals(inc, 6, ann_cols)) / 1000.0
    rev_g = [np.nan] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    x = np.arange(len(ann_labels))
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    colors_bar = [NAVY if i <= last_actual_idx else LIGHT_BLUE for i in range(len(ann_labels))]
    bars = ax1.bar(x, revs, width=0.6, color=colors_bar, alpha=0.92, label="Net Sales ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.1, f"${revs[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax1.axvline(last_actual_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax1.text(last_actual_idx + 0.65, max(revs) * 1.07, "Forecast [ASSUMPTION] ->", fontsize=8.5, color=DARK_GREY, style="italic")
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_ylabel("Consolidated Net Sales ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth (%)")
    ax2.set_ylabel("YoY Net Sales Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 14)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 2 - TJX Consolidated Net Sales ($B) & YoY Growth Trajectory (FY22A-FY32E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    save_fig(fig, "chart_02_revenue_and_growth.png", "TJX FY24-FY26 Form 10-K, Q3 FY27 Earnings Release (Nov 18, 2026), internal draft model (*FY24 = 53 weeks).")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Analysis — Consolidated Net Sales & YoY Growth", "FY22-FY26 10-Ks & Model"))

    # ------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Segment Stacked Area
    # ------------------------------------------------------------------
    seg_names = ["Marmaxx (U.S.)", "HomeGoods (U.S.)", "TJX International", "TJX Canada"]
    seg_rows_map = [6, 7, 9, 8]
    seg_series = [np.array(get_row_vals(rm, r, ann_cols)) / 1000.0 for r in seg_rows_map]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *seg_series, labels=seg_names, colors=[NAVY, MED_BLUE, TEAL, ORANGE], alpha=0.88)
    ax.axvline(last_actual_idx, color=DARK_GREY, linestyle="--", linewidth=1.2)
    ax.text(last_actual_idx + 0.15, sum(s[-1] for s in seg_series) * 0.96, "Projected (FY27E-FY32E) ->", fontsize=9, color=DARK_GREY, style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Net Sales ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 - TJX Net Sales by Reportable Segment (FY22A-FY32E, Stacked Area)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "TJX FY24-FY26 Form 10-K Note G, Q3 FY27 Release, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "CORE PRIORITY — Revenue by Segment (Stacked Area)", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography Stacked Bar
    # ------------------------------------------------------------------
    geo_names = ["United States (Marmaxx + HomeGoods)", "Europe & Australia (TJX International)", "Canada (TJX Canada)"]
    geo_rows_map = [25, 27, 26]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    bottom = np.zeros(len(ann_labels))
    geo_colors = [NAVY, TEAL, ORANGE]
    for name, r, colr in zip(geo_names, geo_rows_map, geo_colors):
        vals = np.array(get_row_vals(rm, r, ann_cols)) / 1000.0
        ax.bar(x, vals, width=0.62, bottom=bottom, label=name, color=colr, alpha=0.9)
        bottom += vals
    for i, tot in enumerate(bottom):
        us_pct = (rm.cell(25, ann_cols[i]).value / rm.cell(28, ann_cols[i]).value) * 100
        ax.text(x[i], tot + 1.0, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK_GREY)
        ax.text(x[i], (rm.cell(25, ann_cols[i]).value / 1000.0) * 0.5, f"{us_pct:.0f}%", ha="center", va="center", fontsize=8.0, color="white", fontweight="bold")
    ax.axvline(last_actual_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_ylim(0, max(bottom) * 1.15)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Net Sales ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 4 - TJX Net Sales by Geographic Region (FY22A-FY32E, Stacked Bar)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "TJX FY24-FY26 Form 10-K Note G, Q3 FY27 Release, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "CORE PRIORITY — Revenue by Geography (Stacked Bar)", "Revenue Model Tab"))

    # ------------------------------------------------------------------
    # CHART 05: Global Store Count Runway vs 7,500 Store Target
    # ------------------------------------------------------------------
    stores = get_row_vals(rm, 35, ann_cols)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    cols_st = [NAVY if i <= last_actual_idx else MED_BLUE for i in range(len(ann_labels))]
    bars = ax.bar(x, stores, width=0.58, color=cols_st, alpha=0.92, label="Ending Store Count")
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 90, f"{int(stores[i]):,}", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax.axhline(7500, color=GREEN, linestyle="--", linewidth=1.8, label="Raised Long-Term Store Target (7,500 — Q3 FY27 Call)")
    ax.axhline(7000, color=GREY, linestyle=":", linewidth=1.3, label="Prior Long-Term Store Target (7,000 — FY26 10-K)")
    ax.set_ylim(0, 8400)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Global Store Count", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 5 - TJX Global Store Expansion Runway vs. 7,500 Long-Term Target", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_store_footprint_runway.png", "TJX FY22-FY26 10-K Item 1, Q3 FY27 Earnings Release & Call (Nov 18, 2026), internal draft model [ASSUMPTION].")
    index_entries.append(("chart_05_store_footprint_runway.png", "Company & Market — Global Store Expansion Runway (7,500 Target)", "10-K & Revenue Model Tab"))

    # ------------------------------------------------------------------
    # CHART 06: Q3 FY27 vs Q3 FY26 Comparable Sales by Division
    # ------------------------------------------------------------------
    divs = ["Marmaxx\n(U.S.)", "HomeGoods\n(U.S.)", "TJX Canada", "TJX Int'l\n(EU & Aus)", "Consolidated\nTJX"]
    q3_26 = [6.0, 5.0, 8.0, 3.0, 5.0]
    q3_27 = [2.0, 5.0, 6.0, 8.0, 4.0]
    xd = np.arange(len(divs))
    w = 0.35
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    b1 = ax.bar(xd - w / 2, q3_26, w, label="Q3 FY2026 Comp Sales (%)", color=LIGHT_BLUE)
    b2 = ax.bar(xd + w / 2, q3_27, w, label="Q3 FY2027 Comp Sales (%)", color=NAVY)
    for bars_g in (b1, b2):
        for b in bars_g:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.15, f"+{b.get_height():.0f}%", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 10)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(xd)
    ax.set_xticklabels(divs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Comparable Store Sales Growth (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 6 - Comparable Store Sales by Division: Q3 FY2027 vs. Q3 FY2026", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_06_q3fy27_division_comps.png", "TJX Q3 FY2027 Earnings Press Release (filed Form 8-K Nov 18, 2026).")
    index_entries.append(("chart_06_q3fy27_division_comps.png", "Operating Momentum — Q3 FY27 vs Q3 FY26 Division Comps", "Q3 FY27 Release (Nov 18, 2026)"))

    # ------------------------------------------------------------------
    # CHART 07: Segment Profit Margins (FY25, FY26, 9M FY27 Adjusted)
    # ------------------------------------------------------------------
    seg_lbls = ["Marmaxx\n(U.S.)", "HomeGoods\n(U.S.)", "TJX Canada", "TJX Int'l\n(EU & Aus)"]
    fy25_sm = [4895 / 34604 * 100, 1021 / 9386 * 100, 703 / 5189 * 100, 422 / 7181 * 100]
    fy26_sm = [5528 / 36585 * 100, 1246 / 10172 * 100, 757 / 5629 * 100, 558 / 7986 * 100]
    m9_27_adj = [14.2, 13.2, 14.9, 7.4]  # Per Q3 FY27 Earnings Release Adjusted Segment Profit Margin table
    xs = np.arange(len(seg_lbls))
    w3 = 0.25
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    for off, vals, lbl, colr in [(-w3, fy25_sm, "FY2025A", LIGHT_BLUE), (0, fy26_sm, "FY2026A", NAVY), (w3, m9_27_adj, "9M FY2027A (Adj. Ex-Tariff)", GREEN)]:
        bs_g = ax.bar(xs + off, vals, w3, label=lbl, color=colr)
        for b in bs_g:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.25, f"{b.get_height():.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
    ax.set_ylim(0, 18.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(xs)
    ax.set_xticklabels(seg_lbls, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Segment Profit Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 7 - Segment Profit Margin Comparison (FY25A, FY26A & 9M FY27A Adjusted)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_07_segment_profit_margins.png", "TJX FY2026 Form 10-K Note G (filed Mar 31, 2026) & Q3 FY2027 Earnings Release (Nov 18, 2026).")
    index_entries.append(("chart_07_segment_profit_margins.png", "Profitability — Segment Profit Margins by Division", "FY26 10-K & Q3 FY27 Release"))

    # ------------------------------------------------------------------
    # CHART 08: Merchandise Category Mix Evolution (FY24A-FY26A)
    # ------------------------------------------------------------------
    yrs_cat = ["FY2024A", "FY2025A", "FY2026A"]
    cloth = np.array([47, 44, 44])
    home = np.array([35, 35, 36])
    acc = np.array([18, 21, 20])
    xc = np.arange(3)
    fig, ax = plt.subplots(figsize=(8.0, 4.6))
    ax.bar(xc, cloth, 0.5, label="Clothing (incl. Footwear)", color=NAVY)
    ax.bar(xc, home, 0.5, bottom=cloth, label="Home Fashions", color=TEAL)
    ax.bar(xc, acc, 0.5, bottom=cloth + home, label="Accessories (incl. Jewelry & Beauty)", color=ORANGE)
    for i in range(3):
        ax.text(i, cloth[i] / 2, f"{cloth[i]}%", ha="center", va="center", color="white", fontweight="bold", fontsize=10)
        ax.text(i, cloth[i] + home[i] / 2, f"{home[i]}%", ha="center", va="center", color="white", fontweight="bold", fontsize=10)
        ax.text(i, cloth[i] + home[i] + acc[i] / 2, f"{acc[i]}%", ha="center", va="center", color="white", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 112)
    ax.set_xticks(xc)
    ax.set_xticklabels(yrs_cat, fontsize=10, fontweight="bold")
    ax.set_ylabel("Share of Consolidated Net Sales (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 8 - Consolidated Net Sales Mix by Major Merchandise Category (FY24A-FY26A)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.02), ncol=3, frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_08_product_category_mix.png", "TJX FY2026 Form 10-K Note G, Segment Information (filed Mar 31, 2026).")
    index_entries.append(("chart_08_product_category_mix.png", "Products & Merchandising — Merchandise Category Mix", "FY26 10-K Note G"))

    # ------------------------------------------------------------------
    # CHART 10: Gross Margin, SG&A %, and EBIT Margin (FY22A-FY32E)
    # ------------------------------------------------------------------
    gm = [v * 100 for v in get_row_vals(inc, 10, ann_cols)]
    sga = [v * 100 for v in get_row_vals(inc, 12, ann_cols)]
    ebitm = [v * 100 for v in get_row_vals(inc, 16, ann_cols)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.plot(x, gm, color=NAVY, marker="o", linewidth=2.2, label="Gross Profit Margin (%)")
    ax.plot(x, sga, color=ORANGE, marker="s", linewidth=2.0, linestyle="--", label="SG&A (% of Sales)")
    ax.plot(x, ebitm, color=GREEN, marker="^", linewidth=2.2, label="GAAP Operating Margin / EBIT (%)")
    for idx_pt in [0, 4, 5, 10]:
        ax.annotate(f"{gm[idx_pt]:.1f}%", (x[idx_pt], gm[idx_pt]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.annotate(f"{ebitm[idx_pt]:.1f}%", (x[idx_pt], ebitm[idx_pt]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax.axvline(last_actual_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_ylim(5, 36)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Percentage of Net Sales (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 9 - Margin Architecture: Gross Margin, SG&A Ratio & EBIT Margin (FY22A-FY32E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="center left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_gross_and_ebit_margins.png", "TJX FY24-FY26 Form 10-K, Q3 FY27 Release, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_10_gross_and_ebit_margins.png", "Profitability — Gross Margin, SG&A % & EBIT Margin", "Income Statement Tab"))

    # ------------------------------------------------------------------
    # CHART 11: GAAP EBITDA ($B) & EBITDA Margin (%)
    # ------------------------------------------------------------------
    ebitda = np.array(get_row_vals(inc, 17, ann_cols)) / 1000.0
    ebitda_m = [v * 100 for v in get_row_vals(inc, 18, ann_cols)]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    bars = ax1.bar(x, ebitda, width=0.58, color=[NAVY if i <= last_actual_idx else TEAL for i in range(len(ann_labels))], alpha=0.9, label="GAAP EBITDA ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.2, f"${ebitda[i]:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax1.axvline(last_actual_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax1.set_ylim(0, max(ebitda) * 1.22)
    ax1.set_ylabel("GAAP EBITDA ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=ORANGE, marker="o", linewidth=2.2, label="EBITDA Margin (%)")
    ax2.set_ylim(8, 19)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("EBITDA Margin (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 10 - GAAP EBITDA ($B) & Margin Expansion (FY22A-FY32E, SBC Expensed)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    save_fig(fig, "chart_11_ebitda_and_margin.png", "TJX FY24-FY26 Form 10-K, Q3 FY27 Release, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_11_ebitda_and_margin.png", "Profitability — GAAP EBITDA & Margin Progression", "Income Statement Tab"))

    # ------------------------------------------------------------------
    # CHART 12: Free Cash Flow vs Shareholder Capital Returns (Buybacks + Dividends)
    # ------------------------------------------------------------------
    fcf = np.array(get_row_vals(cf, 22, ann_cols)) / 1000.0
    buyb = np.abs(np.array(get_row_vals(cf, 26, ann_cols))) / 1000.0
    divs_p = np.abs(np.array(get_row_vals(cf, 27, ann_cols))) / 1000.0
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    w_cf = 0.36
    ax.bar(x - w_cf / 2, fcf, w_cf, label="Levered Free Cash Flow ($B)", color=NAVY)
    ax.bar(x + w_cf / 2, buyb, w_cf, label="Share Repurchases ($B)", color=MED_BLUE)
    ax.bar(x + w_cf / 2, divs_p, w_cf, bottom=buyb, label="Cash Dividends Paid ($B)", color=GREEN)
    ax.axvline(last_actual_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 11 - Levered Free Cash Flow vs. Shareholder Capital Returns (FY22A-FY32E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_12_fcf_and_capital_returns.png", "TJX FY24-FY26 Form 10-K, Q3 FY27 Release, internal draft model [ASSUMPTION].")
    index_entries.append(("chart_12_fcf_and_capital_returns.png", "Cash Flow — FCF vs. Share Repurchases & Dividends", "Cash Flow Statement Tab"))

    # ------------------------------------------------------------------
    # CHART 13: Diluted EPS (GAAP & Adjusted) & Dividends Per Share
    # ------------------------------------------------------------------
    eps_g = get_row_vals(inc, 27, ann_cols)
    eps_a = get_row_vals(inc, 35, ann_cols)
    dps = get_row_vals(inc, 29, ann_cols)
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    bars = ax1.bar(x, eps_g, width=0.55, color=[NAVY if i <= last_actual_idx else LIGHT_BLUE for i in range(len(ann_labels))], alpha=0.9, label="GAAP Diluted EPS ($)")
    ax1.plot(x, eps_a, color=ORANGE, marker="D", linewidth=1.8, markersize=5, linestyle="--", label="Adjusted Diluted EPS (Ex-Tariff/One-Offs)")
    for i, v in enumerate(eps_g):
        ax1.text(x[i], v + 0.18, f"${v:.2f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax1.axvline(last_actual_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax1.set_ylim(0, max(eps_g) * 1.2)
    ax1.set_ylabel("Diluted EPS ($)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax2 = ax1.twinx()
    ax2.plot(x, dps, color=GREEN, marker="o", linewidth=2.0, label="Cash Dividends Per Share ($)")
    ax2.set_ylim(0, 4.0)
    ax2.set_ylabel("Annual Dividend Per Share ($)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 12 - Diluted EPS Compounding & Dividend Growth (FY22A-FY32E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    save_fig(fig, "chart_13_diluted_eps_and_dps.png", "TJX FY24-FY26 Form 10-K, Q3 FY27 Release (FY27E GAAP includes $0.16 tariff refund), internal draft model.")
    index_entries.append(("chart_13_diluted_eps_and_dps.png", "Per-Share Economics — GAAP/Adj Diluted EPS & DPS", "Income Statement Tab"))

    # ------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & Terminal EBIT Margin
    # ------------------------------------------------------------------
    # Compute exact Bear/Base/Bull revenue trajectories from Scenarios tab drivers!
    fy26_segs = [36585.0, 10172.0, 5629.0, 7986.0]
    proj_lbls = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "FY32E"]
    scen_revs = {}
    for label, start_r in [("Bear Case", 8), ("Base Case", 22), ("Bull Case", 36)]:
        cur = list(fy26_segs)
        totals = [sum(cur) / 1000.0]
        for j in range(6):
            for s_i in range(4):
                g_rate = float(scen.cell(start_r + s_i, 3 + j).value)
                cur[s_i] *= (1.0 + g_rate)
            totals.append(sum(cur) / 1000.0)
        scen_revs[label] = totals

    xp = np.arange(len(proj_lbls))
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.plot(xp, scen_revs["Bull Case"], color=GREEN, marker="^", linewidth=2.3, label=f"Bull Case (FY32E: ${scen_revs['Bull Case'][-1]:.1f}B | 14.5% EBIT)")
    ax.plot(xp, scen_revs["Base Case"], color=NAVY, marker="o", linewidth=2.5, label=f"Base Case (FY32E: ${scen_revs['Base Case'][-1]:.1f}B | 13.2% EBIT)")
    ax.plot(xp, scen_revs["Bear Case"], color=RED, marker="v", linewidth=2.2, linestyle="--", label=f"Bear Case (FY32E: ${scen_revs['Bear Case'][-1]:.1f}B | 10.6% EBIT)")
    ax.fill_between(xp, scen_revs["Bear Case"], scen_revs["Bull Case"], color=LIGHT_BLUE, alpha=0.14)
    for lbl, colr in [("Bull Case", GREEN), ("Base Case", NAVY), ("Bear Case", RED)]:
        ax.annotate(f"${scen_revs[lbl][-1]:.1f}B", (xp[-1], scen_revs[lbl][-1]), textcoords="offset points", xytext=(8, 0), va="center", fontsize=9, fontweight="bold", color=colr)
    ax.set_xlim(-0.2, 6.65)
    ax.set_xticks(xp)
    ax.set_xticklabels(proj_lbls, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Consolidated Net Sales ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 13 - Bear / Base / Bull Scenario Net Sales Trajectories (FY26A-FY32E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_14_scenario_revenue_ebit.png", "TJX Financial Model Scenarios tab (Bear/Base/Bull [ASSUMPTION]).")
    index_entries.append(("chart_14_scenario_revenue_ebit.png", "Scenario Analysis — Bear/Base/Bull Revenue Trajectories", "Scenarios Tab"))

    # ------------------------------------------------------------------
    # CHART 25: Balance Sheet Fortress — Cash vs Funded Gross Debt (Ex-Leases)
    # ------------------------------------------------------------------
    cash_s = np.array(get_row_vals(bs, 7, ann_cols)) / 1000.0
    debt_s = np.array(get_row_vals(bs, 41, ann_cols)) / 1000.0
    net_cash_s = cash_s - debt_s
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    w_bs = 0.36
    ax.bar(x - w_bs / 2, cash_s, w_bs, label="Cash & Cash Equivalents ($B)", color=GREEN)
    ax.bar(x + w_bs / 2, debt_s, w_bs, label="Total Funded Gross Debt Ex-Leases ($B)", color=RED, alpha=0.82)
    ax.plot(x, net_cash_s, color=NAVY, marker="o", linewidth=2.2, label="Net Cash Position ($B)")
    ax.axvline(last_actual_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 14 - Fortress Balance Sheet: Cash vs. Funded Debt & Net Cash (Ex-ASC 842 Leases)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_25_working_capital_and_balance_sheet.png", "TJX FY22-FY26 10-K, Q3 FY27 Release ($1.0B notes paid Sept 2026), internal draft model.")
    index_entries.append(("chart_25_working_capital_and_balance_sheet.png", "Balance Sheet — Cash vs. Funded Debt & Net Cash", "Balance Sheet Tab"))

    # ------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
    # ------------------------------------------------------------------
    wacc_ax = [float(dcf.cell(72 + i, 2).value) * 100 for i in range(5)]
    tg_ax = [float(dcf.cell(71, 3 + j).value) * 100 for j in range(5)]
    mat = np.array([[float(dcf.cell(72 + i, 3 + j).value) for j in range(5)] for i in range(5)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in tg_ax])
    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
        annot_kws={"size": 10, "weight": "bold"}, ax=ax
    )
    # Highlight center cell (Base WACC 8.50% x Base g 2.75%) with navy box
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title(f"Figure 15 - Perpetuity DCF 5x5 Sensitivity Heatmap ($/Sh | Base = ${mat[2,2]:.2f}, Current = ${curr_px:.2f})", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "TJX Financial Model DCF Tab (live SUMPRODUCT 5x5 sensitivity grid, mid-year UFCF & perpetuity TV).")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "CORE PRIORITY — DCF 5x5 Sensitivity Heatmap (WACC x g)", "DCF Tab"))

    # ------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge (Perpetuity & Exit Mult)
    # ------------------------------------------------------------------
    pv_ufcf = float(dcf["C44"].value) / 1000.0
    pv_tv_p = float(dcf["C47"].value) / 1000.0
    ev_p = float(dcf["C48"].value) / 1000.0
    debt_b = -float(dcf["C15"].value) / 1000.0
    cash_b = float(dcf["C18"].value) / 1000.0
    eqinv_b = float(dcf["C19"].value) / 1000.0
    eq_p = float(dcf["C54"].value) / 1000.0

    steps = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Implied\nEV", "Less:\nFunded Debt", "Plus:\nCash", "Plus: Equity\nInvestments", "Implied\nEquity Value"]
    vals_w = [pv_ufcf, pv_tv_p, ev_p, debt_b, cash_b, eqinv_b, eq_p]
    bottoms = [0, pv_ufcf, 0, ev_p + debt_b, ev_p + debt_b, ev_p + debt_b + cash_b, 0]
    heights = [pv_ufcf, pv_tv_p, ev_p, abs(debt_b), cash_b, eqinv_b, eq_p]
    cols_w = [MED_BLUE, LIGHT_BLUE, NAVY, RED, GREEN, TEAL, NAVY]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    xw = np.arange(len(steps))
    for i in range(len(steps)):
        ax.bar(xw[i], heights[i], bottom=bottoms[i], width=0.58, color=cols_w[i], alpha=0.92, edgecolor="white")
        top_y = bottoms[i] + heights[i]
        sign_s = "-" if vals_w[i] < 0 else ""
        ax.text(xw[i], top_y + 2.2, f"{sign_s}${abs(vals_w[i]):.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.set_ylim(0, max(ev_p, eq_p) * 1.18)
    ax.set_xticks(xw)
    ax.set_xticklabels(steps, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
    ax.set_title(f"Figure 16 - Perpetuity DCF Enterprise-to-Equity Value Bridge (${dcf['C55'].value:.2f}/sh)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge.png", "TJX Financial Model DCF Tab (Q3 FY27 Balance Sheet bridge ex-ASC 842 leases; FY26 10-K MOS & BFL carrying values).")
    index_entries.append(("chart_29_dcf_value_bridge.png", "Valuation — DCF Enterprise-to-Equity Value Bridge", "DCF Tab"))

    # ------------------------------------------------------------------
    # CHART 30: Comparable Companies Scatter (EBITDA Margin vs NTM EV/EBITDA)
    # ------------------------------------------------------------------
    p_rows = list(range(5, 12)) + [20]
    tks = [cc.cell(r, 2).value for r in p_rows]
    em_p = [float(cc.cell(r, 13).value) * 100 for r in p_rows]
    mult_p = [float(cc.cell(r, 15).value) for r in p_rows]
    mcap_p = [float(cc.cell(r, 5).value) / 1000.0 for r in p_rows]
    fig, ax = plt.subplots(figsize=(8.8, 5.1))
    for i, tk in enumerate(tks):
        is_tjx = (tk == "TJX")
        sz = max(70, min(550, mcap_p[i] * 1.2))
        colr = RED if is_tjx else (NAVY if tk in ("ROST", "BURL", "FIVE") else GREY)
        ax.scatter(em_p[i], mult_p[i], s=sz, color=colr, alpha=0.82, edgecolors="black", linewidth=1.2 if is_tjx else 0.7)
        off_y = 9 if tk not in ("FIVE",) else -14
        ax.annotate(f"{tk} ({mult_p[i]:.1f}x)", (em_p[i], mult_p[i]), textcoords="offset points", xytext=(7, off_y), fontsize=9, fontweight="bold" if is_tjx else "normal", color=colr)
    med_mult = float(cc["O15"].value)
    ax.axhline(med_mult, color=GREY, linestyle="--", linewidth=1.1, label=f"All-Peer Median NTM EV/EBITDA ({med_mult:.1f}x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("NTM EV / EBITDA (Ex-Lease Funded Debt Basis, x)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 17 - Comparable Retail Peers: EBITDA Margin vs. NTM EV/EBITDA (Bubble Size = Market Cap)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_30_comps_scatter_ebitda_multiple.png", "Comparable Companies Tab; Yahoo Finance (Nov 27, 2026) & SEC EDGAR ex-ASC 842 funded debt.")
    index_entries.append(("chart_30_comps_scatter_ebitda_multiple.png", "Relative Valuation — Peer EBITDA Margin vs. NTM EV/EBITDA", "Comparable Companies Tab"))

    # ------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison (NTM EV/EBITDA & NTM P/E)
    # ------------------------------------------------------------------
    pe_p = [float(cc.cell(r, 16).value) for r in p_rows]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.8))
    order1 = np.argsort(mult_p)[::-1]
    tks1 = [tks[i] for i in order1]
    m1 = [mult_p[i] for i in order1]
    c1 = [RED if t == "TJX" else (NAVY if t in ("ROST", "BURL", "FIVE") else LIGHT_BLUE) for t in tks1]
    ax1.barh(np.arange(len(tks1)), m1, color=c1, alpha=0.9)
    ax1.axvline(float(cc["O15"].value), color=DARK_GREY, linestyle="--", linewidth=1.2, label=f"Median: {cc['O15'].value:.1f}x")
    for i, v in enumerate(m1):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(np.arange(len(tks1)))
    ax1.set_yticklabels(tks1, fontweight="bold", fontsize=9)
    ax1.invert_yaxis()
    ax1.set_xlim(0, max(m1) * 1.18)
    ax1.set_title("NTM EV / EBITDA (Ex-Lease Basis)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    order2 = np.argsort(pe_p)[::-1]
    tks2 = [tks[i] for i in order2]
    p2 = [pe_p[i] for i in order2]
    c2 = [RED if t == "TJX" else (NAVY if t in ("ROST", "BURL", "FIVE") else LIGHT_BLUE) for t in tks2]
    ax2.barh(np.arange(len(tks2)), p2, color=c2, alpha=0.9)
    ax2.axvline(float(cc["P15"].value), color=DARK_GREY, linestyle="--", linewidth=1.2, label=f"Median: {cc['P15'].value:.1f}x")
    for i, v in enumerate(p2):
        ax2.text(v + 0.6, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(np.arange(len(tks2)))
    ax2.set_yticklabels(tks2, fontweight="bold", fontsize=9)
    ax2.invert_yaxis()
    ax2.set_xlim(0, max(p2) * 1.18)
    ax2.set_title("NTM P / E Multiple", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 18 - Comparable Companies Valuation Multiples: TJX vs. Retail Peers", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Comparable Companies Tab; Yahoo Finance (Nov 27, 2026) & SEC EDGAR filings.")
    index_entries.append(("chart_31_peer_multiples_comparison.png", "Relative Valuation — Peer NTM EV/EBITDA & NTM P/E Multiples", "Comparable Companies Tab"))

    # ------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # ------------------------------------------------------------------
    ff_labels = [
        "DCF — Perpetuity Growth\n(WACC ±50bp, g ±50bp | 25% Wt)",
        "DCF — Exit EV/EBITDA\n(15x-17x FY32E | 25% Wt)",
        "Trading Comps — NTM EV/EBITDA\n(Peer Med to 75th Pct | 25% Wt)",
        "Trading Comps — NTM P/E\n(Peer Med to High Blend | 25% Wt)",
        "52-Week Trading Range\n(Market Reference | 0% Wt)",
    ]
    ff_lows = [float(vs.cell(r, 2).value) for r in range(6, 11)]
    ff_bases = [float(vs.cell(r, 3).value) for r in range(6, 11)]
    ff_highs = [float(vs.cell(r, 4).value) for r in range(6, 11)]
    ff_colors = [NAVY, MED_BLUE, TEAL, GREEN, GREY]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y_pos = np.arange(len(ff_labels))
    for i in range(len(ff_labels)):
        ax.barh(y_pos[i], ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_colors[i], alpha=0.84)
        ax.plot(ff_bases[i], y_pos[i], "o", color="white", markeredgecolor="black", markersize=7, zorder=5)
        ax.text(ff_lows[i] - 1.5, y_pos[i], f"${ff_lows[i]:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(ff_highs[i] + 1.5, y_pos[i], f"${ff_highs[i]:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f} (Nov 27, 2026)")
    ax.axvline(target_px, color="#000000", linestyle="-", linewidth=2.0, label=f"12M Blended Target: ${target_px:.2f} ({vs['C19'].value})")
    ax.set_xlim(min(ff_lows) - 18, max(ff_highs) + 18)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_labels, fontsize=9.0, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlabel("Implied Equity Value Per Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 - Valuation Football Field & 12-Month Target Price Reconciliation", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    save_fig(fig, "chart_32_valuation_football_field.png", "TJX Financial Model Valuation Summary Tab (50% DCF / 50% Comps blend; white dots = methodology Base cases).")
    index_entries.append(("chart_32_valuation_football_field.png", "CORE PRIORITY — Valuation Football Field", "Valuation Summary Tab"))

    # Write chart_index.txt & verify every PNG via Pillow
    lines = [
        "THE TJX COMPANIES, INC. (NYSE: TJX) — CHART INDEX",
        "Date: November 28, 2026 | Resolution: 300 DPI PNG",
        "=" * 80,
        "",
        f"GENERATED CHARTS ({len(index_entries)} total):",
    ]
    for idx, (fname, desc, src) in enumerate(index_entries, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        lines.append(f"{idx:02d}. {fname} | {desc} | Source: {src} | {w_px}x{h_px}px ({kb:.1f} KB)")

    lines.extend([
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (NO FABRICATION):",
        "- Customer cohort retention / LTV-CAC / ARR charts (chart_09, chart_19, chart_20): Omitted — TJX is a physical off-price retailer that does not disclose customer cohorts or subscription unit economics in SEC filings.",
        "- Precedent M&A transactions chart: Omitted — No comparable mega-cap global off-price retail M&A transactions exist; M&A is not an active thesis catalyst (assigned 0% weight per initiating-coverage guidelines).",
        "- Individual country European revenue split (UK vs. Germany vs. Poland vs. Spain): Omitted — FY2026 10-K Note G reports consolidated TJX International (Europe & Australia) without country-level net sales disaggregation.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"Generated and verified {len(index_entries)} PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
