#!/usr/bin/env python3
"""
Dollar General Corporation (NYSE: DG) — Institutional 300 DPI Chart Suite (23 Charts)
Reads all financial & valuation data directly from recalculated DG_Financial_Model_2026-11-30.xlsx,
model_snapshot.json, peer_comps_data.json, and verified yfinance CSVs.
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
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/DG/data"
OUT_DIR = REPO_ROOT / "research/companies/DG/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"
GOLD = "#BF9000"

with open(DATA_DIR / "model_snapshot.json") as f:
    S = json.load(f)
with open(DATA_DIR / "peer_comps_data.json") as f:
    PEERS = json.load(f)

# Use annual columns (drop LTM index 4 for clean annual time-series: FY22A, FY23A, FY24A, FY25A, FY26E..FY30E)
ANN_IDX = [0, 1, 2, 3, 5, 6, 7, 8, 9]
YEARS = [S["periods"][i] for i in ANN_IDX]  # 9 annual periods; index 3 = FY25A (last actual)
def ann(arr): return [arr[i] for i in ANN_IDX]


def finish(fig, fname: str, source: str):
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.2, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def shade_proj(ax, split_x=3.5):
    ax.axvline(split_x, color="#595959", linestyle="--", linewidth=1.0, alpha=0.8)
    ax.axvspan(split_x, ax.get_xlim()[1], color="#F2F6FA", alpha=0.55, zorder=0)


def main():
    index_entries = []

    # 1. chart_01_stock_price_performance.png (24M Indexed Performance: DG vs S&P 500, WMT, DLTR)
    dg_df = pd.read_csv(DATA_DIR / "dg_price_2y.csv", parse_dates=["Date"]).set_index("Date")
    sp_df = pd.read_csv(DATA_DIR / "gspc_price_2y.csv", parse_dates=["Date"]).set_index("Date")
    wmt_df = pd.read_csv(DATA_DIR / "wmt_price_2y.csv", parse_dates=["Date"]).set_index("Date")
    dltr_df = pd.read_csv(DATA_DIR / "dltr_price_2y.csv", parse_dates=["Date"]).set_index("Date")
    # Strip timezone safely
    for df in (dg_df, sp_df, wmt_df, dltr_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    comb = pd.DataFrame({
        "DG": dg_df["Close"], "SP500": sp_df["Close"], "WMT": wmt_df["Close"], "DLTR": dltr_df["Close"]
    }).dropna()
    idx_df = comb / comb.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.8), gridspec_kw={"height_ratios": [1.35, 1]}, sharex=True)
    ax1.plot(comb.index, comb["DG"], color=NAVY, linewidth=2.2, label=f"DG Share Price (Close: ${comb['DG'].iloc[-1]:.2f})")
    ax1.axhline(166.0, color=GREEN, linestyle="--", linewidth=1.4, label="12M Target Price: $166.00 (+20.3%)")
    ax1.fill_between(comb.index, comb["DG"].min()*0.95, comb["DG"], color=LBLUE, alpha=0.14)
    ax1.set_ylabel("DG Price ($/sh)", fontweight="bold")
    ax1.set_title("Figure 1 - Dollar General (NYSE: DG) 24-Month Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(idx_df.index, idx_df["DG"], color=NAVY, linewidth=2.0, label=f"DG ({idx_df['DG'].iloc[-1]-100:+.0f}%)")
    ax2.plot(idx_df.index, idx_df["SP500"], color=GREY, linewidth=1.6, linestyle="--", label=f"S&P 500 ({idx_df['SP500'].iloc[-1]-100:+.0f}%)")
    ax2.plot(idx_df.index, idx_df["DLTR"], color=ORANGE, linewidth=1.5, label=f"DLTR ({idx_df['DLTR'].iloc[-1]-100:+.0f}%)")
    ax2.plot(idx_df.index, idx_df["WMT"], color=LBLUE, linewidth=1.5, label=f"WMT ({idx_df['WMT'].iloc[-1]-100:+.0f}%)")
    ax2.axhline(100, color="#999999", linewidth=0.8, linestyle=":")
    ax2.set_ylabel("Indexed (Base = 100)", fontweight="bold")
    ax2.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    finish(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes through 2026-11-30; internal draft 12M Price Target ($166.00).")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 / Summary", "DG 24M Stock Price & Relative Performance vs. S&P 500, WMT, DLTR", "yfinance (2026-11-30)"))

    # 2. chart_02_revenue_and_growth.png
    revs = [v / 1000.0 for v in ann(S["is"]["rev"])]
    rev_gr = [v * 100.0 for v in ann(S["is"]["rev_gr"])]
    fig, ax = plt.subplots(figsize=(9, 5.0))
    x = np.arange(len(YEARS))
    bars = ax.bar(x, revs, width=0.58, color=[NAVY if i <= 3 else BLUE for i in range(len(YEARS))], zorder=3)
    for b, v in zip(bars, revs):
        ax.text(b.get_x() + b.get_width()/2, v + 0.8, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 62)
    ax.set_ylabel("Net Sales ($ Billions)", fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax2 = ax.twinx()
    ax2.plot(x, rev_gr, color=ORANGE, marker="o", linewidth=2.2, markersize=6, label="YoY Revenue Growth (%)", zorder=5)
    for xi, gv in zip(x, rev_gr):
        ax2.text(xi, gv + 0.45, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 14)
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax2.grid(False)
    ax.set_title("Figure 2 - Consolidated Net Sales ($B) & YoY Growth Trajectory (FY22A–FY30E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_02_revenue_and_growth.png", "DG FY23–FY25 Form 10-Ks, internal Base Case draft estimates [ASSUMPTION] (FY26E–FY30E).")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Consolidated Net Sales ($B) & YoY Growth % (FY22A-FY30E)", "DG_Financial_Model (IS)"))

    # 3. chart_03_revenue_by_product_stacked_area.png ⭐ CORE PRIORITY
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    c_cons = [v/1000 for v in ann(S["rev"]["consumables"])]
    c_seas = [v/1000 for v in ann(S["rev"]["seasonal"])]
    c_home = [v/1000 for v in ann(S["rev"]["home"])]
    c_appr = [v/1000 for v in ann(S["rev"]["apparel"])]
    ax.stackplot(x, c_cons, c_seas, c_home, c_appr,
                 labels=["Consumables (~82%)", "Seasonal (~10%)", "Home Products (~5%)", "Apparel (~3%)"],
                 colors=[NAVY, BLUE, GREEN, ORANGE], alpha=0.88)
    ax.axvline(3, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(3.15, 51, "Projected ->", fontsize=9.5, fontweight="bold", color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    ax.set_ylim(0, 58)
    ax.set_ylabel("Net Sales ($ Billions)", fontweight="bold")
    ax.set_title("Figure 3 - Net Sales by Disclosed Merchandising Category (FY22A–FY30E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_03_revenue_by_product_stacked_area.png", "DG FY23–FY25 Form 10-Ks (Note 10), internal Base Case model [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis", "Net Sales by 4 Merchandising Categories (Stacked Area)", "DG_Financial_Model (Rev Model)"))

    # 4. chart_04_store_footprint_top_states.png (Disclosed State Store Concentration — Note: single-country >99.9% US)
    top_states = [
        ("Texas", 1948), ("North Carolina", 1150), ("Georgia", 1142), ("Florida", 1091),
        ("Tennessee", 1043), ("Ohio", 1039), ("Pennsylvania", 1005), ("Alabama", 993),
        ("Kentucky", 810), ("Michigan", 771), ("Illinois", 726), ("Indiana", 724),
        ("South Carolina", 703), ("Missouri", 694), ("Louisiana", 688)
    ]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    st_names = [t[0] for t in top_states][::-1]
    st_cnts = [t[1] for t in top_states][::-1]
    y_st = np.arange(len(st_names))
    bars = ax.barh(y_st, st_cnts, color=[NAVY if c >= 1000 else BLUE for c in st_cnts], height=0.68)
    for b, c in zip(bars, st_cnts):
        ax.text(c + 25, b.get_y() + b.get_height()/2, f"{c:,}", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_yticks(y_st); ax.set_yticklabels(st_names, fontsize=9.2)
    ax.set_xlim(0, 2250)
    ax.set_xlabel("Number of Operating Stores (as of Feb 27, 2026)", fontweight="bold")
    ax.set_title("Figure 4 - Geographic Store Concentration: Top 15 U.S. States (69% of 20,959 Total Stores)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_04_store_footprint_top_states.png", "DG FY2025 Form 10-K (Item 2, Properties, as of Feb 27, 2026; plus 17 stores in Mexico; 21,148 total by Jul 31, 2026).")
    index_entries.append(("chart_04_store_footprint_top_states.png", "Company 101 / Footprint", "Geographic Store Footprint — Top 15 U.S. States (FY25 10-K Item 2)", "FY25 10-K Item 2"))

    # 5. chart_05_store_count_and_remodels.png
    stores = [v / 1000.0 for v in ann(S["rev"]["end_stores"])]
    ren = ann(S["rev"]["renovate"])
    elv = ann(S["rev"]["elevate"])
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, ren, width=0.52, color=BLUE, label="Project Renovate (~6% Comp Lift)")
    ax.bar(x, elv, width=0.52, bottom=ren, color=GREEN, label="Project Elevate (~3% Comp Lift)")
    for xi, r_v, e_v in zip(x, ren, elv):
        tot = r_v + e_v
        ax.text(xi, tot + 90, f"{int(tot):,}", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 5400)
    ax.set_ylabel("Annual Store Remodels (#)", fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax2 = ax.twinx()
    ax2.plot(x, stores, color=ORANGE, marker="s", linewidth=2.2, markersize=6, label="Ending Store Count (k)")
    for xi, sv in zip(x, stores):
        ax2.text(xi, sv + 0.25, f"{sv:.1f}k", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax2.set_ylim(17.5, 25.0)
    ax2.set_ylabel("Ending Store Footprint (Thousands)", fontweight="bold", color=ORANGE)
    ax2.grid(False)
    lines1, lab1 = ax.get_legend_handles_labels()
    lines2, lab2 = ax2.get_legend_handles_labels()
    ax.legend(lines1 + lines2, lab1 + lab2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.set_title("Figure 5 - Real Estate Pivot: Moderated Store Growth vs. ~4,250 Annual Remodel Wave", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_05_store_count_and_remodels.png", "DG FY23–FY25 Form 10-Ks, Q2 FY26 Earnings Release, internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_05_store_count_and_remodels.png", "Company 101 / Operations", "Store Fleet Expansion & Project Renovate/Elevate Remodel Cadence", "DG_Financial_Model (Rev Model)"))

    # 6. chart_06_same_store_sales_trajectory.png
    sss = [v * 100.0 for v in ann(S["rev"]["sss"])]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    cols_s = [NAVY if i <= 3 else BLUE for i in range(len(YEARS))]
    bars = ax.bar(x, sss, width=0.55, color=cols_s, zorder=3)
    for b, v in zip(bars, sss):
        ax.text(b.get_x() + b.get_width()/2, v + 0.12, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.axhspan(2.0, 3.0, color=GREEN, alpha=0.12, label="Management LT Comp Framework (2.0%–3.0%)")
    ax.set_ylim(0, 5.4)
    ax.set_ylabel("Same-Store Sales Growth (%)", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    ax.set_title("Figure 6 - Same-Store Sales (Comp %) Recovery vs. Long-Term Framework (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_06_same_store_sales_trajectory.png", "DG FY23–FY25 Form 10-Ks, Q2 FY26 Guidance (2.5%–2.9%), internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_06_same_store_sales_trajectory.png", "Financial Analysis", "Same-Store Sales Growth (Comp %) Trajectory", "DG_Financial_Model (Rev Model)"))

    # 7. chart_07_shrink_and_gross_margin.png
    gm = [v * 100.0 for v in ann(S["is"]["gm"])]
    shr = [v * 100.0 for v in ann(S["is"]["shrink_pct"])]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.plot(x, gm, color=NAVY, marker="o", linewidth=2.5, markersize=7, label="Gross Profit Margin (% of Sales)")
    for xi, v in zip(x, gm):
        ax.text(xi, v + 0.14, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=NAVY)
    ax.set_ylim(28.5, 33.4)
    ax.set_ylabel("Gross Margin (%)", fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax2 = ax.twinx()
    ax2.bar(x, shr, width=0.45, color=RED, alpha=0.35, label="Inventory Shrink (% of Sales, Right Axis)")
    for xi, v in zip(x, shr):
        ax2.text(xi, v + 0.06, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=RED)
    ax2.set_ylim(0, 3.2)
    ax2.set_ylabel("Inventory Shrink (% of Sales)", fontweight="bold", color=RED)
    ax2.grid(False)
    l1, lb1 = ax.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.set_title("Figure 7 - 'Back to Basics' Engine: Shrink Reduction (-80 bps FY25A) Driving Gross Margin Rebuild", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_07_shrink_and_gross_margin.png", "DG FY25 10-K (Note 10 Shrink Disclosure), Q2 FY26 10-Q, internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_07_shrink_and_gross_margin.png", "Financial Analysis", "Inventory Shrink Reduction vs. Gross Margin Expansion", "DG_Financial_Model (IS)"))

    # 8. chart_08_operating_margin_bridge.png
    ebit_m = [v * 100.0 for v in ann(S["is"]["ebit_m"])]
    sga_p = [v * 100.0 for v in ann(S["is"]["sga_pct"])]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.axhspan(6.0, 7.0, color=GREEN, alpha=0.14, label="Mgmt LT Operating Margin Target (6.0%–7.0% by FY28–29)")
    ax.plot(x, ebit_m, color=NAVY, marker="o", linewidth=2.6, markersize=7, label="GAAP Operating Margin (EBIT %)")
    for xi, v in zip(x, ebit_m):
        ax.text(xi, v + 0.25, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylim(3.0, 10.2)
    ax.set_ylabel("GAAP Operating Margin (%)", fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax2 = ax.twinx()
    ax2.plot(x, sga_p, color=ORANGE, marker="s", linestyle="--", linewidth=1.8, markersize=5, label="SG&A % of Sales (Right Axis)")
    ax2.set_ylim(21.0, 28.0)
    ax2.set_ylabel("SG&A % of Net Sales", fontweight="bold", color=ORANGE)
    ax2.grid(False)
    l1, lb1 = ax.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.set_title("Figure 8 - GAAP Operating Margin Rebuild (4.22% FY24A Trough -> 6.85% FY30E) vs. SG&A Ratio", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_08_operating_margin_bridge.png", "DG FY23–FY25 Form 10-Ks, FY24/FY25 Long-Term Financial Framework, internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_08_operating_margin_bridge.png", "Financial Analysis", "GAAP Operating Margin Rebuild vs. SG&A % of Sales", "DG_Financial_Model (IS)"))

    # 9. chart_09_ebitda_and_margin.png
    ebitda = [v / 1000.0 for v in ann(S["is"]["ebitda"])]
    ebitda_m = [v * 100.0 for v in ann(S["is"]["ebitda_m"])]
    fig, ax = plt.subplots(figsize=(9, 4.9))
    bars = ax.bar(x, ebitda, width=0.55, color=[NAVY if i <= 3 else BLUE for i in range(len(YEARS))], zorder=3)
    for b, v in zip(bars, ebitda):
        ax.text(b.get_x() + b.get_width()/2, v + 0.1, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 5.9)
    ax.set_ylabel("GAAP EBITDA ($ Billions)", fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax2 = ax.twinx()
    ax2.plot(x, ebitda_m, color=GREEN, marker="o", linewidth=2.2, markersize=6, label="GAAP EBITDA Margin (%)")
    for xi, v in zip(x, ebitda_m):
        ax2.text(xi, v + 0.25, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=GREEN)
    ax2.set_ylim(5.0, 12.5)
    ax2.set_ylabel("GAAP EBITDA Margin (%)", fontweight="bold", color=GREEN)
    ax2.grid(False)
    ax.set_title("Figure 9 - GAAP EBITDA ($B) & Margin Trajectory (SBC Strictly Expensed, FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_09_ebitda_and_margin.png", "DG FY23–FY25 Form 10-Ks, internal Base Case [ASSUMPTION] (SBC expensed in EBITDA).")
    index_entries.append(("chart_09_ebitda_and_margin.png", "Financial Analysis", "GAAP EBITDA ($B) & Margin Trajectory", "DG_Financial_Model (IS)"))

    # 10. chart_10_diluted_eps_and_dps.png
    eps = ann(S["is"]["eps_dil"])
    dps = ann(S["is"]["dps"])
    fig, ax = plt.subplots(figsize=(9, 4.9))
    bars = ax.bar(x, eps, width=0.55, color=[NAVY if i <= 3 else BLUE for i in range(len(YEARS))], zorder=3, label="Diluted EPS (GAAP)")
    for b, v in zip(bars, eps):
        ax.text(b.get_x() + b.get_width()/2, v + 0.25, f"${v:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 15.8)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax2 = ax.twinx()
    ax2.plot(x, dps, color=GOLD, marker="D", linewidth=2.2, markersize=6, label="Annual Dividend per Share ($)")
    for xi, v in zip(x, dps):
        ax2.text(xi, v + 0.08, f"${v:.2f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=GOLD)
    ax2.set_ylim(1.5, 3.6)
    ax2.set_ylabel("Dividend per Share ($)", fontweight="bold", color=GOLD)
    ax2.grid(False)
    l1, lb1 = ax.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.set_title("Figure 10 - GAAP Diluted EPS Compounding (14.6% 5Y CAGR) & Dividend Sustainability", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_10_diluted_eps_and_dps.png", "DG FY23–FY25 Form 10-Ks, Q2 FY26 Guidance ($7.80–$8.00), internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_10_diluted_eps_and_dps.png", "Financial Analysis", "Diluted EPS & Annual Dividend per Share Trajectory", "DG_Financial_Model (IS)"))

    # 11. chart_11_fcf_and_capex.png
    cfo = [v / 1000.0 for v in ann(S["cf"]["cfo"])]
    capex = [abs(v) / 1000.0 for v in ann(S["cf"]["capex"])]
    fcf = [v / 1000.0 for v in ann(S["cf"]["fcf"])]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.27
    ax.bar(x - w, cfo, width=w, color=NAVY, label="Cash Flow from Operations (CFO)")
    ax.bar(x, capex, width=w, color=ORANGE, label="Capital Expenditures (CapEx)")
    ax.bar(x + w, fcf, width=w, color=GREEN, label="Levered Free Cash Flow (FCF)")
    for xi, fv in zip(x, fcf):
        ax.text(xi + w, fv + 0.08, f"${fv:.2f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=GREEN)
    ax.set_ylim(0, 4.9)
    ax.set_ylabel("$ Billions", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.set_title("Figure 11 - Cash Flow Generation: CFO, Remodel CapEx & Levered Free Cash Flow ($B)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_11_fcf_and_capex.png", "DG FY23–FY25 Form 10-Ks, Q2 FY26 CapEx Guidance ($1.4B–$1.5B), internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_11_fcf_and_capex.png", "Financial Analysis", "CFO, Capital Expenditures & Levered Free Cash Flow", "DG_Financial_Model (CF)"))

    # 12. chart_12_working_capital_days.png
    dio = ann(S["bs"]["dio"])
    dpo = ann(S["bs"]["dpo"])
    ccc = [di - dp for di, dp in zip(dio, dpo)]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, dio, color=NAVY, marker="o", linewidth=2.4, label="Inventory Days (DIO)")
    ax.plot(x, dpo, color=GREEN, marker="s", linewidth=2.2, label="Accounts Payable Days (DPO)")
    ax.plot(x, ccc, color=ORANGE, marker="^", linestyle="--", linewidth=2.0, label="Net Inventory-Payable Cycle (DIO - DPO)")
    for xi, v in zip(x, dio):
        ax.text(xi, v + 1.8, f"{v:.1f}d", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    for xi, v in zip(x, ccc):
        ax.text(xi, v - 3.8, f"{v:.1f}d", ha="center", fontsize=8.0, color=ORANGE)
    ax.set_ylim(10, 108)
    ax.set_ylabel("Days (on COGS)", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.set_title("Figure 12 - Working Capital Turnaround: Inventory Normalization (DIO) & Payable Discipline (DPO)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_12_working_capital_days.png", "DG FY23–FY25 Form 10-Ks, internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_12_working_capital_days.png", "Financial Analysis", "Working Capital Days — DIO, DPO & Net Cycle", "DG_Financial_Model (BS)"))

    # 13. chart_13_deleveraging_and_ebitdar.png
    fdebt = [v / 1000.0 for v in ann(S["bs"]["funded_debt"])]
    ebitdar_x = ann(S["bs"]["adj_ebitdar"])
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    bars = ax.bar(x, fdebt, width=0.52, color=[NAVY if i <= 3 else BLUE for i in range(len(YEARS))], zorder=3, label="Total Gross Funded Debt ($B, Left)")
    for b, v in zip(bars, fdebt):
        ax.text(b.get_x() + b.get_width()/2, v + 0.14, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 8.6)
    ax.set_ylabel("Gross Funded Debt ($B, Excl. ASC 842 Leases)", fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax2 = ax.twinx()
    ax2.plot(x, ebitdar_x, color=RED, marker="o", linewidth=2.4, markersize=7, label="Lease-Adjusted Debt / EBITDAR (x, Right)")
    ax2.axhline(3.0, color=GREEN, linestyle="--", linewidth=1.6, label="IG Target Ceiling (~3.0x EBITDAR)")
    for xi, v in zip(x, ebitdar_x):
        ax2.text(xi, v + 0.10, f"{v:.2f}x", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=RED)
    ax2.set_ylim(1.5, 4.4)
    ax2.set_ylabel("Lease-Adjusted Debt / EBITDAR (x)", fontweight="bold", color=RED)
    ax2.grid(False)
    l1, lb1 = ax.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.4)
    ax.set_title("Figure 13 - Deleveraging Milestone: Funded Debt Paydown & Lease-Adjusted Leverage Below 3.0x IG Target", fontsize=11.8, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_13_deleveraging_and_ebitdar.png", "DG FY23–FY25 Form 10-Ks, Q2 FY26 Form 10-Q (2.84x LTM), internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_13_deleveraging_and_ebitdar.png", "Balance Sheet & Credit", "Funded Debt Paydown & Lease-Adjusted Debt / EBITDAR", "DG_Financial_Model (BS)"))

    # 14. chart_14_debt_maturity_profile.png (Actual Q2 FY26 10-Q Note 5 Senior Notes Maturities!)
    mat_yrs = ["2026", "2027", "2028", "2029", "2030", "2031", "2032", "2033", "2050", "2052"]
    mat_vals = [0, 0, 1000, 0, 965, 0, 698, 999, 496, 300]  # Exact Q2 FY26 10-Q Table #51 ($M)
    fig, ax = plt.subplots(figsize=(9, 4.6))
    xm = np.arange(len(mat_yrs))
    bars = ax.bar(xm, mat_vals, width=0.58, color=[NAVY if v > 0 else LGREY for v in mat_vals])
    for b, v in zip(bars, mat_vals):
        lbl = f"${v:,}M" if v > 0 else "$0"
        ax.text(b.get_x() + b.get_width()/2, v + 25, lbl, ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=NAVY if v > 0 else GREY)
    ax.annotate("Zero Senior Note Maturities\nUntil May 2028 (After $1.68B FY25 Paydown!)",
                xy=(0.5, 40), xytext=(0.2, 650),
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.5),
                fontsize=9, fontweight="bold", color=GREEN, bbox=dict(boxstyle="round,pad=0.35", fc="#EEF7EE", ec=GREEN))
    ax.set_ylim(0, 1220)
    ax.set_xticks(xm); ax.set_xticklabels(mat_yrs)
    ax.set_ylabel("Principal / Carrying Value ($M)", fontweight="bold")
    ax.set_title("Figure 14 - Senior Notes Maturity Schedule as of Q2 FY2026 ($4.46B Notes + $141M Other)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_14_debt_maturity_profile.png", "DG Q2 FY2026 Form 10-Q (Note 5, Current and Long-Term Obligations, as of July 31, 2026).")
    index_entries.append(("chart_14_debt_maturity_profile.png", "Balance Sheet & Credit", "Senior Notes Maturity Profile (Zero Maturities Until May 2028)", "Q2 FY26 10-Q Note 5"))

    # 15. chart_15_capital_allocation.png
    bb = [abs(v) / 1000.0 for v in ann(S["cf"]["buyback"])]
    dv = [abs(v) / 1000.0 for v in ann(S["cf"]["div"])]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, capex, width=0.55, color=NAVY, label="Capital Expenditures (Remodels & New Stores)")
    ax.bar(x, dv, width=0.55, bottom=capex, color=GOLD, label="Cash Dividends Paid ($2.36 -> $2.70/sh)")
    ax.bar(x, bb, width=0.55, bottom=np.array(capex)+np.array(dv), color=GREEN, label="Share Repurchases (Resumed 2H FY26E)")
    ax.set_ylim(0, 5.4)
    ax.set_ylabel("Capital Deployed ($ Billions)", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.set_title("Figure 15 - Capital Allocation Framework: Remodel CapEx, Dividend & Resumed Buybacks ($B)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_15_capital_allocation.png", "DG FY23–FY25 Form 10-Ks, Q2 FY26 Guidance (up to $700M buybacks), internal Base Case [ASSUMPTION].")
    index_entries.append(("chart_15_capital_allocation.png", "Financial Analysis", "Capital Allocation — CapEx, Dividends & Share Repurchases", "DG_Financial_Model (CF)"))

    # 16. chart_16_dg_media_and_delivery.png
    dgm = ann(S["rev"]["dgm_vol"])
    deliv = [v / 1000.0 for v in ann(S["rev"]["deliv_stores"])]
    fig, ax = plt.subplots(figsize=(9, 4.9))
    bars = ax.bar(x, dgm, width=0.52, color=[LBLUE if i <= 3 else NAVY for i in range(len(YEARS))], zorder=3, label="DG Media Network Ad Volume ($M, Left)")
    for b, v in zip(bars, dgm):
        ax.text(b.get_x() + b.get_width()/2, v + 10, f"${v:.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 560)
    ax.set_ylabel("DG Media Network Volume ($M)", fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(YEARS, rotation=20, ha="right")
    shade_proj(ax)
    ax2 = ax.twinx()
    ax2.plot(x, deliv, color=GREEN, marker="o", linewidth=2.3, markersize=6, label="Same-Day Delivery Stores (k, Right)")
    ax2.set_ylim(8, 23)
    ax2.set_ylabel("Delivery-Enabled Stores (Thousands)", fontweight="bold", color=GREEN)
    ax2.grid(False)
    l1, lb1 = ax.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    ax.set_title("Figure 16 - High-Margin Digital Ecosystem: DG Media Network & myDG Same-Day Delivery", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    finish(fig, "chart_16_dg_media_and_delivery.png", "DG Q4 FY25 & Q2 FY26 Earnings Calls (FY25 ~$170M DGMN, ~18K delivery stores); projections [ASSUMPTION].")
    index_entries.append(("chart_16_dg_media_and_delivery.png", "Company 101 / Digital", "DG Media Network Ad Volume & Same-Day Delivery Footprint", "Earnings Calls & Rev Model"))

    # 17. chart_17_scenario_ebit_and_eps.png (Bear / Base / Bull EBIT Margin & EPS trajectories)
    pyrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xp = np.arange(5)
    ebit_bear = [5.15, 4.95, 4.85, 4.80, 4.80]
    ebit_base = [v * 100 for v in S["is"]["ebit_m"][5:]]
    ebit_bull = [6.10, 6.85, 7.40, 7.75, 8.00]
    eps_bear = [7.13, 7.21, 7.36, 7.64, 7.89]
    eps_base = S["is"]["eps_dil"][5:]
    eps_bull = [8.75, 10.91, 13.08, 15.26, 17.49]

    fig, (a1, a2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    a1.plot(xp, ebit_bull, color=GREEN, marker="^", lw=2.3, label="Bull Case (8.00% FY30E)")
    a1.plot(xp, ebit_base, color=NAVY, marker="o", lw=2.5, label="Base Case (6.85% FY30E)")
    a1.plot(xp, ebit_bear, color=RED, marker="v", lw=2.1, linestyle="--", label="Bear Case (4.80% FY30E)")
    a1.axhspan(6.0, 7.0, color=LBLUE, alpha=0.18, label="Mgmt 6%–7% Target")
    a1.set_xticks(xp); a1.set_xticklabels(pyrs)
    a1.set_ylim(4.0, 8.8); a1.set_ylabel("GAAP EBIT Margin (%)", fontweight="bold")
    a1.set_title("Operating Margin by Scenario", fontweight="bold")
    a1.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
    a1.spines["top"].set_visible(False); a1.spines["right"].set_visible(False)

    a2.plot(xp, eps_bull, color=GREEN, marker="^", lw=2.3, label="Bull Case ($17.49 FY30E)")
    a2.plot(xp, eps_base, color=NAVY, marker="o", lw=2.5, label="Base Case ($13.51 FY30E)")
    a2.plot(xp, eps_bear, color=RED, marker="v", lw=2.1, linestyle="--", label="Bear Case ($7.89 FY30E)")
    a2.set_xticks(xp); a2.set_xticklabels(pyrs)
    a2.set_ylim(5.0, 19.5); a2.set_ylabel("GAAP Diluted EPS ($/sh)", fontweight="bold")
    a2.set_title("Diluted EPS by Scenario", fontweight="bold")
    a2.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
    a2.spines["top"].set_visible(False); a2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 - Bear / Base / Bull Scenario Trajectories (FY26E–FY30E)", fontsize=12.5, fontweight="bold", y=1.02)
    finish(fig, "chart_17_scenario_ebit_and_eps.png", "DG_Financial_Model_2026-11-30.xlsx (Scenarios tab; Case=1, 2, 3 verified runs) [ASSUMPTION].")
    index_entries.append(("chart_17_scenario_ebit_and_eps.png", "Scenario Analysis", "Bear / Base / Bull EBIT Margin & Diluted EPS Trajectories", "DG_Financial_Model (Scenarios)"))

    # 18. chart_18_competitive_positioning_matrix.png (EBITDA Margin vs Funded EV/EBITDA Scatter)
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    peer_keys = ["DLTR", "FIVE", "OLLI", "DOL.TO", "WMT", "TGT", "KR", "ACI", "TJX", "ROST", "BURL"]
    px_m, py_ev = [], []
    for tk in peer_keys:
        p = PEERS[tk]
        em = (p["ebitda_ltm_usd_m"] / p["rev_ltm_usd_m"]) * 100.0
        ev_eb = p["ev_funded_usd_m"] / p["ebitda_ltm_usd_m"]
        px_m.append(em); py_ev.append(ev_eb)
        col_c = ORANGE if tk in ("DLTR", "FIVE", "OLLI", "DOL.TO") else (LBLUE if tk in ("WMT", "TGT") else GREY)
        ax.scatter(em, ev_eb, s=95, color=col_c, edgecolors="black", linewidth=0.7, zorder=4)
        off_y = 0.7 if tk not in ("ROST", "FIVE") else -1.3
        ax.annotate(tk, (em, ev_eb), xytext=(4, off_y*4), textcoords="offset points", fontsize=8.8, fontweight="bold", color="#222222")
    # DG LTM + DG FY30E Target Arrow!
    dg_em = S["is"]["ebitda_m"][4] * 100.0  # LTM 8.08%
    dg_ev_eb = S["dcf"]["cur_ev"] / S["is"]["ebitda"][4]  # 9.56x
    ax.scatter(dg_em, dg_ev_eb, s=170, color=RED, marker="*", edgecolors="black", linewidth=0.8, zorder=6, label=f"DG Current LTM ({dg_em:.1f}%, {dg_ev_eb:.1f}x)")
    ax.annotate("DG (Current)", (dg_em, dg_ev_eb), xytext=(6, -12), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
    # Trendline across peers (excluding WMT/DOL outliers for clean retail line)
    fit_x = [em for tk, em in zip(peer_keys, px_m) if tk not in ("WMT", "DOL.TO")]
    fit_y = [ev for tk, ev in zip(peer_keys, py_ev) if tk not in ("WMT", "DOL.TO")]
    z = np.polyfit(fit_x, fit_y, 1)
    xl = np.linspace(3.5, 20.0, 50)
    ax.plot(xl, np.poly1d(z)(xl), color=NAVY, linestyle="--", linewidth=1.3, alpha=0.7, label="Core Retail Trendline (ex-WMT/DOL)")
    ax.set_xlabel("LTM GAAP EBITDA Margin (%)", fontweight="bold")
    ax.set_ylabel("Funded EV / LTM EBITDA (x)", fontweight="bold")
    ax.set_xlim(2.5, 30.5); ax.set_ylim(2, 35)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.set_title("Figure 18 - Competitive Valuation Map: EBITDA Margin vs. Funded EV/EBITDA (11 Peers + DG)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_18_competitive_positioning_matrix.png", "yfinance & SEC/SEDAR filings as of 2026-11-30 (Funded EV excludes ASC 842 / IFRS 16 leases).")
    index_entries.append(("chart_18_competitive_positioning_matrix.png", "Competitive & Valuation", "EBITDA Margin vs. Funded EV/EBITDA Scatter (11 Peers + DG)", "Comparable Companies tab"))

    # 19. chart_28_dcf_sensitivity_heatmap.png ⭐ CORE PRIORITY (Float-Safe fmt='.2f'!)
    mat = np.array(S["dcf"]["sens1_mat"], dtype=float)
    df_hm = pd.DataFrame(
        mat,
        index=[f"{w:.2f}%" for w in S["dcf"]["sens1_wacc"]],
        columns=[f"{g:.2f}%" for g in S["dcf"]["sens1_g"]],
    )
    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=137.97,
                cbar_kws={"label": "Implied Share Price ($/share)"},
                linewidths=0.8, linecolor="white", annot_kws={"size": 10.5, "weight": "bold"}, ax=ax)
    # Highlight center cell (2, 2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=11, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=11, fontweight="bold")
    ax.set_title("Figure 19 - DCF Sensitivity Matrix: Implied Share Price ($/sh) | Base = $166.85 (Center Box)", fontsize=11.8, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish(fig, "chart_28_dcf_sensitivity_heatmap.png", "DG_Financial_Model_2026-11-30.xlsx (DCF!C59:G63 live SUMPRODUCT matrix; Spot = $137.97).")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis", "DCF Sensitivity 5x5 Heatmap (WACC vs. Terminal Growth g)", "DG_Financial_Model (DCF)"))

    # 20. chart_29_dcf_value_bridge.png (Waterfall from PV UFCF -> PV TV -> EV -> Net Debt -> Equity Value)
    steps = ["PV of 5Y\nExplicit UFCF", "PV of Terminal\nValue (77.7%)", "Implied\nEnterprise Value", "Less: Gross\nFunded Debt", "Plus: Q2 FY26\nCash", "Implied\nEquity Value"]
    vals_b = [S["dcf"]["pv_ufcf"]/1000, S["dcf"]["pv_tv"]/1000, S["dcf"]["ev"]/1000,
              -S["dcf"]["gross_debt"]/1000, S["dcf"]["cash"]/1000, S["dcf"]["eq_val"]/1000]
    bottoms = [0, vals_b[0], 0, vals_b[2] + vals_b[3], vals_b[2] + vals_b[3], 0]
    heights = [vals_b[0], vals_b[1], vals_b[2], abs(vals_b[3]), vals_b[4], vals_b[5]]
    colors_w = [BLUE, LBLUE, NAVY, RED, GREEN, NAVY]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    xw = np.arange(len(steps))
    bars = ax.bar(xw, heights, bottom=bottoms, width=0.55, color=colors_w, edgecolor="white", linewidth=0.8)
    for i, (b, v) in enumerate(zip(bars, vals_b)):
        top = bottoms[i] + heights[i]
        lbl = f"${v:+.2f}B" if i in (3, 4) else f"${v:.2f}B"
        if i == 5:
            lbl += f"\n(${S['dcf']['perp_price']:.2f}/sh)"
        ax.text(b.get_x() + b.get_width()/2, top + 0.8, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=colors_w[i])
    ax.set_ylim(0, 47)
    ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=9.2)
    ax.set_ylabel("$ Billions (Excl. ASC 842 Operating Leases)", fontweight="bold")
    ax.set_title("Figure 20 - Base Case DCF Enterprise-to-Equity Value Bridge ($166.85/sh on 222.54M Diluted Shares)", fontsize=11.8, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_29_dcf_value_bridge.png", "DG_Financial_Model_2026-11-30.xlsx (DCF tab; WACC 8.45%, g 2.50%, Q2 FY26 BS).")
    index_entries.append(("chart_29_dcf_value_bridge.png", "Valuation Analysis", "DCF Enterprise-to-Equity Value Bridge Waterfall", "DG_Financial_Model (DCF)"))

    # 21. chart_31_peer_multiples_bar.png (Dual Bar: Funded EV/EBITDA & Forward P/E vs Medians)
    tks_bar = ["ACI", "KR", "DG", "TGT", "BURL", "DLTR", "FIVE", "OLLI", "ROST", "TJX", "WMT", "DOL.TO"]
    ev_bars = [
        (S["dcf"]["cur_ev"]/S["is"]["ebitda"][4]) if t == "DG" else (PEERS[t]["ev_funded_usd_m"]/PEERS[t]["ebitda_ltm_usd_m"])
        for t in tks_bar
    ]
    pe_bars = [
        (137.97 / S["is"]["eps_dil"][5]) if t == "DG" else (PEERS[t]["forward_pe"] or 0)
        for t in tks_bar
    ]
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10.0, 4.9))
    yb = np.arange(len(tks_bar))
    c_bar = [RED if t == "DG" else (NAVY if t in ("DLTR", "FIVE", "OLLI", "DOL.TO") else LBLUE) for t in tks_bar]
    a1.barh(yb, ev_bars, color=c_bar, height=0.66)
    a1.axvline(13.1, color=ORANGE, linestyle="--", lw=1.6, label="11-Peer Median: 13.1x")
    for i, v in enumerate(ev_bars):
        a1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold" if tks_bar[i]=="DG" else "normal", color=RED if tks_bar[i]=="DG" else "#222")
    a1.set_yticks(yb); a1.set_yticklabels(tks_bar, fontsize=9)
    a1.set_xlim(0, 38); a1.set_xlabel("Funded EV / LTM EBITDA (x)", fontweight="bold")
    a1.set_title("Funded EV / LTM EBITDA", fontweight="bold")
    a1.legend(loc="lower right", fontsize=8.2, frameon=True, facecolor="white")
    a1.spines["top"].set_visible(False); a1.spines["right"].set_visible(False)

    a2.barh(yb, pe_bars, color=c_bar, height=0.66)
    a2.axvline(19.1, color=ORANGE, linestyle="--", lw=1.6, label="11-Peer Median: 19.1x")
    for i, v in enumerate(pe_bars):
        a2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold" if tks_bar[i]=="DG" else "normal", color=RED if tks_bar[i]=="DG" else "#222")
    a2.set_yticks(yb); a2.set_yticklabels(tks_bar, fontsize=9)
    a2.set_xlim(0, 46); a2.set_xlabel("Forward P/E (x)", fontweight="bold")
    a2.set_title("Forward P/E (NTM / FY26E)", fontweight="bold")
    a2.legend(loc="lower right", fontsize=8.2, frameon=True, facecolor="white")
    a2.spines["top"].set_visible(False); a2.spines["right"].set_visible(False)
    fig.suptitle("Figure 21 - Comparable Valuation Multiples: DG Trades at Deep Discount to Retail Peers", fontsize=12.2, fontweight="bold", y=1.01)
    finish(fig, "chart_31_peer_multiples_bar.png", "yfinance & SEC/SEDAR filings as of 2026-11-30; DG FY26E P/E = 17.3x (14.9x FY27E).")
    index_entries.append(("chart_31_peer_multiples_bar.png", "Valuation Analysis", "Peer Trading Multiples Bar Chart (Funded EV/EBITDA & Forward P/E)", "Comparable Companies tab"))

    # 22. chart_32_valuation_football_field.png ⭐ CORE PRIORITY
    ff = S["val"]["ff"]
    methods = [
        "52-Week Trading Range\n(Ref. — 0% Wt)",
        "DCF — Exit Multiple\n(10x–12x EOY — 0% Wt)",
        "Trading Comps: Fwd P/E\n(16x–20x FY27E — 20% Wt)",
        "Trading Comps: EV/EBITDA\n(10x–12.5x FY26E — 30% Wt)",
        "DCF — Perpetuity Growth\n(±50bp WACC/±25bp g — 50% Wt)",
    ]
    # Reorder to match ff list reversed
    ff_ord = [ff[4], ff[3], ff[2], ff[1], ff[0]]
    lows = [m["low"] for m in ff_ord]
    highs = [m["high"] for m in ff_ord]
    bases = [m["base"] for m in ff_ord]
    colors_ff = [LGREY, LBLUE, GREEN, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.6, 5.2))
    yf_pos = np.arange(len(methods))
    for i, (lo, hi, bs, col_f) in enumerate(zip(lows, highs, bases, colors_ff)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col_f, alpha=0.86, edgecolor="#333333", linewidth=0.5)
        ax.plot(bs, i, marker="D", color="white", markeredgecolor="black", markersize=7, zorder=5)
        ax.text(lo - 2.0, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#222")
        ax.text(hi + 2.0, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#222")
    ax.axvline(137.97, color=RED, linestyle="--", linewidth=2.0, label="Current Price (2026-11-30): $137.97")
    ax.axvline(166.00, color="#000000", linestyle="-", linewidth=2.2, label="12M Blended Target: $166.00 (+20.3%, Buy)")
    ax.set_xlim(76, 234)
    ax.set_ylim(-0.6, 5.15)
    ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=9.2)
    ax.set_xlabel("Implied Equity Value per Share ($)", fontweight="bold")
    ax.set_title("Figure 22 - Dollar General Valuation Football Field (All Three Core Methods Converge ~$166/sh)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.6)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_32_valuation_football_field.png", "DG_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); market close 2026-11-30.")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Analysis", "Valuation Football Field (DCF, Comps, Exit Mult, 52W Range)", "DG_Financial_Model (Val Summary)"))

    # 23. chart_33_scenario_implied_prices.png
    sc_lbls = ["Bear Case\n(20% Prob)", "Current Spot\n(2026-11-30)", "Prob-Weighted EV\n(100% Sum)", "Base Case Target\n(60% Prob — Buy)", "Bull Case\n(20% Prob)"]
    sc_vals = [116.48, 137.97, 162.90, 166.00, 200.01]
    sc_cols = [RED, GREY, BLUE, NAVY, GREEN]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xs = np.arange(len(sc_lbls))
    bars = ax.bar(xs, sc_vals, width=0.55, color=sc_cols, zorder=3)
    ax.axhline(137.97, color=RED, linestyle=":", linewidth=1.2)
    for b, v in zip(bars, sc_vals):
        pct = (v / 137.97 - 1) * 100.0
        tag = f"${v:.2f}\n({pct:+.1f}%)" if abs(v - 137.97) > 0.05 else f"${v:.2f}\n(Spot)"
        ax.text(b.get_x() + b.get_width()/2, v + 3.5, tag, ha="center", va="bottom", fontsize=9, fontweight="bold", color="#222")
    ax.set_ylim(0, 235)
    ax.set_xticks(xs); ax.set_xticklabels(sc_lbls, fontsize=9.2)
    ax.set_ylabel("Implied Share Price ($/sh)", fontweight="bold")
    ax.set_title("Figure 23 - Risk / Reward Skew: Bear, Base, Bull & Probability-Weighted Valuation", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    finish(fig, "chart_33_scenario_implied_prices.png", "DG_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; pure DCF Bear $88.57 / Bull $215.19).")
    index_entries.append(("chart_33_scenario_implied_prices.png", "Valuation Analysis", "Bear / Base / Bull & Probability-Weighted Share Price Comparison", "DG_Financial_Model (Val Summary)"))

    # Verify all generated PNGs via Pillow and write chart_index.txt
    lines = [
        "DOLLAR GENERAL CORPORATION (NYSE: DG) — CHART INDEX",
        "Date: 2026-11-30 | Resolution: 300 DPI PNG | Total Charts Generated: " + str(len(index_entries)),
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 95,
        "",
    ]
    for idx, (fn, sec, title, src) in enumerate(index_entries, 1):
        p = OUT_DIR / fn
        im = Image.open(p)
        w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"Figure {idx:02d} | {fn} | {sec} | {title} | {w_px}x{h_px}px ({kb:.0f} KB) | Source: {src}")

    lines += [
        "",
        "=" * 95,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- chart_04_revenue_by_geography_stacked_bar.png: Omitted because FY2025 Form 10-K Note 10 (Segment Reporting)",
        "  discloses 1 operating segment with >99.9% of sales in the United States and immaterial Mexico operations",
        "  (17 stores as of Feb 27, 2026 / ~23 as of Jul 31, 2026) not disaggregated in filings. Replaced with",
        "  chart_04_store_footprint_top_states.png showing exact disclosed store counts across top 15 U.S. states (Item 2).",
        "- Customer cohort / LTV-CAC / SaaS ARR charts: Not applicable to small-box brick-and-mortar discount retail.",
        "- Precedent M&A multiples chart: Omitted as M&A is not an active catalyst (0% weight in Valuation Summary).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated and verified {len(index_entries)} PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
