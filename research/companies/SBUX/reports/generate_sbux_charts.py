#!/usr/bin/env python3
"""Generate 23 institutional 300 DPI PNG charts + chart_index.txt for Starbucks Corporation (SBUX)."""

from __future__ import annotations

from pathlib import Path
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from openpyxl import load_workbook
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
SBUX_DIR = REPO_ROOT / "research" / "companies" / "SBUX"
DATA_DIR = SBUX_DIR / "data"
MODEL_PATH = SBUX_DIR / "models" / "SBUX_Financial_Model_2026-11-30.xlsx"
OUT_DIR = SBUX_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional visual theme
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["text.parse_math"] = False
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#00704A"    # Starbucks signature institutional green accent (used sparingly!)
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"
GOLD = "#BF9000"


def finish_chart(fig, ax, out_name: str, source_text: str) -> Path:
    if ax is not None:
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main():
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    years = [ws_is.cell(4, c).value for c in range(2, 12)]  # FY2022A..FY2031E
    x = np.arange(len(years))

    def row_vals(ws, r, c_start=2, c_end=12):
        return [float(ws.cell(r, c).value or 0.0) for c in range(c_start, c_end)]

    cur_px = float(ws_dcf["C8"].value)      # 108.80
    tgt_px = float(ws_val["C13"].value)     # 70.00
    wacc_v = float(ws_dcf["C20"].value)     # 0.0935
    tg_v   = float(ws_dcf["C21"].value)     # 0.0275

    generated = []

    # -------------------------------------------------------------------------
    # Chart 01: 24-Month Indexed Stock Price Performance (SBUX vs. SPY & XLY)
    # -------------------------------------------------------------------------
    hs = pd.read_csv(DATA_DIR / "sbux_history_5y.csv", index_col=0, parse_dates=True)
    hm = pd.read_csv(DATA_DIR / "spy_5y.csv", index_col=0, parse_dates=True)
    hx = pd.read_csv(DATA_DIR / "xly_5y.csv", index_col=0, parse_dates=True)
    df_p = pd.concat([hs["Close"].rename("SBUX"), hm["Close"].rename("SPY"), hx["Close"].rename("XLY")], axis=1).dropna()
    df_2y = df_p.loc["2024-11-27":"2026-11-27"]
    idx_df = df_2y / df_2y.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [2.2, 1.0]}, sharex=True)
    ax1.plot(df_2y.index, df_2y["SBUX"], color=NAVY, lw=2.0, label=f"SBUX Close (${cur_px:.2f})")
    ax1.axhline(tgt_px, color=RED, ls="--", lw=1.4, label=f"12M Target Price (${tgt_px:.2f}, SELL)")
    ax1.fill_between(df_2y.index, 81.97, 111.50, color=LTBLUE, alpha=0.08, label="52W Range ($81.97–$111.50)")
    ax1.set_ylabel("SBUX Price ($)", fontweight="bold")
    ax1.set_title("Figure 1 — Starbucks (SBUX) 24-Month Share Price & Relative Performance vs. SPY / XLY", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=3)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(idx_df.index, idx_df["SBUX"], color=NAVY, lw=1.8, label=f"SBUX ({idx_df['SBUX'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["SPY"],  color=GREY, lw=1.5, ls="--", label=f"SPY ({idx_df['SPY'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["XLY"],  color=ORANGE, lw=1.4, ls=":", label=f"XLY ({idx_df['XLY'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#BFBFBF", lw=0.8)
    ax2.set_ylabel("Indexed (100)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5, ncol=3)
    finish_chart(fig, ax2, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes through 2026-11-27; Equity Research estimates.")
    generated.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "yfinance daily prices (2024-11-27 to 2026-11-27)"))

    # -------------------------------------------------------------------------
    # Chart 02: Consolidated Net Revenues ($B) & YoY Growth (%)
    # -------------------------------------------------------------------------
    rev_b = [v / 1000.0 for v in row_vals(ws_is, 9)]
    rev_g = [v * 100.0 for v in row_vals(ws_is, 10)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    colors = [NAVY] * 5 + [BLUE] * 5
    bars = ax.bar(x, rev_b, width=0.60, color=colors, alpha=0.90, label="Net Revenues ($B)")
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.text(4.65, max(rev_b) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#595959")
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.6, f"${rev_b[i]:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x, rev_g, color=ORANGE, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
    ax2.axhline(0, color="#BFBFBF", lw=0.7)
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(-6, 18)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Consolidated Net Revenues ($B)", fontweight="bold")
    ax.set_ylim(0, max(rev_b) * 1.18)
    ax.set_title("Figure 2 — Consolidated Net Revenues ($B) & YoY Growth (%) (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, ax, "chart_02_revenue_and_growth.png", "FY2024–FY2026 Form 10-K; SBUX Financial Model (Base Case [ASSUMPTION]). Note: FY27E reflects China JV deconsolidation.")
    generated.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab (FY22A–FY31E)"))

    # -------------------------------------------------------------------------
    # Chart 03 (CORE): Revenue by Operating Segment (Stacked Area)
    # -------------------------------------------------------------------------
    na_s = [v / 1000.0 for v in row_vals(ws_rev, 6)]
    in_s = [v / 1000.0 for v in row_vals(ws_rev, 10)]
    cd_s = [v / 1000.0 for v in row_vals(ws_rev, 14)]
    co_s = [v / 1000.0 for v in row_vals(ws_rev, 16)]
    fig, ax = plt.subplots(figsize=(9.0, 5.1))
    ax.stackplot(x, na_s, in_s, cd_s, co_s,
                 labels=["North America", "International (China JV Deconsolidated Q3 FY26)", "Channel Development (Nestlé / RTD)", "Corporate & Other"],
                 colors=[NAVY, BLUE, TEAL, GREY], alpha=0.88)
    ax.axvline(4.0, color="#333333", ls="--", lw=1.2)
    ax.text(4.15, 44.5, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#333333", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 50)
    ax.set_title("Figure 3 — Consolidated Revenue by Operating Segment (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_03_revenue_by_product_stacked_area.png", "FY2024–FY2026 Form 10-K (Note 17); SBUX Revenue Model (Base Case [ASSUMPTION]).")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (CORE)", "Revenue Model tab Section A (Segments)"))

    # -------------------------------------------------------------------------
    # Chart 04 (CORE): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    g_us = [v / 1000.0 for v in row_vals(ws_rev, 28)]
    g_cn = [v / 1000.0 for v in row_vals(ws_rev, 29)]
    g_ot = [v / 1000.0 for v in row_vals(ws_rev, 30)]
    fig, ax = plt.subplots(figsize=(9.0, 5.1))
    ax.bar(x, g_us, width=0.60, label="United States", color=NAVY)
    ax.bar(x, g_ot, width=0.60, bottom=g_us, label="Other Countries (Japan, Canada, U.K., EMEA, LatAm)", color=LTBLUE)
    ax.bar(x, g_cn, width=0.60, bottom=np.array(g_us) + np.array(g_ot), label="China (Co-Op FY22–H1 FY26; Licensed JV Royalties H2 FY26+)", color=ORANGE)
    ax.axvline(4.5, color="#333333", ls="--", lw=1.1)
    ax.text(4.65, 45.0, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#333333")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 51)
    ax.set_title("Figure 4 — Consolidated Revenue by Geography (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_04_revenue_by_geography_stacked_bar.png", "FY2024–FY2026 Form 10-K (Note 17 Geographic Disclosures); SBUX Revenue Model [ASSUMPTION].")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (CORE)", "Revenue Model tab Section C (Geography)"))

    # -------------------------------------------------------------------------
    # Chart 05: Revenue Mix by Product Type (Beverage / Food / Other)
    # -------------------------------------------------------------------------
    p_bev = [v / 1000.0 for v in row_vals(ws_rev, 35)]
    p_fd  = [v / 1000.0 for v in row_vals(ws_rev, 36)]
    p_ot  = [v / 1000.0 for v in row_vals(ws_rev, 37)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x, p_bev, width=0.58, label="Beverages (Company-Operated)", color=NAVY)
    ax.bar(x, p_fd,  width=0.58, bottom=p_bev, label="Food (Company-Operated — Rising Attach)", color=TEAL)
    ax.bar(x, p_ot,  width=0.58, bottom=np.array(p_bev)+np.array(p_fd), label="Other (Licensed Royalties, Channel Dev & Merchandise)", color=LTBLUE)
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax.set_title("Figure 5 — Consolidated Revenue Mix by Product Category (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_05_revenue_by_product_type.png", "FY2024–FY2026 Form 10-K (Note 17); SBUX Revenue Model [ASSUMPTION].")
    generated.append(("chart_05_revenue_by_product_type.png", "Products & Services", "Revenue Model tab Section D"))

    # -------------------------------------------------------------------------
    # Chart 06: Global Store Footprint & Structural Shift to 68%+ Licensed
    # -------------------------------------------------------------------------
    st_naco = row_vals(ws_rev, 42)
    st_nali = row_vals(ws_rev, 43)
    st_inco = row_vals(ws_rev, 45)
    st_inli = row_vals(ws_rev, 46)
    lic_mix = [v * 100.0 for v in row_vals(ws_rev, 50)]
    fig, ax = plt.subplots(figsize=(9.0, 5.1))
    ax.bar(x, [v/1000 for v in st_naco], width=0.58, label="NA Company-Operated", color=NAVY)
    ax.bar(x, [v/1000 for v in st_inco], width=0.58, bottom=[v/1000 for v in st_naco], label="Int'l Company-Operated (China Transferred FY26)", color=BLUE)
    b2 = (np.array(st_naco)+np.array(st_inco))/1000.0
    ax.bar(x, [v/1000 for v in st_nali], width=0.58, bottom=b2, label="NA Licensed", color=LTBLUE)
    b3 = b2 + np.array(st_nali)/1000.0
    ax.bar(x, [v/1000 for v in st_inli], width=0.58, bottom=b3, label="Int'l Licensed (Incl. 8,340 China JV FY26A)", color=TEAL)
    ax2 = ax.twinx()
    ax2.plot(x, lic_mix, color=ORANGE, marker="s", lw=2.2, label="Global Licensed Mix (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(35, 85)
    ax2.set_ylabel("Licensed Store Share (%)", fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Global Coffeehouses (Thousands)", fontweight="bold")
    ax.set_title("Figure 6 — Global Coffeehouse Portfolio & Asset-Light Pivot Post-China JV (FY2022A–FY2031E)", fontsize=12.0, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    finish_chart(fig, ax, "chart_06_global_store_portfolio.png", "FY2023–FY2026 Form 10-K (Item 1 Store Data); SBUX Revenue Model [ASSUMPTION].")
    generated.append(("chart_06_global_store_portfolio.png", "Company Overview / Store Economics", "Revenue Model tab Section E"))

    # -------------------------------------------------------------------------
    # Chart 07: North America Comparable Coffeehouse Sales (Transactions vs. Ticket)
    # -------------------------------------------------------------------------
    c_na = [v * 100 for v in row_vals(ws_rev, 52)]
    c_tx = [v * 100 for v in row_vals(ws_rev, 53)]
    c_tk = [v * 100 for v in row_vals(ws_rev, 54)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    w = 0.28
    ax.bar(x - w, c_tx, width=w, label="NA Comparable Transactions (%)", color=NAVY)
    ax.bar(x,     c_tk, width=w, label="NA Average Ticket (%)", color=LTBLUE)
    ax.plot(x, c_na, color=ORANGE, marker="o", lw=2.3, markersize=6, label="Total NA Comparable Sales (%)")
    ax.axhline(0, color="#333333", lw=0.9)
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("YoY Change (%)", fontweight="bold")
    ax.set_title("Figure 7 — North America Comparable Coffeehouse Sales: Transactions vs. Ticket", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_07_comparable_sales_trend.png", "FY2024–FY2026 Form 10-K MD&A; Q4 FY2026 Earnings Release; SBUX Model [ASSUMPTION].")
    generated.append(("chart_07_comparable_sales_trend.png", "Operational Turnaround KPIs", "Revenue Model tab Section E"))

    # -------------------------------------------------------------------------
    # Chart 08: NA Company-Operated AUV ($M) & U.S. 90-Day Active Rewards (M)
    # -------------------------------------------------------------------------
    auv_vals = [float(ws_rev.cell(55, c).value) for c in range(3, 12)]  # FY23A..FY31E
    rew_vals = row_vals(ws_rev, 56, 3, 12)
    yrs_9 = years[1:]
    x9 = np.arange(len(yrs_9))
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    bars = ax.bar(x9, rew_vals, width=0.55, color=[TEAL]*4 + [LTBLUE]*5, alpha=0.85, label="U.S. 90-Day Active Rewards Members (M)")
    for i, b in enumerate(bars):
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.5, f"{rew_vals[i]:.1f}M", ha="center", va="bottom", fontsize=8.0)
    ax2 = ax.twinx()
    ax2.plot(x9, auv_vals, color=NAVY, marker="D", lw=2.2, markersize=6, label="NA Implied Co-Op AUV ($M)")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}M"))
    ax2.set_ylabel("NA Company-Operated AUV ($M)", fontweight="bold", color=NAVY)
    ax2.set_ylim(2.0, 3.1)
    ax2.spines["top"].set_visible(False)
    ax.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x9)
    ax.set_xticklabels(yrs_9, rotation=30, ha="right")
    ax.set_ylabel("Active Rewards Members (Millions)", fontweight="bold")
    ax.set_ylim(0, 52)
    ax.set_title("Figure 8 — U.S. Starbucks Rewards Active Members (M) & NA Store AUV ($M)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_08_na_auv_and_rewards.png", "Q4 FY2026 Call / Digital IR Dashboard (36.0M record); FY2024–FY2026 10-K; SBUX Model [ASSUMPTION].")
    generated.append(("chart_08_na_auv_and_rewards.png", "Customers & Go-to-Market", "Revenue Model tab Section E"))

    # -------------------------------------------------------------------------
    # Chart 09: Historical Segment Operating Margins (FY2022A–FY2026A + Q4 FY26 Run-Rate)
    # -------------------------------------------------------------------------
    seg_yrs = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "Q4 FY26A\n(Post-China JV)"]
    na_m = [4486.5/23370.8*100, 5495.7/26569.6*100, 5355.3/27009.5*100, 3156.7/27373.1*100, 3454.2/28897.8*100, 12.3]
    in_m = [833.2/6940.1*100,   1230.9/7487.6*100,  1045.7/7338.9*100,  950.0/7819.9*100,   1191.1/6744.4*100,  19.7]
    cd_m = [817.3/1843.6*100,   967.6/1893.8*100,   925.9/1769.8*100,   885.1/1871.7*100,   1016.2/2172.7*100,  53.5]
    x6 = np.arange(len(seg_yrs))
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.plot(x6, na_m, color=NAVY, marker="o", lw=2.3, label="North America EBIT Margin")
    ax.plot(x6, in_m, color=ORANGE, marker="s", lw=2.3, label="International EBIT Margin (Jumps to 19.7% Post-China JV)")
    ax.plot(x6, cd_m, color=TEAL, marker="^", lw=2.3, label="Channel Development EBIT Margin (Nestlé/NACP)")
    for i in range(len(seg_yrs)):
        ax.annotate(f"{na_m[i]:.1f}%", (x6[i], na_m[i]), textcoords="offset points", xytext=(0, -14), ha="center", fontsize=8.0, color=NAVY)
        ax.annotate(f"{in_m[i]:.1f}%", (x6[i], in_m[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
        ax.annotate(f"{cd_m[i]:.1f}%", (x6[i], cd_m[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.0, color=TEAL)
    ax.set_xticks(x6)
    ax.set_xticklabels(seg_yrs)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 62)
    ax.set_ylabel("Segment Operating Margin (%)", fontweight="bold")
    ax.set_title("Figure 9 — Segment Operating Margin Evolution & Post-China JV Inflection", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="center left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_09_segment_operating_margins.png", "FY2024–FY2026 Form 10-K (Note 17) & Q4 FY2026 Form 8-K (filed 2026-10-29).")
    generated.append(("chart_09_segment_operating_margins.png", "Segment Profitability", "FY2024–FY2026 Form 10-K Note 17 & Q4 FY26 8-K"))

    # -------------------------------------------------------------------------
    # Chart 10: Gross Margin (%) & Coffeehouse Operating Expense Ratio (%)
    # -------------------------------------------------------------------------
    gm_v = [v * 100 for v in row_vals(ws_is, 13)]
    so_v = [v * 100 for v in row_vals(ws_is, 15)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.plot(x, gm_v, color=NAVY, marker="o", lw=2.3, label="Gross Margin (% of Net Revenues)")
    ax.plot(x, so_v, color=RED, marker="s", lw=2.3, label="Coffeehouse OpEx (% of Company-Operated Rev)")
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    for i in (0, 3, 4, 5, 9):
        ax.annotate(f"{gm_v[i]:.1f}%", (x[i], gm_v[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.0, color=NAVY)
        ax.annotate(f"{so_v[i]:.1f}%", (x[i], so_v[i]), textcoords="offset points", xytext=(0, -13), ha="center", fontsize=8.0, color=RED)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(45, 75)
    ax.set_ylabel("Percentage (%)", fontweight="bold")
    ax.set_title("Figure 10 — Gross Margin vs. Coffeehouse Operating Expense Intensity (FY2022A–FY2031E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_10_gross_and_store_margins.png", "FY2024–FY2026 Form 10-K; SBUX Income Statement (Base Case [ASSUMPTION]).")
    generated.append(("chart_10_gross_and_store_margins.png", "Cost Structure & Margins", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # Chart 11: GAAP EBIT, Non-GAAP EBIT & GAAP EBITDA Margin Recovery
    # -------------------------------------------------------------------------
    ebit_m   = [v * 100 for v in row_vals(ws_is, 24)]
    ng_ebit_m = [v * 100 for v in row_vals(ws_is, 49)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 45)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.plot(x, ebitda_m, color=TEAL, marker="^", lw=2.3, label="GAAP EBITDA Margin (%)")
    ax.plot(x, ng_ebit_m, color=ORANGE, marker="s", lw=2.0, ls="--", label="Non-GAAP Operating Margin (%) [FY27 Guide: 13.5–14.0%]")
    ax.plot(x, ebit_m, color=NAVY, marker="o", lw=2.4, label="GAAP Operating (EBIT) Margin (%)")
    ax.axhspan(13.5, 15.0, color=LTBLUE, alpha=0.14, label="Jan 2026 Investor Day FY28 Non-GAAP Target (13.5%–15.0%)")
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    for i in (1, 3, 4, 5, 9):
        ax.annotate(f"{ebit_m[i]:.1f}%", (x[i], ebit_m[i]), textcoords="offset points", xytext=(0, -14), ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
        ax.annotate(f"{ebitda_m[i]:.1f}%", (x[i], ebitda_m[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8.0, color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(5, 25)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.set_title("Figure 11 — GAAP EBIT, Non-GAAP EBIT & GAAP EBITDA Margin Recovery (FY2022A–FY2031E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    finish_chart(fig, ax, "chart_11_ebit_and_ebitda_margins.png", "FY2024–FY2026 Form 10-K; Q4 FY2026 8-K; SBUX Income Statement [ASSUMPTION].")
    generated.append(("chart_11_ebit_and_ebitda_margins.png", "Margin Expansion Path", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # Chart 12: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    cfo_b = [v / 1000 for v in row_vals(ws_cf, 25)]
    cap_b = [abs(v) / 1000 for v in row_vals(ws_cf, 28)]
    fcf_b = [v / 1000 for v in row_vals(ws_cf, 35)]
    fcf_m = [v * 100 for v in row_vals(ws_cf, 36)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    w = 0.27
    ax.bar(x - w, cfo_b, width=w, label="Operating Cash Flow ($B)", color=NAVY)
    ax.bar(x,     cap_b, width=w, label="Capital Expenditures ($B)", color=GREY)
    ax.bar(x + w, fcf_b, width=w, label="Levered Free Cash Flow ($B)", color=TEAL)
    ax2 = ax.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", lw=2.1, label="FCF Margin (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 18)
    ax2.set_ylabel("Levered FCF Margin (%)", fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("USD ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 9.2)
    ax.set_title("Figure 12 — Cash Flow Generation, CapEx Discipline & Levered FCF Margin", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    finish_chart(fig, ax, "chart_12_free_cash_flow_and_capex.png", "FY2024–FY2026 Form 10-K; SBUX Cash Flow Statement (Base Case [ASSUMPTION]).")
    generated.append(("chart_12_free_cash_flow_and_capex.png", "Cash Flow & Capital Intensity", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # Chart 13: Capital Returns (Dividends & Buybacks) & Leverage (Debt/EBITDA)
    # -------------------------------------------------------------------------
    div_b = [abs(v) / 1000 for v in row_vals(ws_cf, 42)]
    buy_b = [abs(v) / 1000 for v in row_vals(ws_cf, 43)]
    lev_g = row_vals(ws_bs, 56)
    lev_n = row_vals(ws_bs, 57)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.bar(x, div_b, width=0.55, label="Cash Dividends Paid ($B)", color=NAVY)
    ax.bar(x, buy_b, width=0.55, bottom=div_b, label="Share Repurchases ($B) [Resuming FY27E]", color=LTBLUE)
    ax2 = ax.twinx()
    ax2.plot(x, lev_g, color=RED, marker="o", lw=2.2, label="Gross Financial Debt / EBITDA (x)")
    ax2.plot(x, lev_n, color=ORANGE, marker="s", lw=2.0, ls="--", label="Net Financial Debt / EBITDA (x)")
    ax2.set_ylabel("Leverage Ratio (x EBITDA)", fontweight="bold", color=RED)
    ax2.set_ylim(0, 4.2)
    ax2.spines["top"].set_visible(False)
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=30, ha="right")
    ax.set_ylabel("Shareholder Capital Returns ($B)", fontweight="bold")
    ax.set_ylim(0, 8.2)
    ax.set_title("Figure 13 — Capital Allocation (Dividends & Buybacks) vs. Financial Leverage", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    finish_chart(fig, ax, "chart_13_capital_allocation_and_leverage.png", "FY2024–FY2026 Form 10-K; SBUX CF & BS tabs (Excludes ASC 842 leases; [ASSUMPTION]).")
    generated.append(("chart_13_capital_allocation_and_leverage.png", "Capital Allocation & Balance Sheet", "Cash Flow & Balance Sheet tabs"))

    # -------------------------------------------------------------------------
    # Chart 14: Bear / Base / Bull Scenario Comparison (Implied Price & Key Drivers)
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)", "Prob.-Weighted\nExpected Value"]
    sc_px = [float(ws_val["G23"].value), float(ws_val["G24"].value), float(ws_val["G25"].value), float(ws_val["H26"].value)]
    sc_cols = [RED, NAVY, TEAL, BLUE]
    fig, ax = plt.subplots(figsize=(8.6, 4.9))
    bars = ax.bar(np.arange(4), sc_px, width=0.52, color=sc_cols, alpha=0.88)
    ax.axhline(cur_px, color="#333333", ls="--", lw=1.8, label=f"Current Share Price (${cur_px:.2f})")
    ax.axhline(tgt_px, color=ORANGE, ls=":", lw=1.6, label=f"12M Target Price (${tgt_px:.2f})")
    sub_lbls = ["1.0% CAGR | 12.5% EBITM", "4.1% CAGR | 16.7% EBITM", "6.0% CAGR | 20.4% EBITM", "20/60/20 Weighted"]
    for i, b in enumerate(bars):
        ret = (sc_px[i] / cur_px - 1) * 100
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+2.2, f"${sc_px[i]:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
        ax.text(b.get_x()+b.get_width()/2, 5.0, sub_lbls[i], ha="center", va="bottom", fontsize=7.8, color="white", fontweight="bold")
    ax.set_xticks(np.arange(4))
    ax.set_xticklabels(sc_names, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Implied Blended Value ($ / Share)", fontweight="bold")
    ax.set_ylim(0, 128)
    ax.set_title("Figure 14 — Bear / Base / Bull Scenario Valuation Comparison ($/share)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    finish_chart(fig, ax, "chart_14_scenario_comparison_rev_ebit.png", "SBUX Financial Model (Scenarios & Valuation Summary tabs; Bear/Base/Bull audited via LibreOffice).")
    generated.append(("chart_14_scenario_comparison_rev_ebit.png", "Scenario Analysis", "Valuation Summary & Scenarios tabs"))

    # -------------------------------------------------------------------------
    # Chart 15: Global Coffee & Specialty Beverage TAM / SAM / SOM
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    cats = ["Global Coffee &\nSpecialty Beverage TAM", "Brand Café & CPG\nSAM (91 Markets)", "SBUX Global\nSystemwide Sales (Est.)", "SBUX Consolidated\nNet Revenues (FY26A)"]
    vals = [520.0, 235.0, 57.5, 37.9]
    y_p = np.arange(len(cats))[::-1]
    bars = ax.barh(y_p, vals, height=0.55, color=[NAVY, BLUE, TEAL, ORANGE], alpha=0.88)
    for b, v in zip(bars, vals):
        ax.text(v + 8, b.get_y() + b.get_height()/2, f"${v:.1f}B", va="center", ha="left", fontsize=9.5, fontweight="bold")
    ax.set_yticks(y_p)
    ax.set_yticklabels(cats, fontsize=9.5)
    ax.set_xlim(0, 610)
    ax.set_xlabel("Annual Market Size ($ Billions)", fontweight="bold")
    ax.set_title("Figure 15 — Global Specialty Coffee Market Opportunity (TAM / SAM / SOM)", fontsize=12.5, fontweight="bold", pad=12)
    finish_chart(fig, ax, "chart_15_tam_sam_som_breakdown.png", "FY2026 Form 10-K ($37.9B actual); TAM/SAM/Systemwide Sales are analyst estimates [ASSUMPTION].")
    generated.append(("chart_15_tam_sam_som_breakdown.png", "Market Opportunity (TAM)", "Task 1 Research Document Section 8 [ASSUMPTION]"))

    # -------------------------------------------------------------------------
    # Chart 16: Competitive Positioning Matrix (Revenue Scale vs. EBITDA Margin)
    # -------------------------------------------------------------------------
    p_tks, p_rev, p_ebm, p_ev_eb = [], [], [], []
    for r in range(6, 16):
        nm = str(ws_cmp.cell(r, 1).value)
        tk = nm.split("(")[-1].replace(")", "").replace("*", "")
        p_tks.append(tk)
        p_rev.append(float(ws_cmp.cell(r, 5).value) / 1000.0)
        p_ebm.append(float(ws_cmp.cell(r, 7).value) * 100.0)
        p_ev_eb.append(float(ws_cmp.cell(r, 9).value))
    sb_rev = float(ws_cmp.cell(23, 5).value) / 1000.0
    sb_ebm = float(ws_cmp.cell(23, 7).value) * 100.0
    sb_mult = float(ws_cmp.cell(23, 9).value)

    fig, ax = plt.subplots(figsize=(9.0, 5.1))
    ax.scatter(p_rev, p_ebm, s=[max(80, m*12) for m in p_ev_eb], color=BLUE, alpha=0.72, edgecolors=NAVY, lw=1.2, label="Global QSR / Beverage Peers (Bubble = NTM EV/EBITDA)")
    ax.scatter([sb_rev], [sb_ebm], s=[sb_mult*15], color=RED, alpha=0.92, edgecolors="black", lw=1.5, zorder=5, label=f"Starbucks (SBUX): ${sb_rev:.1f}B Rev, {sb_ebm:.1f}% EBITDA Mgn, {sb_mult:.1f}x")
    for tk, rx, ry in zip(p_tks, p_rev, p_ebm):
        ax.annotate(tk, (rx, ry), textcoords="offset points", xytext=(6, 4), fontsize=8.5, fontweight="bold")
    ax.annotate("SBUX", (sb_rev, sb_ebm), textcoords="offset points", xytext=(-26, 10), fontsize=9.5, fontweight="bold", color=RED)
    ax.set_xlabel("NTM Consensus Revenue ($ Billions)", fontweight="bold")
    ax.set_ylabel("EBITDA Margin (%)", fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlim(-1, 44)
    ax.set_ylim(5, 62)
    ax.set_title("Figure 16 — Competitive Positioning: Revenue Scale vs. EBITDA Margin (Global QSR Peers)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_16_competitive_positioning_matrix.png", "SBUX Comparable Companies tab; Yahoo Finance (yfinance) as of 2026-11-27.")
    generated.append(("chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # Chart 17: Senior Unsecured Debt Maturity Ladder ($13.38B Face Value — Note 9)
    # -------------------------------------------------------------------------
    mat_yrs = ["FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032–35", "FY2045–50"]
    # Exact Note 9 maturities by fiscal year (Sep FYE):
    # FY27: Feb27 1000 + Mar27 500 = 1500.0
    # FY28: Mar28 600 + May28 476.5 = 1076.5
    # FY29: Nov28 750 + Aug29 1000 = 1750.0
    # FY30: Mar30 750 + May30 178.2 = 928.2
    # FY31: Nov30 1250 + Feb31 500 = 1750.0
    # FY32-35: Feb32 1000 + Feb33 500 + Feb34 389.6 + May35 89.8 = 1979.4
    # FY45-50: Jun45 350 + Dec47 500 + Nov48 800 + Aug49 1000 + Mar50 500 + Nov50 1250 = 4400.0 (Sum = 13,384.1 exact!)
    mat_amt = [1500.0, 1076.5, 1750.0, 928.2, 1750.0, 1979.4, 4400.0]
    w_cpn   = [3.90, 3.94, 3.74, 2.74, 3.22, 3.95, 4.02]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    bars = ax.bar(np.arange(len(mat_yrs)), [v/1000 for v in mat_amt], width=0.56, color=[ORANGE, ORANGE, BLUE, BLUE, BLUE, NAVY, NAVY], alpha=0.88)
    for i, b in enumerate(bars):
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.12, f"${mat_amt[i]/1000:.2f}B\n({w_cpn[i]:.2f}%)", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax.set_xticks(np.arange(len(mat_yrs)))
    ax.set_xticklabels(mat_yrs)
    ax.set_ylabel("Principal Maturing ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 5.4)
    ax.set_title("Figure 17 — Senior Unsecured Debt Maturity Ladder ($13.38B Principal; Post-May 2026 Tender)", fontsize=11.8, fontweight="bold", pad=12)
    finish_chart(fig, ax, "chart_17_debt_maturity_schedule.png", "Starbucks FY2026 Form 10-K, Note 9 (Debt); excludes $9,136.7M ASC 842 operating lease liabilities.")
    generated.append(("chart_17_debt_maturity_schedule.png", "Balance Sheet & Credit Profile", "FY2026 Form 10-K Note 9"))

    # -------------------------------------------------------------------------
    # Chart 18: Stored Value Card & Deferred Revenue Float (Negative Working Capital Engine)
    # -------------------------------------------------------------------------
    svc_yrs = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A"]
    svc_cur = [1641.9, 1700.2, 1781.2, 1840.6, 1758.4]
    def_nc  = [6279.7, 6101.8, 5963.6, 5772.6, 5582.6]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    x5 = np.arange(5)
    ax.bar(x5, [v/1000 for v in svc_cur], width=0.52, label="Stored Value Card & Current Deferred Rev (Gift Card Float)", color=TEAL)
    ax.bar(x5, [v/1000 for v in def_nc],  width=0.52, bottom=[v/1000 for v in svc_cur], label="Non-Current Deferred Rev (Nestlé Global Coffee Alliance)", color=NAVY)
    for i in range(5):
        tot = (svc_cur[i] + def_nc[i]) / 1000.0
        ax.text(x5[i], tot + 0.15, f"${tot:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
        ax.text(x5[i], svc_cur[i]/2000.0, f"${svc_cur[i]/1000:.2f}B", ha="center", va="center", fontsize=8.0, color="white", fontweight="bold")
    ax.set_xticks(x5)
    ax.set_xticklabels(svc_yrs)
    ax.set_ylabel("Deferred Revenue Balance ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 9.4)
    ax.set_title("Figure 18 — Stored Value Card Float ($1.76B) & Nestlé Prepaid Royalty Liability ($5.58B)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    finish_chart(fig, ax, "chart_18_stored_value_card_float.png", "Starbucks FY2024–FY2026 Form 10-K (Balance Sheet & Note 11). FY2026 card loads totaled $15.13B.")
    generated.append(("chart_18_stored_value_card_float.png", "Working Capital & Loyalty Float", "Balance Sheet tab & FY2026 Form 10-K Note 11"))

    # -------------------------------------------------------------------------
    # Chart 28 (CORE): DCF Sensitivity 5x5 Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    w_axes = [float(ws_dcf.cell(r, 1).value) * 100.0 for r in range(59, 64)]
    g_axes = [float(ws_dcf.cell(58, c).value) * 100.0 for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(59, 64)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_axes], columns=[f"{g:.2f}%" for g in g_axes])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=tgt_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax)
    # Highlight center cell (Base Case $55.89)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 — DCF Perpetuity Growth Sensitivity Matrix ($/share; Center = $55.89)", fontsize=12.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, None, "chart_28_dcf_sensitivity_heatmap.png", "SBUX Financial Model (DCF tab live 5x5 SUMPRODUCT grid; EOY discounting, SBC expensed).")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF (CORE)", "DCF tab Sensitivity Table A"))

    # -------------------------------------------------------------------------
    # Chart 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["B42"].value) / 1000.0
    pv_tv   = float(ws_dcf["B44"].value) / 1000.0
    imp_ev  = float(ws_dcf["B45"].value) / 1000.0
    g_debt  = -float(ws_dcf["C14"].value) / 1000.0
    nci_v   = -float(ws_dcf["C16"].value) / 1000.0
    cash_v  = float(ws_dcf["C17"].value) / 1000.0
    imp_eq  = float(ws_dcf["B50"].value) / 1000.0
    imp_sh  = float(ws_dcf["B52"].value)

    wf_lbls = ["PV of 5Y\nUFCFs", "PV of Terminal\nValue (76.4%)", "Implied\nEV", "Less: Gross\nDebt & NCI", "Plus: Cash\n& STI", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, imp_ev, g_debt + nci_v, cash_v, imp_eq]
    wf_bots = [0, pv_ufcf, 0, imp_ev + g_debt + nci_v, imp_ev + g_debt + nci_v, 0]
    wf_hts  = [pv_ufcf, pv_tv, imp_ev, abs(g_debt + nci_v), cash_v, imp_eq]
    wf_cols = [BLUE, LTBLUE, NAVY, RED, TEAL, GOLD]

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bars = ax.bar(np.arange(len(wf_lbls)), wf_hts, bottom=wf_bots, width=0.55, color=wf_cols, alpha=0.90, edgecolor="white")
    for i, (b, v, bot, ht) in enumerate(zip(bars, wf_vals, wf_bots, wf_hts)):
        y_txt = bot + ht + 1.5
        lbl_t = f"${v:+.2f}B" if i in (3, 4) else f"${v:.2f}B"
        if i == 5:
            lbl_t += f"\n(${imp_sh:.2f}/sh)"
        ax.text(b.get_x()+b.get_width()/2, y_txt, lbl_t, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_xticks(np.arange(len(wf_lbls)))
    ax.set_xticklabels(wf_lbls, fontsize=9.0, fontweight="bold")
    ax.set_ylabel("Value ($ Billions)", fontweight="bold")
    ax.set_ylim(0, imp_ev * 1.22)
    ax.set_title("Figure 29 — Base Case DCF Perpetuity Value Bridge: EV to Implied Equity Value", fontsize=12.5, fontweight="bold", pad=12)
    finish_chart(fig, ax, "chart_29_dcf_value_bridge_waterfall.png", "SBUX Financial Model (DCF tab; WACC 9.35%, g 2.75%, 1,148.7M TSM diluted shares).")
    generated.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation — DCF Bridge", "DCF tab Section 3"))

    # -------------------------------------------------------------------------
    # Chart 30: Comps Scatter — EBITDA Margin (%) vs. NTM EV/EBITDA Multiple
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.scatter(p_ebm, p_ev_eb, s=95, color=BLUE, alpha=0.82, edgecolors=NAVY, lw=1.2, label="Global QSR / Specialty Beverage Peers")
    ax.scatter([sb_ebm], [sb_mult], s=140, color=RED, marker="D", edgecolors="black", lw=1.4, zorder=5, label=f"Starbucks (SBUX): {sb_ebm:.1f}% Mgn, {sb_mult:.1f}x")
    med_mult = float(ws_cmp["I19"].value)
    ax.axhline(med_mult, color=GREY, ls="--", lw=1.2, label=f"Peer Median NTM EV/EBITDA ({med_mult:.1f}x)")
    for tk, mx, my in zip(p_tks, p_ebm, p_ev_eb):
        off = (6, 4) if tk != "DRI" else (-22, -12)
        ax.annotate(tk, (mx, my), textcoords="offset points", xytext=off, fontsize=8.5, fontweight="bold")
    ax.annotate("SBUX (Premium)", (sb_ebm, sb_mult), textcoords="offset points", xytext=(8, 4), fontsize=9.0, fontweight="bold", color=RED)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("EBITDA Margin (%)", fontweight="bold")
    ax.set_ylabel("NTM EV / EBITDA Multiple (x)", fontweight="bold")
    ax.set_ylim(3, 36)
    ax.set_title("Figure 30 — Global QSR Peers: Profitability (EBITDA Margin) vs. NTM EV/EBITDA Multiple", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_30_comps_ebitda_margin_vs_multiple.png", "SBUX Comparable Companies tab; Yahoo Finance (yfinance) as of 2026-11-27.")
    generated.append(("chart_30_comps_ebitda_margin_vs_multiple.png", "Valuation — Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # Chart 31: Peer Multiples Comparison Bar (NTM EV/EBITDA & NTM P/E)
    # -------------------------------------------------------------------------
    p_pe = [float(ws_cmp.cell(r, 10).value) for r in range(6, 16)]
    sb_pe = float(ws_cmp.cell(23, 10).value)
    all_tks = p_tks + ["SBUX"]
    all_ev  = p_ev_eb + [sb_mult]
    all_pe  = p_pe + [sb_pe]
    med_pe  = float(ws_cmp["J19"].value)

    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10.0, 4.8))
    ord1 = np.argsort(all_ev)
    cols1 = [RED if all_tks[i] == "SBUX" else NAVY for i in ord1]
    a1.barh(np.arange(len(all_tks)), [all_ev[i] for i in ord1], color=cols1, alpha=0.88)
    a1.axvline(med_mult, color=ORANGE, ls="--", lw=1.5, label=f"Peer Median: {med_mult:.1f}x")
    for k, i in enumerate(ord1):
        a1.text(all_ev[i]+0.4, k, f"{all_ev[i]:.1f}x", va="center", fontsize=8.0, fontweight="bold")
    a1.set_yticks(np.arange(len(all_tks)))
    a1.set_yticklabels([all_tks[i] for i in ord1], fontsize=8.5, fontweight="bold")
    a1.set_xlim(0, 38)
    a1.set_xlabel("NTM EV / EBITDA (x)", fontweight="bold")
    a1.set_title("NTM EV / EBITDA vs. Peers", fontsize=11.0, fontweight="bold")
    a1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    a1.spines["top"].set_visible(False)
    a1.spines["right"].set_visible(False)

    ord2 = np.argsort(all_pe)
    cols2 = [RED if all_tks[i] == "SBUX" else BLUE for i in ord2]
    a2.barh(np.arange(len(all_tks)), [all_pe[i] for i in ord2], color=cols2, alpha=0.88)
    a2.axvline(med_pe, color=ORANGE, ls="--", lw=1.5, label=f"Peer Median: {med_pe:.1f}x")
    for k, i in enumerate(ord2):
        a2.text(all_pe[i]+0.8, k, f"{all_pe[i]:.1f}x", va="center", fontsize=8.0, fontweight="bold")
    a2.set_yticks(np.arange(len(all_tks)))
    a2.set_yticklabels([all_tks[i] for i in ord2], fontsize=8.5, fontweight="bold")
    a2.set_xlim(0, 92)
    a2.set_xlabel("NTM P / E (x)", fontweight="bold")
    a2.set_title("NTM P / E vs. Peers", fontsize=11.0, fontweight="bold")
    a2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
    a2.spines["top"].set_visible(False)
    a2.spines["right"].set_visible(False)

    fig.suptitle("Figure 31 — Global QSR & Specialty Beverage Peer Trading Multiples", fontsize=12.5, fontweight="bold", y=0.98)
    finish_chart(fig, None, "chart_31_peer_valuation_multiples_bar.png", "SBUX Comparable Companies tab; Yahoo Finance (yfinance) as of 2026-11-27.")
    generated.append(("chart_31_peer_valuation_multiples_bar.png", "Valuation — Peer Benchmarking", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # Chart 32 (CORE): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [str(ws_val.cell(r, 1).value) for r in range(31, 37)]
    ff_lows    = [float(ws_val.cell(r, 2).value) for r in range(31, 37)]
    ff_mids    = [float(ws_val.cell(r, 3).value) for r in range(31, 37)]
    ff_highs   = [float(ws_val.cell(r, 4).value) for r in range(31, 37)]

    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    y_pos = np.arange(len(ff_methods))
    bar_cols = [GREY, LTBLUE, LTBLUE, BLUE, NAVY, TEAL]
    for i, (m, lo, mid, hi) in enumerate(zip(ff_methods, ff_lows, ff_mids, ff_highs)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=bar_cols[i], alpha=0.84, edgecolor="white")
        ax.scatter([mid], [i], color="white", edgecolors="black", s=40, zorder=5)
        ax.text(lo - 1.5, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 1.5, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.axvline(cur_px, color=RED, ls="--", lw=2.0, label=f"Current Price: ${cur_px:.2f}")
    ax.axvline(tgt_px, color="black", ls="-", lw=2.0, label=f"12M Target Price: ${tgt_px:.2f} (SELL)")
    ax.set_xlim(25, 132)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_methods, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($ / Share)", fontweight="bold")
    ax.set_title("Figure 32 — Starbucks Corporation (SBUX) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=28)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, frameon=True, facecolor="white", fontsize=9.0)
    finish_chart(fig, ax, "chart_32_valuation_football_field.png", "SBUX Financial Model (Valuation Summary tab); Market close as of 2026-11-27.")
    generated.append(("chart_32_valuation_football_field.png", "Valuation Summary (CORE)", "Valuation Summary tab Section 4"))

    # Verify every PNG via Pillow & write chart_index.txt
    idx_lines = [
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($108.80) | Rating: SELL | 12M Target: $70.00",
        f"Total Generated Charts: {len(generated)} (All 300 DPI PNGs)",
        "=" * 96,
        "",
    ]
    for k, (fname, sec, src) in enumerate(generated, 1):
        p = OUT_DIR / fname
        assert p.is_file(), f"Missing chart: {p}"
        sz_kb = p.stat().st_size / 1024.0
        with Image.open(p) as im:
            w_px, h_px = im.size
        assert sz_kb > 40, f"Chart unexpectedly small ({sz_kb:.1f} KB): {fname}"
        idx_lines.append(f"{k:2d}. {fname:46s} | {sec:32s} | {w_px}x{h_px} ({sz_kb:5.1f} KB) | Source: {src}")

    idx_lines.extend([
        "",
        "=" * 96,
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Cohort Retention / Customer LTV Curves: Starbucks does not disclose individual Rewards cohort retention curves or CAC in Form 10-K/10-Q filings.",
        "- Precedent M&A Transactions Chart: Omitted as standalone valuation driver (0% weight; mega-cap $125B market cap makes near-term control M&A unlikely).",
        "- Historical Forward Multiple Time Series (5Y Daily): Omitted because verified daily historical NTM consensus EPS history is not available via public SEC/yfinance feeds.",
        "",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"SUCCESS: Generated and verified {len(generated)} charts @ 300 DPI + chart_index.txt!")


if __name__ == "__main__":
    main()
