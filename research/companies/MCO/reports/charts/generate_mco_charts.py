#!/usr/bin/env python3
"""
Task 4: Generate 19 institutional-grade 300 DPI PNG charts for Moody's Corporation (NYSE: MCO)
Reads reconciled cached values directly from MCO_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified market price history from price_history_2y.csv.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

MODEL_PATH = Path("research/companies/MCO/models/MCO_Financial_Model_2026-11-28.xlsx")
PRICE_CSV = Path("research/companies/MCO/data/price_history_2y.csv")
OUT_DIR = Path("research/companies/MCO/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
GREEN = "#548235"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8


def save_fig(fig, filename):
    p = OUT_DIR / filename
    fig.savefig(p, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


def add_source(fig, text):
    fig.text(0.01, -0.02, f"Source: {text}", fontsize=8.0, style="italic", color="#595959")


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_dcf = wb["DCF"]
    ws_cm = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (skip col 7 = LTM 3Q26A for clean annual time series FY22A-FY30E)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]  # FY2022A..FY2030E
    # Helper to extract row values for annual cols
    def row_ann(ws, r):
        return [float(ws.cell(r, c).value) for c in ann_cols]

    charts_meta = []

    # -------------------------------------------------------------------------
    # Chart 01: 2-Year Stock Price Performance vs. S&P 500 & S&P Global
    # -------------------------------------------------------------------------
    df_px = pd.read_csv(PRICE_CSV, index_col=0, parse_dates=True).dropna()
    idx_mco = df_px["MCO"] / df_px["MCO"].iloc[0] * 100
    idx_spx = df_px["^GSPC"] / df_px["^GSPC"].iloc[0] * 100
    idx_spgi = df_px["SPGI"] / df_px["SPGI"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
    ax1.plot(df_px.index, df_px["MCO"], color=NAVY, lw=2.0, label="MCO Share Price ($)")
    ax1.axhline(480.0, color=GREEN, ls="--", lw=1.3, label="12M Target Price ($480.00)")
    ax1.fill_between(df_px.index, df_px["MCO"].min() * 0.96, df_px["MCO"], color=SKY, alpha=0.14)
    ax1.set_ylabel("MCO Price ($)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 — Moody's (NYSE: MCO) 2-Year Stock Price & Relative Performance", fontweight="bold", fontsize=12.5, pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.annotate(f"Nov 27, 2026: ${df_px['MCO'].iloc[-1]:.2f}", xy=(df_px.index[-1], df_px["MCO"].iloc[-1]),
                 xytext=(-155, -26), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.25", facecolor="white", edgecolor=NAVY, alpha=0.92),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))

    ax2.plot(df_px.index, idx_mco, color=NAVY, lw=1.8, label=f"MCO ({idx_mco.iloc[-1]-100:+.1f}%)")
    ax2.plot(df_px.index, idx_spx, color=AMBER, lw=1.5, ls="--", label=f"S&P 500 ({idx_spx.iloc[-1]-100:+.1f}%)")
    ax2.plot(df_px.index, idx_spgi, color=GREEN, lw=1.5, ls=":", label=f"SPGI ({idx_spgi.iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color=GREY, lw=0.8)
    ax2.set_ylabel("Indexed (100)", fontweight="bold", fontsize=10)
    ax2.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", fontsize=8.5)
    for ax in (ax1, ax2):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    add_source(fig, "Yahoo Finance (yfinance) daily adjusted close, Nov 29, 2024 – Nov 27, 2026; internal draft target price.")
    plt.tight_layout()
    save_fig(fig, "chart_01_stock_price_performance.png")
    charts_meta.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance (Nov 27, 2026)"))

    # -------------------------------------------------------------------------
    # Chart 02: Consolidated Revenue ($M) & YoY Growth (%)
    # -------------------------------------------------------------------------
    revs = row_ann(ws_is, 5)
    yoy = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    x = np.arange(len(ann_lbls))
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    colors = [NAVY if i < 4 else SKY for i in range(len(x))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, edgecolor="white")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 180, f"${revs[i]:,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=GREY, ls="--", lw=1.1)
    ax1.text(3.65, max(revs) * 1.07, "Projected [ASSUMPTION] →", fontsize=8.5, color=GREY, style="italic")
    ax1.set_ylabel("Consolidated Revenue ($M)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=AMBER, marker="o", lw=2.2, markersize=6, label="YoY Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], yoy[i] + 1.1, f"{yoy[i]:.1f}%", ha="center", fontsize=8.2, color="#B45309", fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10, color="#B45309")
    ax2.set_ylim(0, 26)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 2 — Moody's Consolidated Revenue & YoY Growth (FY2022A–FY2030E)", fontweight="bold", fontsize=12.5, pad=12)
    add_source(fig, "MCO FY2024/FY2025 10-K, Q3 2026 10-Q; FY26E–FY30E Base Case internal draft model [ASSUMPTION].")
    plt.tight_layout()
    save_fig(fig, "chart_02_revenue_and_growth.png")
    charts_meta.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # Chart 03 (CORE): Revenue by Segment — MIS vs. MA Stacked Area
    # -------------------------------------------------------------------------
    mis_rev = row_ann(ws_rev, 11)
    ma_rev = row_ann(ws_rev, 21)
    fig, ax = plt.subplots(figsize=(9.0, 5.1))
    ax.stackplot(x, mis_rev, ma_rev, labels=["Moody's Investors Service (MIS / Ratings)", "Moody's Analytics (MA / SaaS & Data)"],
                 colors=[NAVY, SKY], alpha=0.90)
    ax.axvline(3.5, color="#333333", ls="--", lw=1.2)
    ax.text(3.65, max(revs) * 0.94, "Projected [ASSUMPTION] →", fontsize=8.8, color="#333333", style="italic")
    for i in [0, 3, 4, 8]:
        tot = mis_rev[i] + ma_rev[i]
        ax.text(x[i], mis_rev[i] * 0.45, f"MIS\n{mis_rev[i]/tot:.0%}", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.text(x[i], mis_rev[i] + ma_rev[i] * 0.50, f"MA\n{ma_rev[i]/tot:.0%}", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 3 — Revenue by Segment: MIS vs. Moody's Analytics (FY2022A–FY2030E)", fontweight="bold", fontsize=12.5, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO FY2024/FY2025 10-K Note 21; FY26E–FY30E Base Case model [ASSUMPTION].")
    plt.tight_layout()
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    charts_meta.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Core)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # Chart 04 (CORE): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    us_rev = row_ann(ws_rev, 29)
    emea_rev = row_ann(ws_rev, 30)
    apac_rev = row_ann(ws_rev, 31)
    amer_rev = row_ann(ws_rev, 32)
    fig, ax = plt.subplots(figsize=(9.0, 5.1))
    w = 0.60
    b1 = np.array(us_rev)
    b2 = b1 + np.array(emea_rev)
    b3 = b2 + np.array(apac_rev)
    ax.bar(x, us_rev, w, label="United States", color=NAVY)
    ax.bar(x, emea_rev, w, bottom=b1, label="EMEA", color=BLUE)
    ax.bar(x, apac_rev, w, bottom=b2, label="Asia-Pacific", color=GREEN)
    ax.bar(x, amer_rev, w, bottom=b3, label="Americas (ex-U.S.)", color=AMBER)
    ax.axvline(3.5, color="#333333", ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(x[i], revs[i] + 150, f"${revs[i]:,.0f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(revs) * 1.15)
    ax.set_title("Figure 4 — Consolidated Revenue by Geography (FY2022A–FY2030E)", fontweight="bold", fontsize=12.5, pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO FY2024/FY2025 10-K Note 21, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    plt.tight_layout()
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    charts_meta.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (Core)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # Chart 05: MIS Revenue by Line of Business (Stacked Bar)
    # -------------------------------------------------------------------------
    cfg_r = row_ann(ws_rev, 6)
    fig_r = row_ann(ws_rev, 7)
    ppif_r = row_ann(ws_rev, 8)
    sfg_r = row_ann(ws_rev, 9)
    oth_r = row_ann(ws_rev, 10)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bot = np.zeros(len(x))
    for lbl, vals, col in [
        ("Corporate Finance (CFG)", cfg_r, NAVY),
        ("Financial Institutions (FIG)", fig_r, BLUE),
        ("Public, Project & Infra (PPIF)", ppif_r, GREEN),
        ("Structured Finance (SFG)", sfg_r, AMBER),
        ("MIS Other", oth_r, GREY),
    ]:
        arr = np.array(vals)
        ax.bar(x, arr, 0.58, bottom=bot, label=lbl, color=col)
        bot += arr
    ax.axvline(3.5, color="#333333", ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(x[i], bot[i] + 90, f"${bot[i]:,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("MIS Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(bot) * 1.18)
    ax.set_title("Figure 5 — Moody's Investors Service (MIS) Revenue by Line of Business", fontweight="bold", fontsize=12.5, pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO FY2024/FY2025 10-K, Q3 2026 8-K; FY26E–FY30E Base Case [ASSUMPTION].")
    plt.tight_layout()
    save_fig(fig, "chart_05_mis_subsegment_mix.png")
    charts_meta.append(("chart_05_mis_subsegment_mix.png", "Company 101 / Segment Deep Dive", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # Chart 06: Moody's Analytics ARR by Line of Business (FY24, FY25, 3Q26)
    # -------------------------------------------------------------------------
    # Exact verified SEC 8-K numbers (4Q25 Table 43 & 3Q26 Table 37)
    arr_periods = ["FY2024\n(Dec 31)", "FY2025\n(Dec 31)", "3Q 2026\n(Sep 30)"]
    arr_data = {
        "Research & Insights": [932, 1002, 1043],
        "Data & Information":  [859, 917,  1008],
        "DS — Insurance":      [604, 649,  736],
        "DS — Banking":        [458, 494,  412],  # reflects Reg/Learning divestitures in 2026
        "DS — KYC":            [380, 436,  489],
    }
    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    xa = np.arange(len(arr_periods))
    bot = np.zeros(len(arr_periods))
    cols_a = [NAVY, BLUE, GREEN, SKY, AMBER]
    for (lbl, vals), col in zip(arr_data.items(), cols_a):
        arr = np.array(vals)
        ax.bar(xa, arr, 0.48, bottom=bot, label=lbl, color=col)
        for i, v in enumerate(arr):
            ax.text(xa[i], bot[i] + v / 2, f"${v}", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        bot += arr
    for i, tot in enumerate(bot):
        ax.text(xa[i], tot + 65, f"Total ARR: ${tot:,.0f}M", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xa)
    ax.set_xticklabels(arr_periods, fontsize=10, fontweight="bold")
    ax.set_ylabel("Annualized Recurring Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 4350)
    ax.set_title("Figure 6 — Moody's Analytics ARR Expansion by Line of Business (+8% YoY in 3Q26)", fontweight="bold", fontsize=12.0, pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO Q4 2025 Earnings Release (Table 43, Feb 18, 2026) & Q3 2026 Earnings Release (Table 37, Oct 21, 2026).")
    plt.tight_layout()
    save_fig(fig, "chart_06_ma_arr_by_lob.png")
    charts_meta.append(("chart_06_ma_arr_by_lob.png", "Company 101 / MA SaaS Quality", "Q4 2025 & Q3 2026 8-Ks"))

    # -------------------------------------------------------------------------
    # Chart 07: Recurring vs. Transactional Revenue Mix (FY22A–FY30E)
    # -------------------------------------------------------------------------
    rec_r = row_ann(ws_rev, 37)
    txn_r = row_ann(ws_rev, 38)
    rec_pct = [rec_r[i] / (rec_r[i] + txn_r[i]) * 100 for i in range(len(x))]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x, rec_r, 0.58, label="Recurring Revenue ($M)", color=NAVY)
    ax1.bar(x, txn_r, 0.58, bottom=rec_r, label="Transactional Revenue ($M)", color=AMBER, alpha=0.88)
    ax1.axvline(3.5, color="#333333", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax1.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, rec_pct, color=GREEN, marker="s", lw=2.2, markersize=6, label="Recurring Mix (%)")
    for i, p in enumerate(rec_pct):
        ax2.text(x[i], p + 1.8, f"{p:.0f}%", ha="center", fontsize=8.3, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Recurring Mix (%)", fontweight="bold", fontsize=10, color=GREEN)
    ax2.set_ylim(40, 82)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=3, frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 7 — Consolidated Recurring vs. Transactional Revenue Mix", fontweight="bold", fontsize=12.5, pad=12)
    add_source(fig, "MCO FY2024/FY2025 10-K, Q3 2026 8-K; FY26E–FY30E Base Case [ASSUMPTION].")
    plt.tight_layout()
    save_fig(fig, "chart_07_recurring_vs_transactional_mix.png")
    charts_meta.append(("chart_07_recurring_vs_transactional_mix.png", "Business Model Quality", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # Chart 10: Profitability Margins (GAAP EBIT, GAAP EBITDA, Non-GAAP Adj. Op Margin)
    # -------------------------------------------------------------------------
    ebit_m = [v * 100 for v in row_ann(ws_is, 13)]
    ebitda_m = [v * 100 for v in row_ann(ws_is, 30)]
    adjoi_m = [v * 100 for v in row_ann(ws_is, 32)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.plot(x, adjoi_m, color=GREEN, marker="^", lw=2.2, label="Non-GAAP Adjusted Operating Margin (MCO Def.)")
    ax.plot(x, ebitda_m, color=BLUE, marker="s", lw=2.2, label="GAAP EBITDA Margin (Retains SBC)")
    ax.plot(x, ebit_m, color=NAVY, marker="o", lw=2.4, label="GAAP Operating (EBIT) Margin")
    ax.axvline(3.5, color=GREY, ls="--", lw=1.1)
    for i in [0, 3, 4, 8]:
        ax.text(x[i], adjoi_m[i] + 1.0, f"{adjoi_m[i]:.1f}%", ha="center", fontsize=8.2, color=GREEN, fontweight="bold")
        ax.text(x[i], ebit_m[i] - 2.2, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", fontsize=10)
    ax.set_ylim(28, 62)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 10 — Margin Expansion: GAAP EBIT, GAAP EBITDA & Non-GAAP Adj. Operating Margin", fontweight="bold", fontsize=12.0, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO FY2024/FY2025 10-K, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    plt.tight_layout()
    save_fig(fig, "chart_10_profitability_margins.png")
    charts_meta.append(("chart_10_profitability_margins.png", "Financial Performance", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # Chart 11: Segment Adjusted Operating Margin Comparison (MIS vs. MA)
    # -------------------------------------------------------------------------
    # Exact verified segment Adj Op Margins (on gross segment revenue incl intersegment):
    # FY23: MIS 1660/3046=54.5%, MA 937/3069=30.5%
    # FY24: MIS 2394/3986=60.1%, MA 1014/3308=30.7%
    # FY25: MIS 2746/4317=63.6%, MA 1196/3611=33.1%
    # 9M26: MIS 2432/3654=66.6%, MA 945/2796=33.8% (Q3 26 MA = 35.3%)
    seg_p = ["FY2023A", "FY2024A", "FY2025A", "9M 2026A"]
    mis_m = [54.5, 60.1, 63.6, 66.6]
    ma_m = [30.5, 30.7, 33.1, 33.8]
    xs = np.arange(len(seg_p))
    fig, ax = plt.subplots(figsize=(8.4, 4.8))
    b1 = ax.bar(xs - 0.19, mis_m, 0.36, label="MIS Adjusted Operating Margin (%)", color=NAVY)
    b2 = ax.bar(xs + 0.19, ma_m, 0.36, label="MA Adjusted Operating Margin (%)", color=SKY)
    for b in b1:
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.0, f"{b.get_height():.1f}%", ha="center", fontsize=9, fontweight="bold", color=NAVY)
    for b in b2:
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.0, f"{b.get_height():.1f}%", ha="center", fontsize=9, fontweight="bold", color=BLUE)
    ax.set_xticks(xs)
    ax.set_xticklabels(seg_p, fontsize=10, fontweight="bold")
    ax.set_ylabel("Segment Adjusted Operating Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 78)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 11 — Segment Profitability: MIS Duopoly Margin vs. MA Scaling Margin", fontweight="bold", fontsize=12.0, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO FY2025 Form 10-K (Tables 168–169) & Q3 2026 Form 10-Q (Table 73). Non-GAAP Adjusted Operating Margin basis.")
    plt.tight_layout()
    save_fig(fig, "chart_11_segment_margin_comparison.png")
    charts_meta.append(("chart_11_segment_margin_comparison.png", "Financial Performance", "FY2025 10-K & Q3 2026 10-Q"))

    # -------------------------------------------------------------------------
    # Chart 12: Operating Cash Flow, Free Cash Flow & FCF Margin
    # -------------------------------------------------------------------------
    cfo = row_ann(ws_cf, 15)
    fcf = row_ann(ws_cf, 34)
    fcf_m = [v * 100 for v in row_ann(ws_cf, 35)]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x - 0.18, cfo, 0.35, label="Operating Cash Flow (CFO)", color=SKY)
    ax1.bar(x + 0.18, fcf, 0.35, label="Levered Free Cash Flow (FCF)", color=NAVY)
    ax1.axvline(3.5, color=GREY, ls="--", lw=1.1)
    for i in [0, 3, 4, 8]:
        ax1.text(x[i] + 0.18, fcf[i] + 100, f"${fcf[i]:,.0f}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax1.set_ylabel("Cash Flow ($M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(cfo) * 1.18)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=GREEN, marker="o", lw=2.2, label="FCF Margin (%)")
    for i in [0, 3, 4, 8]:
        ax2.text(x[i], fcf_m[i] + 1.5, f"{fcf_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=GREEN)
    ax2.set_ylabel("FCF Margin (% of Revenue)", fontweight="bold", fontsize=10, color=GREEN)
    ax2.set_ylim(15, 50)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=3, frameon=True, facecolor="white", fontsize=8.5)
    ax1.set_title("Figure 12 — Cash Generation: CFO, Free Cash Flow & FCF Margin (FY2022A–FY2030E)", fontweight="bold", fontsize=12.0, pad=12)
    add_source(fig, "MCO FY2024/FY2025 10-K, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    plt.tight_layout()
    save_fig(fig, "chart_12_cfo_and_fcf_progression.png")
    charts_meta.append(("chart_12_cfo_and_fcf_progression.png", "Financial Performance", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # Chart 13: Capital Allocation (Buybacks, Dividends, CapEx) & Diluted Share Count
    # -------------------------------------------------------------------------
    buybacks = [-v for v in row_ann(ws_cf, 24)]
    divs = [-v for v in row_ann(ws_cf, 25)]
    capex = [-v for v in row_ann(ws_cf, 17)]
    dil_sh = row_ann(ws_is, 25)
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, buybacks, 0.55, label="Share Repurchases ($M)", color=NAVY)
    ax1.bar(x, divs, 0.55, bottom=buybacks, label="Dividends Paid ($M)", color=BLUE)
    ax1.bar(x, capex, 0.55, bottom=np.array(buybacks) + np.array(divs), label="Capital Expenditures ($M)", color=AMBER)
    ax1.axvline(3.5, color=GREY, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=25, ha="right", fontsize=9)
    ax1.set_ylabel("Capital Deployed ($M)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(np.array(buybacks) + np.array(divs) + np.array(capex)) * 1.20)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="D", lw=2.2, markersize=5.5, label="Diluted Shares (M)")
    for i in [0, 3, 4, 8]:
        ax2.text(x[i], dil_sh[i] + 1.5, f"{dil_sh[i]:.1f}M", ha="center", fontsize=8.2, fontweight="bold", color=RED)
    ax2.set_ylabel("Weighted Avg. Diluted Shares (M)", fontweight="bold", fontsize=10, color=RED)
    ax2.set_ylim(145, 195)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.3)
    ax1.set_title("Figure 13 — Capital Allocation & Structural Share-Count Reduction (FY2022A–FY2030E)", fontweight="bold", fontsize=12.0, pad=12)
    add_source(fig, "MCO FY2024/FY2025 10-K, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    plt.tight_layout()
    save_fig(fig, "chart_13_capital_allocation.png")
    charts_meta.append(("chart_13_capital_allocation.png", "Financial Performance / Capital Allocation", "Cash Flow & IS tabs"))

    # -------------------------------------------------------------------------
    # Chart 14: Bear / Base / Bull Scenario Comparison (FY30E Rev, EBITDA & Target Price)
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_rev30 = [9717, float(ws_is["L5"].value), 13447]
    sc_ebitda30 = [4994, float(ws_is["L29"].value), 7705]
    sc_tgt = [float(ws_val["F24"].value), float(ws_val["F25"].value), float(ws_val["F26"].value)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
    xsc = np.arange(3)
    ax1.bar(xsc - 0.18, sc_rev30, 0.35, label="FY30E Revenue ($M)", color=NAVY)
    ax1.bar(xsc + 0.18, sc_ebitda30, 0.35, label="FY30E GAAP EBITDA ($M)", color=SKY)
    for i in range(3):
        ax1.text(xsc[i] - 0.18, sc_rev30[i] + 220, f"${sc_rev30[i]:,.0f}", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax1.text(xsc[i] + 0.18, sc_ebitda30[i] + 220, f"${sc_ebitda30[i]:,.0f}", ha="center", fontsize=8.3, fontweight="bold", color=BLUE)
    ax1.set_xticks(xsc)
    ax1.set_xticklabels(sc_names, fontsize=9, fontweight="bold")
    ax1.set_ylabel("$ Millions", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, 15500)
    ax1.set_title("FY2030E Revenue & EBITDA by Scenario", fontweight="bold", fontsize=11)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    bcols = [RED, NAVY, GREEN]
    bars_t = ax2.bar(xsc, sc_tgt, 0.50, color=bcols, alpha=0.88)
    ax2.axhline(float(ws_dcf["C8"].value), color="#333333", ls="--", lw=1.5, label=f"Current: ${ws_dcf['C8'].value:.2f}")
    for i, b in enumerate(bars_t):
        ret = (sc_tgt[i] / float(ws_dcf["C8"].value) - 1) * 100
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 14, f"${sc_tgt[i]:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=bcols[i])
    ax2.set_xticks(xsc)
    ax2.set_xticklabels(sc_names, fontsize=9, fontweight="bold")
    ax2.set_ylabel("Blended Target Price ($/share)", fontweight="bold", fontsize=10)
    ax2.set_ylim(0, 700)
    ax2.set_title("Implied Target Price vs. Current ($487.94)", fontweight="bold", fontsize=11)
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating & Valuation Outcomes [ASSUMPTION]", fontweight="bold", fontsize=12.5, y=1.02)
    add_source(fig, "MCO_Financial_Model_2026-11-28.xlsx (live Case = 1, 2, 3 toggles; Valuation Summary tab).")
    plt.tight_layout()
    save_fig(fig, "chart_14_scenario_comparison.png")
    charts_meta.append(("chart_14_scenario_comparison.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

    # -------------------------------------------------------------------------
    # Chart 16: Competitive Positioning — EBITDA Margin vs. EV/EBITDA (Peer Scatter)
    # -------------------------------------------------------------------------
    peer_tks, peer_em, peer_eve, peer_rg, peer_mc = [], [], [], [], []
    for r in range(6, 13):
        peer_tks.append(ws_cm.cell(r, 3).value)
        peer_mc.append(float(ws_cm.cell(r, 5).value) / 1000.0)
        peer_em.append(float(ws_cm.cell(r, 10).value) * 100)
        peer_rg.append(float(ws_cm.cell(r, 11).value) * 100)
        peer_eve.append(float(ws_cm.cell(r, 13).value))
    # Add MCO from Row 20
    mco_em = float(ws_cm.cell(20, 10).value) * 100
    mco_eve = float(ws_cm.cell(20, 13).value)
    mco_mc = float(ws_cm.cell(20, 5).value) / 1000.0

    fig, ax = plt.subplots(figsize=(8.8, 5.2))
    ax.scatter(peer_em, peer_eve, s=[m * 5.5 + 80 for m in peer_mc], color=SKY, alpha=0.80, edgecolors=NAVY, lw=1.2, label="Peer Group (Bubble = Market Cap)")
    ax.scatter([mco_em], [mco_eve], s=[mco_mc * 5.5 + 80], color=AMBER, alpha=0.92, edgecolors="#7C2D12", lw=1.8, label="Moody's (MCO — Target)", zorder=5)
    # Regression line across all 8
    all_x = np.array(peer_em + [mco_em])
    all_y = np.array(peer_eve + [mco_eve])
    z = np.polyfit(all_x, all_y, 1)
    x_line = np.linspace(24, 62, 50)
    r2 = np.corrcoef(all_x, all_y)[0, 1] ** 2
    ax.plot(x_line, np.poly1d(z)(x_line), color=GREY, ls="--", lw=1.3, label=f"Linear Fit (R² = {r2:.2f})")
    offsets = {"SPGI": (8, -14), "MSCI": (-32, -16), "VRSK": (-36, 8), "FDS": (8, 5), "MORN": (8, 5), "EFX": (8, -10), "TRU": (8, -12)}
    for tk, mx, my in zip(peer_tks, peer_em, peer_eve):
        dx, dy = offsets.get(tk, (6, 6))
        ax.annotate(tk, (mx, my), xytext=(dx, dy), textcoords="offset points", fontsize=9, fontweight="bold", color=NAVY)
    ax.annotate("MCO (21.7x)", (mco_em, mco_eve), xytext=(-68, 12), textcoords="offset points", fontsize=9.5, fontweight="bold", color="#9A3412")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=10)
    ax.set_xlim(23, 64)
    ax.set_ylim(10, 29)
    ax.set_title("Figure 16 — Peer Valuation Regression: LTM EBITDA Margin vs. EV/EBITDA Multiple", fontweight="bold", fontsize=12.0, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "Yahoo Finance (Nov 27, 2026) & MCO_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")
    plt.tight_layout()
    save_fig(fig, "chart_16_competitive_positioning.png")
    charts_meta.append(("chart_16_competitive_positioning.png", "Competitive Landscape / Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # Chart 26: Senior Notes Debt Maturity Schedule (Q3 2026 10-Q + Nov 2026 €500M)
    # -------------------------------------------------------------------------
    mat_yrs = ["2027", "2028", "2029", "2030", "2031", "2032", "2033*", "2034", "2041–2048", "2050–2061"]
    mat_amt = [568, 500, 400, 852, 600, 500, 570, 500, 1600, 1600]  # 2041-48: 600+600+400=1600; 2050-61: 300+500+300+500=1600
    mat_cols = [AMBER if y == "2027" else (GREEN if y == "2033*" else NAVY) for y in mat_yrs]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xm = np.arange(len(mat_yrs))
    bars = ax.bar(xm, mat_amt, 0.58, color=mat_cols)
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 30, f"${mat_amt[i]:,}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=mat_cols[i])
    ax.set_xticks(xm)
    ax.set_xticklabels(mat_yrs, fontsize=9, fontweight="bold")
    ax.set_ylabel("Principal Maturity ($M)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 1900)
    ax.set_title("Figure 26 — Moody's Senior Notes Maturity Wall ($7,120M 3Q26 + Nov 2026 €500M 2033*)", fontweight="bold", fontsize=11.8, pad=12)
    ax.text(0.02, 0.88, "Amber = 2027 Euro Maturity ($568M, pre-funded)\nGreen = Nov 12, 2026 €500M (~$570M) 4.125% Notes due 2033",
            transform=ax.transAxes, fontsize=8.5, bbox=dict(boxstyle="round,pad=0.35", facecolor="#F8FAFC", edgecolor="#CBD5E1"))
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO Q3 2026 Form 10-Q (Table 64, Sep 30, 2026) & Form 8-K (filed Nov 13, 2026).")
    plt.tight_layout()
    save_fig(fig, "chart_26_debt_maturity_schedule.png")
    charts_meta.append(("chart_26_debt_maturity_schedule.png", "Balance Sheet & Credit Profile", "Q3 2026 10-Q & Nov 2026 8-K"))

    # -------------------------------------------------------------------------
    # Chart 27: Institutional Ownership Structure (2026 DEF 14A)
    # -------------------------------------------------------------------------
    holders = ["Berkshire Hathaway\n(Warren Buffett)", "The Vanguard\nGroup", "BlackRock,\nInc.", "TCI Fund Mgmt\n(Chris Hohn)", "All Other Institutional\n& Retail Holders"]
    pcts = [13.90, 7.98, 7.28, 6.79, 64.05]
    hcols = [NAVY, BLUE, SKY, GREEN, LGREY]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    yh = np.arange(len(holders))
    bars = ax.barh(yh, pcts, height=0.58, color=hcols, edgecolor="white")
    for i, b in enumerate(bars):
        ax.text(b.get_width() + 0.9, b.get_y() + b.get_height() / 2, f"{pcts[i]:.2f}%", va="center", ha="left", fontsize=9.5, fontweight="bold", color="#222222")
    ax.set_yticks(yh)
    ax.set_yticklabels(holders, fontsize=9.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, 76)
    ax.set_xlabel("% of Common Shares Outstanding (Proxy Record Date)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 27 — Beneficial Ownership Structure: Berkshire Hathaway Anchor Stake", fontweight="bold", fontsize=12.0, pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO 2026 Definitive Proxy Statement DEF 14A (Table 72, filed Mar 4, 2026). Insiders hold ~0.14%.")
    plt.tight_layout()
    save_fig(fig, "chart_27_ownership_structure.png")
    charts_meta.append(("chart_27_ownership_structure.png", "Governance & Ownership", "2026 DEF 14A"))

    # -------------------------------------------------------------------------
    # Chart 28 (CORE): DCF Sensitivity 5x5 Heatmap (WACC x Terminal Growth g, float fmt='.2f')
    # -------------------------------------------------------------------------
    w_vals = [float(ws_dcf.cell(57 + i, 2).value) * 100 for i in range(5)]
    g_vals = [float(ws_dcf.cell(56, 3 + j).value) * 100 for j in range(5)]
    mat = np.array([[float(ws_dcf.cell(57 + i, 3 + j).value) for j in range(5)] for i in range(5)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.8, linecolor="white",
                cbar_kws={"label": "Implied Share Price ($)"}, annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Highlight center Base Case cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 28 — DCF Sensitivity Analysis: Perpetuity Implied Share Price ($/share)", fontweight="bold", fontsize=12.0, pad=12)
    plt.yticks(rotation=0)
    add_source(fig, "MCO_Financial_Model_2026-11-28.xlsx (DCF!B56:G61 live SUMPRODUCT grid). Center box = Base Case ($335.67).")
    plt.tight_layout()
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    charts_meta.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core)", "DCF tab sensitivity grid"))

    # -------------------------------------------------------------------------
    # Chart 29: DCF Enterprise-to-Equity Value Bridge (Perpetuity vs. Exit Multiple)
    # -------------------------------------------------------------------------
    pv_fcf = float(ws_dcf["C41"].value) / 1000.0
    pv_tv_p = float(ws_dcf["C43"].value) / 1000.0
    pv_tv_x = float(ws_dcf["D43"].value) / 1000.0
    net_bridge = (float(ws_dcf["C46"].value) + float(ws_dcf["C47"].value) + float(ws_dcf["C48"].value)) / 1000.0  # -4.945B
    eq_p = float(ws_dcf["C49"].value) / 1000.0
    eq_x = float(ws_dcf["D49"].value) / 1000.0

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    cats = ["PV of Explicit\n5Y UFCF", "PV of Terminal\nValue", "Implied\nEnterprise Value", "Net Debt, NCI\n& Affiliates", "Implied\nEquity Value"]
    xc = np.arange(len(cats))
    vals_p = [pv_fcf, pv_tv_p, pv_fcf + pv_tv_p, net_bridge, eq_p]
    vals_x = [pv_fcf, pv_tv_x, pv_fcf + pv_tv_x, net_bridge, eq_x]
    b1 = ax.bar(xc - 0.18, vals_p, 0.35, label=f"Perpetuity Growth (g=3.25% -> ${ws_dcf['C50'].value:.2f}/sh)", color=SKY)
    b2 = ax.bar(xc + 0.18, vals_x, 0.35, label=f"Exit Multiple (20.5x -> ${ws_dcf['D50'].value:.2f}/sh)", color=NAVY)
    ax.axhline(0, color="#333333", lw=0.9)
    for i in range(len(cats)):
        yp = vals_p[i] + (2.0 if vals_p[i] >= 0 else -4.5)
        yx = vals_x[i] + (2.0 if vals_x[i] >= 0 else -4.5)
        ax.text(xc[i] - 0.18, yp, f"${vals_p[i]:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=BLUE)
        ax.text(xc[i] + 0.18, yx, f"${vals_x[i]:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_xticks(xc)
    ax.set_xticklabels(cats, fontsize=9, fontweight="bold")
    ax.set_ylabel("Valuation ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(-14, 112)
    ax.set_title("Figure 29 — DCF Enterprise-to-Equity Value Bridge (Perpetuity vs. Exit Multiple)", fontweight="bold", fontsize=12.0, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_source(fig, "MCO_Financial_Model_2026-11-28.xlsx (DCF!B41:D50); Equity Bridge anchored on Q3 2026 10-Q.")
    plt.tight_layout()
    save_fig(fig, "chart_29_dcf_value_bridge.png")
    charts_meta.append(("chart_29_dcf_value_bridge.png", "Valuation Analysis", "DCF tab"))

    # -------------------------------------------------------------------------
    # Chart 31: Peer Multiples Comparison (EV / LTM EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    all_tks = peer_tks + ["MCO"]
    all_eve = peer_eve + [mco_eve]
    all_fpe = [float(ws_cm.cell(r, 14).value) for r in range(6, 13)] + [float(ws_cm.cell(20, 14).value)]
    med_eve = float(ws_cm.cell(16, 13).value)
    med_fpe = float(ws_cm.cell(16, 14).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.8))
    order1 = np.argsort(all_eve)[::-1]
    t1 = [all_tks[i] for i in order1]
    v1 = [all_eve[i] for i in order1]
    c1 = [AMBER if t == "MCO" else NAVY for t in t1]
    ax1.barh(np.arange(len(t1)), v1, color=c1, height=0.60)
    ax1.axvline(med_eve, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_eve:.1f}x")
    for i, v in enumerate(v1):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.8, fontweight="bold")
    ax1.set_yticks(np.arange(len(t1)))
    ax1.set_yticklabels(t1, fontweight="bold", fontsize=9.5)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 30)
    ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=9.5)
    ax1.set_title("EV / LTM EBITDA", fontweight="bold", fontsize=11)
    ax1.legend(loc="lower right", fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    order2 = np.argsort(all_fpe)[::-1]
    t2 = [all_tks[i] for i in order2]
    v2 = [all_fpe[i] for i in order2]
    c2 = [AMBER if t == "MCO" else BLUE for t in t2]
    ax2.barh(np.arange(len(t2)), v2, color=c2, height=0.60)
    ax2.axvline(med_fpe, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_fpe:.1f}x")
    for i, v in enumerate(v2):
        ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.8, fontweight="bold")
    ax2.set_yticks(np.arange(len(t2)))
    ax2.set_yticklabels(t2, fontweight="bold", fontsize=9.5)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 34)
    ax2.set_xlabel("Forward P/E (x)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Forward P/E (NTM)", fontweight="bold", fontsize=11)
    ax2.legend(loc="lower right", fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 31 — Trading Comparables Multiples Benchmark (MCO Highlighted in Amber)", fontweight="bold", fontsize=12.2, y=1.02)
    add_source(fig, "Yahoo Finance (Nov 27, 2026) & MCO_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")
    plt.tight_layout()
    save_fig(fig, "chart_31_peer_valuation_multiples.png")
    charts_meta.append(("chart_31_peer_valuation_multiples.png", "Valuation Analysis / Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # Chart 32 (CORE): Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "DCF — Perpetuity Growth\n(25% Wt | g=3.25%)",
        "DCF — Exit Multiple\n(35% Wt | 20.5x FY30E)",
        "Trading Comps\nEV/FY27E EBITDA (25% Wt)",
        "Trading Comps\nFwd P/E (15% Wt)",
        "Blended 12M Target\nRange (100% Wt)",
        "52-Week Trading Range\n(Reference — 0% Wt)",
    ]
    rows_ff = [7, 8, 9, 10, 12, 11]
    lows = [float(ws_val.cell(r, 3).value) for r in rows_ff]
    bases = [float(ws_val.cell(r, 4).value) for r in rows_ff]
    highs = [float(ws_val.cell(r, 5).value) for r in rows_ff]
    cur_px = float(ws_val["C15"].value)
    tgt_px = float(ws_val["C16"].value)

    fig, ax = plt.subplots(figsize=(9.2, 5.4))
    y_ff = np.arange(len(methods))
    ff_cols = [SKY, NAVY, BLUE, GREEN, AMBER, LGREY]
    for i, (lo, ba, hi, col) in enumerate(zip(lows, bases, highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.86, edgecolor="#333333", lw=0.6)
        ax.plot([ba], [i], marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lo - 6, i, f"${lo:.0f}", va="center", ha="right", fontsize=9.0, fontweight="bold", color="#222222")
        ax.text(hi + 6, i, f"${hi:.0f}", va="center", ha="left", fontsize=9.0, fontweight="bold", color="#222222")

    ax.axvline(cur_px, color=RED, ls="--", lw=1.9, label=f"Current Price: ${cur_px:.2f} (Nov 27, 2026)")
    ax.axvline(tgt_px, color="#000000", ls="-", lw=2.0, label=f"12M Target Price: ${tgt_px:.2f} (HOLD)")
    ax.set_yticks(y_ff)
    ax.set_yticklabels(methods, fontsize=9.2, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(240, 650)
    ax.set_xlabel("Implied Share Price ($)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 32 — Moody's Corporation (NYSE: MCO) Valuation Football Field", fontweight="bold", fontsize=12.5, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9.0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    add_source(fig, "MCO_Financial_Model_2026-11-28.xlsx (Valuation Summary tab); diamond markers denote methodology Base values.")
    plt.tight_layout()
    save_fig(fig, "chart_32_valuation_football_field.png")
    charts_meta.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core)", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # Verify all generated PNGs & write chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "MOODY'S CORPORATION (NYSE: MCO) — CHART INDEX (TASK 4)",
        "As of November 28, 2026 | Resolution: 300 DPI | Source: MCO_Financial_Model_2026-11-28.xlsx & SEC Filings",
        "=" * 95,
        f"Total Charts Generated: {len(charts_meta)}",
        "",
    ]
    for idx, (fname, sec, src) in enumerate(charts_meta, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        lines.append(f"{idx:02d}. {fname:46s} | {sec:36s} | {w_px}x{h_px}px ({kb:.0f} KB) | {src}")
        assert kb > 30, f"Chart {fname} suspiciously small ({kb:.1f} KB)"

    lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
        "- Customer Cohort Retention / LTV-CAC Waterfall: Moody's does not disclose vintage-level SaaS cohorts or CAC in SEC filings.",
        "- Precedent M&A Transactions Multiple Chart: Omitted because M&A is unlikely for MCO (assigned 0% weight in Valuation Summary).",
        "- Historical 5Y Rolling Multiple Bands: Omitted due to lack of historical consensus NTM EPS feed without subscription terminal.",
    ]
    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated & verified {len(charts_meta)} charts (300 DPI) + {idx_path}")
    for ln in lines[4:4 + len(charts_meta)]:
        print(" ", ln)


if __name__ == "__main__":
    main()
