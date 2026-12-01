#!/usr/bin/env python3
"""
Task 4 Chart Generator for Yum! Brands, Inc. (NYSE: YUM) Initiating Coverage
Generates 20 institutional-grade 300 DPI PNG charts directly from:
  - Recalculated Excel workbook: research/companies/YUM/models/YUM_Financial_Model_2026-11-30.xlsx
  - Verified Yahoo Finance CSVs: research/companies/YUM/data/*.csv
  - Primary SEC filing tables (FY2025 10-K, Q3 2026 10-Q, Q3 2026 Earnings Release)

Outputs 20 PNGs + chart_index.txt into research/companies/YUM/reports/charts/.
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns

REPO_ROOT = Path(__file__).resolve().parents[4]
YUM_DIR = REPO_ROOT / "research" / "companies" / "YUM"
DATA_DIR = YUM_DIR / "data"
XLSX_PATH = YUM_DIR / "models" / "YUM_Financial_Model_2026-11-30.xlsx"
CHART_DIR = YUM_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Blue/Navy/Slate/Teal Palette (Calibri / DejaVu Sans clean typography)
NAVY = "#1F4E79"
DARK_NAVY = "#102A43"
MED_BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2B7A78"
AMBER = "#D97706"
RED = "#C0392B"
GREEN = "#1E8449"
SLATE = "#64748B"
LIGHT_GRAY = "#E2E8F0"

plt.rcParams.update({
    "text.parse_math": False,
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#CBD5E1",
})

chart_log: list[tuple[str, str, str]] = []


def save_chart(fig, fname: str, title: str, source: str):
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=7.5, color="#475569", style="italic")
    fig.tight_layout(rect=[0, 0.03, 1, 0.96])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    chart_log.append((fname, title, source))
    print(f"  Generated {fname}")


def main():
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    summary = json.loads((DATA_DIR / "model_summary.json").read_text())

    # Helper to pull annual columns (B..E = FY22A..FY25A, G..K = FY26E..FY30E -> 9 annual years!)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]
    x_ann = np.arange(len(ann_lbls))

    def get_ann(ws, row):
        return np.array([float(ws.cell(row, c).value or 0.0) for c in ann_cols])

    # Load market CSVs
    yum_df = pd.read_csv(DATA_DIR / "yum_history_5y.csv", index_col=0, parse_dates=True)
    sp_df = pd.read_csv(DATA_DIR / "sp500_5y.csv", index_col=0, parse_dates=True)
    xly_df = pd.read_csv(DATA_DIR / "xly_5y.csv", index_col=0, parse_dates=True)
    for df in (yum_df, sp_df, xly_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)

    cur_px = float(ws_dcf["C7"].value)
    tgt_px = float(ws_val["C17"].value)

    # =========================================================================
    # CHART 01 (Figure 1 - Page 1 Tear Sheet): 2-Year Relative Performance
    # =========================================================================
    cutoff_2y = yum_df.index.max() - pd.Timedelta(days=730)
    y2 = yum_df[yum_df.index >= cutoff_2y]["Close"]
    s2 = sp_df[sp_df.index >= cutoff_2y]["Close"].reindex(y2.index, method="ffill")
    x2 = xly_df[xly_df.index >= cutoff_2y]["Close"].reindex(y2.index, method="ffill")
    y2_idx = y2 / y2.iloc[0] * 100
    s2_idx = s2 / s2.iloc[0] * 100
    x2_idx = x2 / x2.iloc[0] * 100

    fig, ax = plt.subplots(figsize=(7.6, 4.2))
    ax.plot(y2.index, y2_idx, color=NAVY, lw=2.3, label=f"YUM ({y2_idx.iloc[-1]-100:+.1f}%)")
    ax.plot(s2.index, s2_idx, color=SLATE, lw=1.6, ls="--", label=f"S&P 500 ({s2_idx.iloc[-1]-100:+.1f}%)")
    ax.plot(x2.index, x2_idx, color=LIGHT_BLUE, lw=1.6, ls=":", label=f"XLY Cons. Disc. ({x2_idx.iloc[-1]-100:+.1f}%)")
    ax.axhline(100, color="#94A3B8", lw=0.8)
    # Key 2026 annotations
    ph_dt = pd.Timestamp("2026-06-16")
    if ph_dt in y2.index or ph_dt <= y2.index.max():
        idx_ph = y2.index.get_indexer([ph_dt], method="nearest")[0]
        ax.annotate("Pizza Hut $2.7B\nSale Announced", xy=(y2.index[idx_ph], y2_idx.iloc[idx_ph]),
                    xytext=(y2.index[max(0, idx_ph-95)], y2_idx.iloc[idx_ph]+10),
                    arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.1), fontsize=8, fontweight="bold", color=TEAL)
    ax.set_title(f"YUM 2Y Relative Return vs. S&P 500 & XLY (Close ${cur_px:.2f} | PT ${tgt_px:.0f})", color=DARK_NAVY, fontsize=10.2)
    ax.set_ylabel("Indexed Total Price Return (Start = 100)")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left")
    save_chart(fig, "chart_01_stock_price_performance.png",
               "Yum! Brands 2-Year Stock Price Performance vs. S&P 500 & XLY",
               "Yahoo Finance daily closing prices through 2026-11-27; SEC Form 8-K filings.")

    # =========================================================================
    # CHART 02: 5-Year Stock Price with 50D / 200D MAs & Volume
    # =========================================================================
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 4.8), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ma50 = yum_df["Close"].rolling(50).mean()
    ma200 = yum_df["Close"].rolling(200).mean()
    ax1.plot(yum_df.index, yum_df["Close"], color=NAVY, lw=1.8, label="YUM Close")
    ax1.plot(yum_df.index, ma50, color=AMBER, lw=1.1, ls="--", label="50-Day MA")
    ax1.plot(yum_df.index, ma200, color=TEAL, lw=1.2, ls="-.", label="200-Day MA")
    ax1.axhline(tgt_px, color=RED, lw=1.2, ls=":", label=f"12M Target (${tgt_px:.0f})")
    ax1.set_title("Yum! Brands (NYSE: YUM) — 5-Year Share Price History & Technical Moving Averages", color=DARK_NAVY)
    ax1.set_ylabel("Share Price (USD)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", ncol=2)
    ax2.bar(yum_df.index, yum_df["Volume"] / 1e6, color=LIGHT_BLUE, alpha=0.65, width=2.0)
    ax2.set_ylabel("Vol (M)")
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    save_chart(fig, "chart_02_5y_stock_price_and_volume.png",
               "Yum! Brands 5-Year Share Price History, Moving Averages & Trading Volume",
               "Yahoo Finance daily market data (2021-11 to 2026-11-27).")

    # =========================================================================
    # CHART 03 (CORE PRIORITY): Revenue by Division — Stacked Area
    # =========================================================================
    kfc_rev = get_ann(ws_rev, 15)
    tb_rev = get_ann(ws_rev, 16)
    hab_rev = get_ann(ws_rev, 17)
    ph_rev = get_ann(ws_rev, 18)
    tot_rev = get_ann(ws_rev, 20)

    fig, ax = plt.subplots(figsize=(8.4, 4.7))
    ax.stackplot(x_ann, kfc_rev, tb_rev, hab_rev, ph_rev,
                 labels=["KFC Division", "Taco Bell Division", "Habit Burger & Grill", "Pizza Hut (Divested Sep 2026)"],
                 colors=[NAVY, MED_BLUE, TEAL, "#CBD5E1"], alpha=0.92)
    ax.axvline(3.5, color=DARK_NAVY, ls="--", lw=1.1)
    ax.text(3.6, tot_rev.max() * 1.03, "Forecast [ASSUMPTION] →\n(Post-Pizza Hut 'New Yum!')", fontsize=8.5, color=DARK_NAVY, fontweight="bold")
    for i, val in enumerate(tot_rev):
        ax.text(i, val + 180, f"${val:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, tot_rev.max() * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("GAAP Revenue ($ Millions)")
    ax.set_title("Consolidated GAAP Revenue by Operating Division (FY2022A–FY2030E)", color=DARK_NAVY)
    ax.legend(loc="upper left", ncol=2)
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
               "Consolidated GAAP Revenue by Operating Division (FY2022A–FY2030E)",
               "Yum! Brands FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
    # =========================================================================
    us_rev = get_ann(ws_rev, 36)
    cn_rev = get_ann(ws_rev, 37)
    intl_rev = get_ann(ws_rev, 38)

    fig, ax = plt.subplots(figsize=(8.4, 4.7))
    w = 0.62
    ax.bar(x_ann, us_rev, w, label="United States", color=NAVY)
    ax.bar(x_ann, intl_rev, w, bottom=us_rev, label="Other International (Europe, Asia, LatAm, UK, MEA, India)", color=MED_BLUE)
    ax.bar(x_ann, cn_rev, w, bottom=us_rev + intl_rev, label="Mainland China (Yum China 3% Royalties)", color=AMBER)
    ax.axvline(3.5, color=DARK_NAVY, ls="--", lw=1.0)
    for i, val in enumerate(tot_rev):
        ax.text(i, val + 140, f"${val:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
        us_pct = us_rev[i] / val * 100
        ax.text(i, us_rev[i] / 2, f"{us_pct:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, tot_rev.max() * 1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("GAAP Revenue ($ Millions)")
    ax.set_title("Consolidated GAAP Revenue by Geography — ASC 606 Disaggregation (FY2022A–FY2030E)", color=DARK_NAVY)
    ax.legend(loc="upper left")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png",
               "Consolidated GAAP Revenue by Geography (FY2022A–FY2030E)",
               "Yum! Brands FY2023–FY2025 Form 10-K Note 6, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 05: Revenue Stream Disaggregation (Separating Ad Pass-Throughs)
    # =========================================================================
    co_rev = get_ann(ws_rev, 26)
    fr_rev = get_ann(ws_rev, 27)
    ad_rev = get_ann(ws_rev, 28)
    ex_ad = get_ann(ws_rev, 30)

    fig, ax = plt.subplots(figsize=(8.4, 4.7))
    ax.bar(x_ann, fr_rev, w, label="Franchise & Property Revenues (~96% Gross Margin)", color=NAVY)
    ax.bar(x_ann, co_rev, w, bottom=fr_rev, label="Company Restaurant Sales (~15–18% Margin)", color=LIGHT_BLUE)
    ax.bar(x_ann, ad_rev, w, bottom=fr_rev + co_rev, label="Franchise Ad Contributions (Zero-Margin Pass-Through)", color="#CBD5E1")
    ax.plot(x_ann, ex_ad, color=AMBER, marker="o", lw=2.2, label="Core Revenue Ex-Advertising Pass-Throughs")
    for i, val in enumerate(ex_ad):
        ax.text(i, val + 150, f"${val:,.0f}", ha="center", va="bottom", fontsize=7.8, color="#B45309", fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, tot_rev.max() * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("USD Millions")
    ax.set_title("GAAP Revenue Streams: Separating High-Margin Royalties from Ad Pass-Throughs", color=DARK_NAVY)
    ax.legend(loc="upper left", ncol=2)
    save_chart(fig, "chart_05_revenue_stream_mix.png",
               "Revenue Stream Breakdown & Core Revenue Ex-Advertising Pass-Throughs",
               "Yum! Brands SEC Form 10-Ks/10-Q and internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 06: Global Restaurant Unit Count Evolution (Pizza Hut Reset -> Core Growth)
    # =========================================================================
    kfc_u = get_ann(ws_rev, 6) / 1000.0
    tb_u = get_ann(ws_rev, 7) / 1000.0
    hab_u = get_ann(ws_rev, 8) / 1000.0
    ph_u = get_ann(ws_rev, 9) / 1000.0
    core_u = get_ann(ws_rev, 11) / 1000.0

    fig, ax = plt.subplots(figsize=(8.4, 4.7))
    ax.bar(x_ann, kfc_u, w, label="KFC Division", color=NAVY)
    ax.bar(x_ann, tb_u, w, bottom=kfc_u, label="Taco Bell Division", color=MED_BLUE)
    ax.bar(x_ann, hab_u, w, bottom=kfc_u + tb_u, label="Habit Burger & Grill", color=TEAL)
    ax.bar(x_ann, ph_u, w, bottom=kfc_u + tb_u + hab_u, label="Pizza Hut (Divested Sep 2026)", color="#CBD5E1")
    ax.plot(x_ann, core_u, color=AMBER, marker="s", lw=2.2, label="Core Ex-Pizza Hut Units ('New Yum!')")
    for i in range(len(ann_lbls)):
        top = kfc_u[i] + tb_u[i] + hab_u[i] + ph_u[i]
        ax.text(i, top + 1.2, f"{top:.1f}k", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, 74)
    ax.set_ylabel("System Restaurants (Thousands)")
    ax.set_title("Global Restaurant Footprint: Pizza Hut Divestiture & Core Ex-PH Expansion", color=DARK_NAVY)
    ax.legend(loc="upper right", ncol=2)
    save_chart(fig, "chart_06_global_unit_count_evolution.png",
               "Global System Restaurant Count Evolution by Division (FY2022A–FY2030E)",
               "Yum! Brands FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 07: KFC Top 11 Global Markets — System Sales Share & Q3/YTD 2026 Growth
    # =========================================================================
    markets = ["China\n(26%)", "Europe\n(13%)", "U.S.\n(12%)", "Asia ex-CN\n(12%)", "LatAm\n(8%)",
               "Australia\n(7%)", "U.K.\n(7%)", "MEA/Turkey\n(6%)", "Africa\n(5%)", "Canada\n(2%)", "India\n(2%)"]
    q3_gr = [3, 2, -6, 12, 11, 5, 7, 25, 8, 0, 20]
    ytd_gr = [5, 1, -3, 11, 11, 4, 8, 21, 7, -1, 17]
    xm = np.arange(len(markets))
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(xm - 0.18, q3_gr, 0.36, label="Q3 2026 Ex-FX System Sales Growth (%)", color=NAVY)
    ax.bar(xm + 0.18, ytd_gr, 0.36, label="YTD 9M 2026 Ex-FX System Sales Growth (%)", color=LIGHT_BLUE)
    ax.axhline(0, color=DARK_NAVY, lw=0.9)
    for i, (q, y) in enumerate(zip(q3_gr, ytd_gr)):
        ax.text(i - 0.18, q + (0.7 if q >= 0 else -1.5), f"{q:+d}%", ha="center", fontsize=7.2, fontweight="bold", color=NAVY if q >= 0 else RED)
    ax.set_xticks(xm)
    ax.set_xticklabels(markets, fontsize=8)
    ax.set_ylim(-10, 30)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylabel("System Sales Growth Ex-FX (%)")
    ax.set_title("KFC Division: Q3 & YTD 2026 Ex-FX System Sales Growth Across Top 11 Markets", color=DARK_NAVY)
    ax.legend(loc="upper left")
    save_chart(fig, "chart_07_kfc_global_markets_growth.png",
               "KFC Division Ex-FX System Sales Growth Across Top 11 Global Markets (Q3 & 9M 2026)",
               "Yum! Brands Q3 2026 Form 8-K Earnings Release (filed 2026-11-03); market share reflects FY2025.")

    # =========================================================================
    # CHART 08: Taco Bell Crown Jewel — SSS Trajectory (incl. Cyclospora Dip & Rebound) & Margin
    # =========================================================================
    tb_p = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q2 2026A", "Q3 2026A\n(Cyclospora)", "Q4-to-Date\n(Trailing 4W)"]
    tb_sss = [8.0, 5.0, 4.0, 7.0, 7.0, -4.0, 3.0]
    tb_mgn = [23.6, 23.7, 24.4, 24.2, 24.8, 20.2, 22.5]  # Q4 mid of CFO 21.5-23.5% guide
    xtb = np.arange(len(tb_p))

    fig, ax1 = plt.subplots(figsize=(8.4, 4.6))
    bar_cols = [NAVY if v >= 0 else RED for v in tb_sss]
    bar_cols[-1] = TEAL
    ax1.bar(xtb, tb_sss, 0.52, color=bar_cols, alpha=0.88, label="Taco Bell Same-Store Sales Growth (%)")
    ax1.axhline(0, color=DARK_NAVY, lw=0.9)
    for i, v in enumerate(tb_sss):
        ax1.text(i, v + (0.35 if v >= 0 else -0.85), f"{v:+.0f}%", ha="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY if v >= 0 else RED)
    ax1.set_ylim(-7, 11)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax1.set_ylabel("Same-Store Sales Growth (%)", color=NAVY)
    ax1.set_xticks(xtb)
    ax1.set_xticklabels(tb_p, fontsize=8.5)

    ax2 = ax1.twinx()
    ax2.plot(xtb, tb_mgn, color=AMBER, marker="o", lw=2.3, label="Company Restaurant Margin (%)")
    for i, m in enumerate(tb_mgn):
        ax2.text(i, m + 0.5, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#B45309")
    ax2.set_ylim(15, 29)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.set_ylabel("Company-Owned Restaurant Margin (%)", color="#B45309")
    ax2.grid(False)
    ax1.set_title("Taco Bell Division: Same-Store Sales Recovery & Best-in-Class Restaurant Margins", color=DARK_NAVY)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower left")
    save_chart(fig, "chart_08_taco_bell_margin_and_sss.png",
               "Taco Bell Division Same-Store Sales & Company Restaurant Margin Trajectory",
               "Yum! Brands FY2023–FY2025 10-Ks, Q2/Q3 2026 Earnings Releases, & Q3 2026 Call Q4 Guidance (2026-11-03).")

    # =========================================================================
    # CHART 09: Byte by Yum! Digital Sales Mix & Taco Bell Voice AI Expansion
    # =========================================================================
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.3))
    dig_yrs = ["FY2020", "FY2022", "FY2024", "Q2 2026\n(Ex-PH)", "Q3 2026\n(Ex-PH)"]
    dig_mix = [32, 43, 51, 61, 64]
    ax1.bar(dig_yrs, dig_mix, color=[SLATE, LIGHT_BLUE, MED_BLUE, TEAL, NAVY], width=0.55)
    for i, v in enumerate(dig_mix):
        ax1.text(i, v + 1.5, f"{v}%", ha="center", fontweight="bold", fontsize=9, color=DARK_NAVY)
    ax1.set_ylim(0, 78)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax1.set_title("Digital System Sales Mix (%)", color=DARK_NAVY, fontsize=11)
    ax1.set_ylabel("Digital % of System Sales")

    vai_lbls = ["YE 2024", "Q3 2026\n(Actual)", "YE 2026E\n(Guided)", "FY2028E\n[ASSUMPTION]"]
    vai_cnt = [400, 900, 1500, 3500]
    ax2.bar(vai_lbls, vai_cnt, color=[LIGHT_BLUE, MED_BLUE, TEAL, NAVY], width=0.52)
    for i, v in enumerate(vai_cnt):
        ax2.text(i, v + 90, f"{v:,}", ha="center", fontweight="bold", fontsize=9, color=DARK_NAVY)
    ax2.set_ylim(0, 4100)
    ax2.set_title("Taco Bell Voice AI Drive-Thru Rollout", color=DARK_NAVY, fontsize=11)
    ax2.set_ylabel("Deployed Restaurants")
    ax2.annotate("+1.5% Sales Lift\n+6% Satisfaction", xy=(1, 900), xytext=(0.2, 2700),
                 arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.2), fontsize=8.5, fontweight="bold", color="#B45309",
                 bbox=dict(boxstyle="round,pad=0.3", fc="#FEF3C7", ec=AMBER))
    fig.suptitle("Byte by Yum! Technology Moat: Digital Mix & Voice AI Commercial Traction", fontsize=12.5, fontweight="bold", color=DARK_NAVY)
    save_chart(fig, "chart_09_digital_and_byte_by_yum.png",
               "Byte by Yum! Digital System Sales Mix & Taco Bell Voice AI Rollout",
               "Yum! Brands Form 8-K Earnings Releases (2025-03-31, 2026-07-30, 2026-11-03), Q3 2026 Call, & [ASSUMPTION].")

    # =========================================================================
    # CHART 10: Core Operating Income (Ex-PH Gain) & Core EBIT Margin
    # =========================================================================
    cebit = get_ann(ws_is, 23)
    cebit_mgn = get_ann(ws_is, 24) * 100
    cebda = get_ann(ws_is, 48)

    fig, ax1 = plt.subplots(figsize=(8.4, 4.7))
    ax1.bar(x_ann - 0.18, cebit, 0.36, label="Core Operating Income Ex-PH Gain ($M)", color=NAVY)
    ax1.bar(x_ann + 0.18, cebda, 0.36, label="Core EBITDA Ex-PH Gain ($M; SBC Exp.)", color=LIGHT_BLUE)
    ax1.axvline(3.5, color=DARK_NAVY, ls="--", lw=1.0)
    for i, v in enumerate(cebit):
        ax1.text(i - 0.18, v + 60, f"${v:,.0f}", ha="center", fontsize=7.5, fontweight="bold", color=DARK_NAVY)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, cebda.max() * 1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("USD Millions", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(x_ann, cebit_mgn, color=AMBER, marker="o", lw=2.3, label="Core EBIT Margin (%)")
    for i, m in enumerate(cebit_mgn):
        ax2.text(i, m + 0.7, f"{m:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color="#B45309")
    ax2.set_ylim(24, 41)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.set_ylabel("Core Operating Margin (%)", color="#B45309")
    ax2.grid(False)
    ax1.set_title("Core Operating Profit, Core EBITDA (SBC Expensed) & Margin Expansion (FY22A–FY30E)", color=DARK_NAVY)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left")
    save_chart(fig, "chart_10_core_ebit_and_margin_trajectory.png",
               "Core Operating Income, Core EBITDA & Margin Trajectory (FY2022A–FY2030E)",
               "Yum! Brands SEC Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 11: Operating Cost Structure & Post-Pizza Hut G&A Leverage
    # =========================================================================
    ga_abs = get_ann(ws_is, 14)
    ga_pct = ga_abs / tot_rev * 100
    co_mgn = get_ann(ws_is, 51) * 100

    fig, ax1 = plt.subplots(figsize=(8.4, 4.6))
    ax1.bar(x_ann, ga_abs, 0.52, color=MED_BLUE, alpha=0.85, label="GAAP G&A Expenses ($M, incl. SBC)")
    ax1.axvline(3.5, color=DARK_NAVY, ls="--", lw=1.0)
    for i, v in enumerate(ga_abs):
        ax1.text(i, v + 22, f"${v:,.0f}", ha="center", fontsize=7.8, fontweight="bold", color=DARK_NAVY)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, ga_abs.max() * 1.25)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylabel("G&A Expenses ($M)", color=MED_BLUE)

    ax2 = ax1.twinx()
    ax2.plot(x_ann, ga_pct, color=RED, marker="s", lw=2.2, label="G&A % of Total Revenue")
    ax2.plot(x_ann, co_mgn, color=GREEN, marker="o", lw=2.2, label="Company Restaurant Margin (%)")
    for i, (g, cm) in enumerate(zip(ga_pct, co_mgn)):
        ax2.text(i, g - 1.1, f"{g:.1f}%", ha="center", fontsize=7.5, color=RED, fontweight="bold")
        ax2.text(i, cm + 0.5, f"{cm:.1f}%", ha="center", fontsize=7.5, color=GREEN, fontweight="bold")
    ax2.set_ylim(10, 22)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.set_ylabel("Ratio / Margin (%)", color=DARK_NAVY)
    ax2.grid(False)
    ax1.set_title("Post-Pizza Hut Operating Leverage: G&A Discipline & Company Store Margin Recovery", color=DARK_NAVY)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right")
    save_chart(fig, "chart_11_ga_leverage_and_cost_structure.png",
               "Post-Pizza Hut G&A Operating Leverage & Company Restaurant Margin Trajectory",
               "Yum! Brands SEC Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 12: Core Diluted EPS & Dividend Per Share Compounding
    # =========================================================================
    ceps = get_ann(ws_is, 52)
    dps = get_ann(ws_is, 38)

    fig, ax1 = plt.subplots(figsize=(8.4, 4.6))
    ax1.bar(x_ann - 0.18, ceps, 0.36, color=NAVY, label="Core Diluted EPS Ex-PH Gain ($)")
    ax1.bar(x_ann + 0.18, dps, 0.36, color=TEAL, label="Dividends Declared Per Share ($)")
    ax1.axvline(3.5, color=DARK_NAVY, ls="--", lw=1.0)
    for i, (e, d) in enumerate(zip(ceps, dps)):
        ax1.text(i - 0.18, e + 0.15, f"${e:.2f}", ha="center", fontsize=7.6, fontweight="bold", color=DARK_NAVY)
        ax1.text(i + 0.18, d + 0.12, f"${d:.2f}", ha="center", fontsize=7.2, color=TEAL, fontweight="bold")
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, ceps.max() * 1.2)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax1.set_ylabel("USD Per Share")
    ax1.set_title("Core Diluted EPS (Ex-Pizza Hut Gain) & Dividend Per Share Compounding (FY22A–FY30E)", color=DARK_NAVY)
    ax1.legend(loc="upper left")
    save_chart(fig, "chart_12_eps_and_dividend_compounding.png",
               "Core Diluted EPS & Annual Dividend Per Share Compounding (FY2022A–FY2030E)",
               "Yum! Brands SEC Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 13: Levered FCF vs. Total Shareholder Capital Returns (Buybacks + Dividends)
    # =========================================================================
    fcf = get_ann(ws_cf, 30)
    buybacks = np.abs(get_ann(ws_cf, 24))
    divs = np.abs(get_ann(ws_cf, 25))
    tot_ret = buybacks + divs

    fig, ax = plt.subplots(figsize=(8.4, 4.7))
    ax.bar(x_ann - 0.18, fcf, 0.36, color=NAVY, label="Levered Free Cash Flow (CFO - CapEx)")
    ax.bar(x_ann + 0.18, divs, 0.36, color=TEAL, label="Dividends Paid")
    ax.bar(x_ann + 0.18, buybacks, 0.36, bottom=divs, color=LIGHT_BLUE, label="Share Repurchases")
    ax.axvline(3.5, color=DARK_NAVY, ls="--", lw=1.0)
    for i, (f, tr) in enumerate(zip(fcf, tot_ret)):
        ax.text(i - 0.18, f + 45, f"${f:,.0f}", ha="center", fontsize=7.3, fontweight="bold", color=DARK_NAVY)
        ax.text(i + 0.18, tr + 45, f"${tr:,.0f}", ha="center", fontsize=7.3, fontweight="bold", color=MED_BLUE)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, max(fcf.max(), tot_ret.max()) * 1.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("USD Millions")
    ax.set_title("Free Cash Flow Generation vs. Shareholder Capital Returns (FY2022A–FY2030E)", color=DARK_NAVY)
    ax.legend(loc="upper left", ncol=3)
    save_chart(fig, "chart_13_fcf_and_capital_returns.png",
               "Levered Free Cash Flow vs. Dividends and Share Repurchases (FY2022A–FY2030E)",
               "Yum! Brands SEC Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 14: Debt Maturity Wall (Q3 2026 Principal Schedule) & Cash Cushion
    # =========================================================================
    mat_yrs = ["2026\n(Q4)", "2027", "2028", "2029", "2030", "2031", "2032", "2037+", "Q3 2026\nUnrest. Cash"]
    sec_m = [0, 884, 595, 590, 1000, 737, 500, 0, 0]
    cred_m = [7, 34, 1424, 438, 0, 0, 0, 0, 0]
    sub_m = [0, 750, 0, 0, 0, 0, 0, 0, 0]
    yum_m = [0, 0, 0, 0, 800, 1050, 2100, 600, 0]
    cash_m = [0, 0, 0, 0, 0, 0, 0, 0, 2108]
    xm_d = np.arange(len(mat_yrs))

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(xm_d, sec_m, 0.58, label="Taco Bell Securitization Notes ($4,306M)", color=NAVY)
    ax.bar(xm_d, cred_m, 0.58, bottom=sec_m, label="Term Loans A & B ($1,902M)", color=MED_BLUE)
    ax.bar(xm_d, sub_m, 0.58, bottom=np.array(sec_m)+np.array(cred_m), label="Subsidiary Senior Unsecured Notes ($750M)", color=AMBER)
    ax.bar(xm_d, yum_m, 0.58, bottom=np.array(sec_m)+np.array(cred_m)+np.array(sub_m), label="YUM Senior Unsecured Notes ($4,550M)", color=LIGHT_BLUE)
    ax.bar(xm_d, cash_m, 0.58, label="Q3 2026 Unrestricted Cash ($2,108M)", color=GREEN)
    totals_d = np.array(sec_m)+np.array(cred_m)+np.array(sub_m)+np.array(yum_m)+np.array(cash_m)
    for i, t in enumerate(totals_d):
        if t > 0:
            ax.text(i, t + 55, f"${t:,.0f}", ha="center", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(xm_d)
    ax.set_xticklabels(mat_yrs, fontsize=8.5)
    ax.set_ylim(0, 3100)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylabel("Principal Amount ($ Millions)")
    ax.set_title("Gross Financial Debt Maturity Wall ($11.5B Principal) vs. Q3 2026 Cash Cushion", color=DARK_NAVY)
    ax.legend(loc="upper left", ncol=2, fontsize=8)
    save_chart(fig, "chart_14_debt_maturity_wall_and_stack.png",
               "Financial Debt Maturity Schedule ($11.5B Principal) vs. Unrestricted Cash Cushion",
               "Yum! Brands Q3 2026 Form 10-Q Note 9 & Liquidity Table (as of September 30, 2026; excl. $144M finance leases).")

    # =========================================================================
    # CHART 15: Net Financial Debt, Leverage Ratio & Interest Coverage
    # =========================================================================
    nd_ann = get_ann(ws_bs, 35)
    nd_eb = get_ann(ws_bs, 38)
    ic_ann = get_ann(ws_bs, 39)

    fig, ax1 = plt.subplots(figsize=(8.4, 4.6))
    ax1.bar(x_ann, nd_ann / 1000.0, 0.52, color=PALE_BLUE, edgecolor=NAVY, lw=1.0, label="Net Financial Debt ($B)")
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_lbls)
    ax1.set_ylim(0, 15.0)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax1.set_ylabel("Net Financial Debt ($ Billions)", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(x_ann, nd_eb, color=NAVY, marker="o", lw=2.3, label="Net Financial Debt / Core EBITDA (x)")
    ax2.plot(x_ann, ic_ann, color=TEAL, marker="s", lw=2.2, label="Core EBITDA / Net Interest Coverage (x)")
    ax2.axhline(5.0, color=RED, ls="--", lw=1.2, label="Credit Agreement Max Leverage Covenant (5.0x)")
    for i, v in enumerate(nd_eb):
        ax2.text(i, v - 0.35, f"{v:.2f}x", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.set_ylim(1.5, 8.2)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
    ax2.set_ylabel("Credit Multiple (x)", color=DARK_NAVY)
    ax2.grid(False)
    ax1.set_title("De-Leveraging & Credit Coverage Profile Post-Pizza Hut Divestiture (FY22A–FY30E)", color=DARK_NAVY)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", ncol=2, fontsize=8)
    save_chart(fig, "chart_15_leverage_and_coverage_profile.png",
               "Net Financial Debt, Leverage Ratio & Interest Coverage Profile (FY2022A–FY2030E)",
               "Yum! Brands SEC Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # CHART 16: Bear / Base / Bull Scenario Comparison
    # =========================================================================
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_rev30 = [summary["scenarios"]["BEAR"]["rev30"], summary["annual"]["FY2030E"]["rev"], summary["scenarios"]["BULL"]["rev30"]]
    sc_eb30 = [summary["scenarios"]["BEAR"]["ebitda30"], summary["annual"]["FY2030E"]["core_ebitda"], summary["scenarios"]["BULL"]["ebitda30"]]
    sc_px = [summary["scenarios"]["BEAR"]["blended"], summary["headline"]["target_raw"], summary["scenarios"]["BULL"]["blended"]]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.4))
    xs = np.arange(3)
    ax1.bar(xs - 0.18, sc_rev30, 0.36, color=NAVY, label="FY2030E Revenue ($M)")
    ax1.bar(xs + 0.18, sc_eb30, 0.36, color=TEAL, label="FY2030E Core EBITDA ($M)")
    for i, (r3, e3) in enumerate(zip(sc_rev30, sc_eb30)):
        ax1.text(i - 0.18, r3 + 200, f"${r3:,.0f}", ha="center", fontsize=8, fontweight="bold", color=DARK_NAVY)
        ax1.text(i + 0.18, e3 + 200, f"${e3:,.0f}", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_names)
    ax1.set_ylim(0, 13000)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("FY2030E Revenue & Core EBITDA ($M)", color=DARK_NAVY, fontsize=11)
    ax1.legend(loc="upper left")

    b_cols = [RED, NAVY, GREEN]
    ax2.bar(xs, sc_px, 0.5, color=b_cols, alpha=0.9)
    ax2.axhline(cur_px, color=AMBER, ls="--", lw=1.6, label=f"Current Price (${cur_px:.2f})")
    for i, p in enumerate(sc_px):
        pct = (p / cur_px - 1) * 100
        ax2.text(i, p + 4, f"${p:.2f}\n({pct:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=b_cols[i])
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sc_names)
    ax2.set_ylim(0, 235)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("Implied Share Price by Scenario ($/sh)", color=DARK_NAVY, fontsize=11)
    ax2.legend(loc="upper left")
    fig.suptitle("Bear / Base / Bull Scenario Output Comparison (Prob-Wt Expected: $162.41)", fontsize=12.5, fontweight="bold", color=DARK_NAVY)
    save_chart(fig, "chart_16_scenario_comparison_rev_ebitda.png",
               "Bear / Base / Bull Scenario Financial & Implied Share Price Comparison",
               "Yum! Brands internal draft financial model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")

    # =========================================================================
    # CHART 17: Peer Benchmarking Scatter — EV/LTM EBITDA vs. EBITDA Margin
    # =========================================================================
    p_tkrs, p_mgn, p_eveb, p_fpe = [], [], [], []
    for r in range(6, 14):
        p_tkrs.append(ws_cmp.cell(r, 2).value)
        p_mgn.append(float(ws_cmp.cell(r, 9).value) * 100)
        p_eveb.append(float(ws_cmp.cell(r, 11).value))
        p_fpe.append(float(ws_cmp.cell(r, 12).value))
    yum_mgn = float(ws_cmp.cell(21, 9).value) * 100
    yum_eveb = float(ws_cmp.cell(21, 11).value)
    yum_fpe = float(ws_cmp.cell(21, 12).value)
    med_eveb = float(ws_cmp.cell(17, 11).value)
    med_mgn = float(ws_cmp.cell(17, 9).value) * 100

    fig, ax = plt.subplots(figsize=(8.2, 4.7))
    ax.scatter(p_mgn, p_eveb, s=90, color=MED_BLUE, alpha=0.85, edgecolors=DARK_NAVY, label="Global QSR Peers (N=8)")
    ax.scatter([yum_mgn], [yum_eveb], s=180, color=RED, marker="*", edgecolors=DARK_NAVY, zorder=5, label=f"YUM ({yum_mgn:.1f}% Mgn, {yum_eveb:.1f}x)")
    for t, m, e in zip(p_tkrs, p_mgn, p_eveb):
        ax.annotate(t, (m, e), xytext=(6, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
    ax.annotate("YUM", (yum_mgn, yum_eveb), xytext=(8, 4), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
    ax.axhline(med_eveb, color=SLATE, ls="--", lw=1.0, label=f"Peer Median EV/EBITDA ({med_eveb:.1f}x)")
    ax.axvline(med_mgn, color=LIGHT_BLUE, ls=":", lw=1.0, label=f"Peer Median Margin ({med_mgn:.1f}%)")
    ax.set_xlabel("LTM EBITDA Margin (%)")
    ax.set_ylabel("EV / LTM EBITDA (Financial-Debt Basis, x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter())
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(10, 60)
    ax.set_ylim(6, 27)
    ax.set_title("Global QSR Peer Benchmarking: Valuation Multiple vs. Profitability Margin", color=DARK_NAVY)
    ax.legend(loc="lower right", fontsize=8)
    save_chart(fig, "chart_17_peer_ev_ebitda_vs_margin.png",
               "Global QSR Peer Benchmarking: EV/LTM EBITDA vs. EBITDA Margin",
               "Yahoo Finance market data (2026-11-27), latest Q3 2026 filings (financial-debt EV excl. ASC 842 leases).")

    # =========================================================================
    # CHART 18: Peer Multiples Bar Comparison (EV/EBITDA & Forward P/E)
    # =========================================================================
    all_tkrs = ["YUM"] + p_tkrs
    all_eveb = [yum_eveb] + p_eveb
    all_fpe = [yum_fpe] + p_fpe
    xp = np.arange(len(all_tkrs))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.4))
    cols_bar = [RED] + [NAVY] * len(p_tkrs)
    ax1.bar(xp, all_eveb, color=cols_bar, width=0.6)
    ax1.axhline(med_eveb, color=AMBER, ls="--", lw=1.4, label=f"Peer Med: {med_eveb:.1f}x")
    for i, v in enumerate(all_eveb):
        ax1.text(i, v + 0.4, f"{v:.1f}x", ha="center", fontsize=7.5, fontweight="bold", color=RED if i == 0 else DARK_NAVY)
    ax1.set_xticks(xp)
    ax1.set_xticklabels(all_tkrs, fontsize=8.5)
    ax1.set_ylim(0, 28)
    ax1.set_title("EV / LTM EBITDA (Fin.-Debt Basis)", color=DARK_NAVY, fontsize=11)
    ax1.legend(loc="upper right")

    med_fpe = float(ws_cmp.cell(17, 12).value)
    ax2.bar(xp, all_fpe, color=[RED] + [MED_BLUE] * len(p_tkrs), width=0.6)
    ax2.axhline(med_fpe, color=AMBER, ls="--", lw=1.4, label=f"Peer Med: {med_fpe:.1f}x")
    for i, v in enumerate(all_fpe):
        ax2.text(i, v + 0.5, f"{v:.1f}x", ha="center", fontsize=7.5, fontweight="bold", color=RED if i == 0 else DARK_NAVY)
    ax2.set_xticks(xp)
    ax2.set_xticklabels(all_tkrs, fontsize=8.5)
    ax2.set_ylim(0, 36)
    ax2.set_title("Forward P / E (NTM / FY27E)", color=DARK_NAVY, fontsize=11)
    ax2.legend(loc="upper right")
    fig.suptitle("Global QSR & Franchised Restaurant Valuation Multiples Comparison (As of 2026-11-27)", fontsize=12, fontweight="bold", color=DARK_NAVY)
    save_chart(fig, "chart_18_peer_multiples_comparison.png",
               "Comparable Companies Valuation Multiples: EV/LTM EBITDA & Forward P/E",
               "Yahoo Finance market data (2026-11-27) & Yum! Brands internal draft model (`Comparable Companies` tab).")

    # =========================================================================
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
    # =========================================================================
    g_vals = [float(ws_dcf.cell(69, c).value) * 100 for c in range(3, 8)]
    w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(70, 75)]
    grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(70, 75)])

    fig, ax = plt.subplots(figsize=(7.8, 4.9))
    sns.heatmap(grid, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
                xticklabels=[f"{g:.2f}%" for g in g_vals],
                yticklabels=[f"{w:.2f}%" for w in w_vals],
                linewidths=1.0, linecolor="white", cbar_kws={"label": "Implied Share Price ($)"}, ax=ax,
                annot_kws={"size": 9.5, "weight": "bold"})
    # Highlight Base Center Cell (2, 2)
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=DARK_NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold")
    ax.set_title(f"DCF Valuation Sensitivity Matrix: WACC × Terminal Growth (Base: ${grid[2,2]:.2f} | Cur: ${cur_px:.2f})", color=DARK_NAVY)
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
               "DCF 2-Way Sensitivity Heatmap: Implied Share Price ($/sh) by WACC & Terminal Growth",
               "Yum! Brands internal draft model (`DCF` tab live SUMPRODUCT grid; EOY t=5.0, SBC expensed) [ASSUMPTION].")

    # =========================================================================
    # CHART 32 (CORE PRIORITY): Institutional Valuation Football Field
    # =========================================================================
    ff_labels = [
        "52-Week Trading Range\n(Market Reference)",
        "Forward P/E Comps\n(22.0x–27.0x FY27E EPS)",
        "EV / Core EBITDA Comps\n(17.5x–20.5x FY27E)",
        "DCF Exit Multiple\n(15.5x–17.5x FY30E)",
        "DCF Perpetuity Growth\n(WACC ±50bps, g ±25bps)",
        "Blended 12M Target Range\n(60% DCF / 40% Comps)",
    ]
    ff_rows = [11, 10, 9, 8, 6, 12]
    lows = [float(ws_val.cell(r, 2).value) for r in ff_rows]
    bases = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    highs = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    y_pos = np.arange(len(ff_labels))

    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    bar_colors = [SLATE, LIGHT_BLUE, MED_BLUE, TEAL, NAVY, "#0F4C81"]
    for i in range(len(ff_labels)):
        width = highs[i] - lows[i]
        ax.barh(y_pos[i], width, left=lows[i], height=0.52, color=bar_colors[i], alpha=0.88, edgecolor=DARK_NAVY, lw=0.8)
        ax.plot(bases[i], y_pos[i], "o", color="white", markeredgecolor=DARK_NAVY, markersize=6.5, zorder=5)
        ax.text(lows[i] - 2.0, y_pos[i], f"${lows[i]:.0f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
        ax.text(highs[i] + 2.0, y_pos[i], f"${highs[i]:.0f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color=DARK_NAVY)

    ax.axvline(cur_px, color=RED, ls="--", lw=1.8, label=f"Current Share Price: ${cur_px:.2f}")
    ax.axvline(tgt_px, color=GREEN, ls="-", lw=2.0, label=f"12M Price Target: ${tgt_px:.2f} (Hold)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_labels, fontsize=8.8)
    ax.set_xlim(115, 232)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Equity Value Per Share (USD)")
    ax.set_title("Yum! Brands (NYSE: YUM) — Valuation Football Field Summary ($/Share)", color=DARK_NAVY)
    ax.legend(loc="lower right")
    save_chart(fig, "chart_32_valuation_football_field.png",
               "Valuation Football Field Summary Across DCF, Comps & Market Reference Ranges",
               "Yum! Brands internal draft model (`Valuation Summary` tab) & Yahoo Finance (2026-11-27) [ASSUMPTION].")

    # Write chart_index.txt
    idx_lines = [
        "YUM! BRANDS, INC. (NYSE: YUM) — CHART INDEX (TASK 4 DELIVERABLE)",
        "Report Date: 2026-11-30 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 95,
        f"Total Charts Generated: {len(chart_log)} (including all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for i, (fn, title, src) in enumerate(chart_log, start=1):
        idx_lines.append(f"Figure {i:02d} | {fn}")
        idx_lines.append(f"          Title : {title}")
        idx_lines.append(f"          Source: {src}")
        idx_lines.append("")
    idx_lines.extend([
        "=" * 95,
        "OMISSIONS LOG (No-Fabrication Policy):",
        "- Undisclosed customer cohort LTV/CAC and private franchisee-level store P&Ls are omitted because Yum! Brands does not disclose granular customer cohorts in SEC filings.",
        "- Precedent M&A valuation bar is omitted from the Football Field because Yum! Brands is a $45B acquirer/divestor with no near-term takeover catalyst (0% target weight).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
    print(f"\nSuccessfully generated {len(chart_log)} charts and chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
