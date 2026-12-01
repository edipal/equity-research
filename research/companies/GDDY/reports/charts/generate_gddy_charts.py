#!/usr/bin/env python3
"""
GoDaddy Inc. (NYSE: GDDY) — Institutional Chart Generation Suite (Task 4).
Generates 24 publication-grade 300 DPI PNG charts directly from the LibreOffice-recalculated
GDDY_Financial_Model_2026-11-30.xlsx and verified yfinance market history, plus chart_index.txt.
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
from openpyxl import load_workbook
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[5]
MODEL_PATH = REPO_ROOT / "research/companies/GDDY/models/GDDY_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/GDDY/data"
OUT_DIR = REPO_ROOT / "research/companies/GDDY/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Theme
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALEBLUE = "#BDD7EE"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK = "#262626"
GOLD = "#BF9000"


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main() -> None:
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    md = json.loads((DATA_DIR / "market_data_2026-11-30.json").read_text())

    # Annual columns only (exclude LTM col G=7 for clean annual time series!): B..F (2..6) + H..L (8..12)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]  # FY2021A..FY2025A, FY2026E..FY2030E
    last_act_idx = 4  # FY2025A

    def get_ann(ws, row):
        return [float(ws.cell(row, c).value or 0.0) for c in ann_cols]

    rev_tot = get_ann(ws_is, 5)
    rev_gr = [None] + [float(ws_is.cell(6, c).value or 0.0) * 100 for c in ann_cols[1:]]
    rev_ac = get_ann(ws_rev, 6)
    rev_dom = get_ann(ws_rev, 8)
    rev_oth = get_ann(ws_rev, 9)
    rev_us = get_ann(ws_rev, 28)
    rev_intl = get_ann(ws_rev, 29)
    ac_ebm = [x * 100 for x in get_ann(ws_rev, 19)]
    core_ebm = [x * 100 for x in get_ann(ws_rev, 21)]
    neb_m = [x * 100 for x in get_ann(ws_is, 31)]
    ebit_m = [x * 100 for x in get_ann(ws_is, 19)]
    gm_pct = [x * 100 for x in get_ann(ws_is, 9)]
    ni_m = [x * 100 for x in get_ann(ws_is, 29)]
    bookings = get_ann(ws_rev, 37)
    arr = get_ann(ws_rev, 40)
    def_rev = get_ann(ws_rev, 46)
    cust = get_ann(ws_rev, 42)
    arpu = get_ann(ws_rev, 43)
    mgmt_fcf = get_ann(ws_cf, 36)
    postsbc_fcf = get_ann(ws_cf, 39)
    sbc_pct = [x * 100 for x in get_ann(ws_is, 35)]
    buybacks = [abs(x) for x in get_ann(ws_cf, 24)]
    dil_sh = get_ann(ws_is, 38)
    dil_eps = get_ann(ws_is, 40)
    net_lev = get_ann(ws_bs, 51)
    dta = get_ann(ws_bs, 18)

    generated: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500)
    # -------------------------------------------------------------------------
    g_df = pd.read_csv(DATA_DIR / "gddy_price_history.csv", parse_dates=["Date"])
    s_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"])
    g_df["Date"] = pd.to_datetime(g_df["Date"], utc=True).dt.tz_localize(None)
    s_df["Date"] = pd.to_datetime(s_df["Date"], utc=True).dt.tz_localize(None)
    g_df = g_df.dropna(subset=["Close"])
    s_df = s_df.dropna(subset=["Close"])
    cutoff = pd.Timestamp("2024-11-27")
    g2 = g_df[(g_df["Date"] >= cutoff) & (g_df["Date"] <= pd.Timestamp("2026-11-27"))].copy()
    s2 = s_df[(s_df["Date"] >= cutoff) & (s_df["Date"] <= pd.Timestamp("2026-11-27"))].copy()
    m2 = pd.merge(g2[["Date", "Close"]], s2[["Date", "Close"]], on="Date", suffixes=("_GDDY", "_SPX"))
    spx_rebased = m2["Close_SPX"] / m2["Close_SPX"].iloc[0] * m2["Close_GDDY"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.plot(m2["Date"], m2["Close_GDDY"], color=NAVY, linewidth=2.1, label="GoDaddy (NYSE: GDDY)")
    ax.plot(m2["Date"], spx_rebased, color=GREY, linewidth=1.5, linestyle="--", label="S&P 500 (Rebased to GDDY Start)")
    ax.axhline(155.00, color=GREEN, linestyle=":", linewidth=1.6, label="12M Target Price: $155.00 (+50.4%)")
    ax.scatter([m2["Date"].iloc[-1]], [103.07], color=RED, zorder=5, s=45)
    ax.annotate("Spot: $103.07\n(2026-11-27)", xy=(m2["Date"].iloc[-1], 103.07), xytext=(-105, 18),
                textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED,
                bbox=dict(boxstyle="round,pad=0.25", facecolor="white", edgecolor=RED, alpha=0.9),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))
    ax.set_xlim(m2["Date"].iloc[0], m2["Date"].iloc[-1] + pd.Timedelta(days=40))
    ax.set_title("Figure 1 - GoDaddy Inc. (GDDY) 24M Stock Price vs. S&P 500", fontsize=11.5, fontweight="bold", pad=10)
    ax.set_ylabel("Share Price ($)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily close data through 2026-11-27; Internal Draft Valuation Model.")
    generated.append(("chart_01_stock_price_performance.png", "Figure 1", "Page 1 Summary", "yfinance daily prices (2024-11-27 to 2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    colors_bar = [NAVY if i <= last_act_idx else LTBLUE for i in range(len(ann_lbls))]
    bars = ax1.bar(x, rev_tot, width=0.58, color=colors_bar, alpha=0.92, label="Total Revenue ($M)")
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.1)
    ax1.text(last_act_idx + 0.62, max(rev_tot) * 1.04, "Projected [ASSUMPTION] ->", fontsize=8.5, color=GREY)
    for b, v in zip(bars, rev_tot):
        ax1.text(b.get_x() + b.get_width()/2, v + 90, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_gr[1:], color=ORANGE, marker="o", linewidth=2.2, markersize=5.5, label="YoY Growth (%)")
    ax2.set_ylim(0, 14)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, max(rev_tot) * 1.18)
    ax1.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax1.set_title("Figure 2 - Consolidated Revenue ($M) & YoY Growth Rate (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    lines1, l1 = ax1.get_legend_handles_labels(); lines2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    save_fig(fig, "chart_02_revenue_and_growth.png", "GoDaddy FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; Internal Draft Model [ASSUMPTION] for FY26E–FY30E.")
    generated.append(("chart_02_revenue_and_growth.png", "Figure 2", "Financial Performance", "Income Statement tab (FY21A–FY30E)"))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Product / Segment (Stacked Area)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x, rev_ac, rev_dom, rev_oth,
        labels=["Applications & Commerce (A&C)", "Core Platform: Domains", "Core Platform: Other (Hosting & Security)"],
        colors=[NAVY, BLUE, "#A5A5A5"], alpha=0.88,
    )
    ax.axvline(last_act_idx, color="#404040", linestyle="--", lw=1.2)
    ax.text(last_act_idx + 0.15, max(rev_tot) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.8, color="#404040")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 - Revenue by Reportable Segment & Product Line (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "GoDaddy FY2023 & FY2025 10-K Note 2, Q3 2026 10-Q; Internal Draft Model (Revenue Model tab).")
    generated.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3", "Core Priority / Revenue Model", "Revenue Model tab (A&C, Core Domains, Core Other)"))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    w = 0.60
    ax.bar(x, rev_us, w, label="United States", color=NAVY)
    ax.bar(x, rev_intl, w, bottom=rev_us, label="International", color=LTBLUE)
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.1)
    for i in range(len(x)):
        intl_pct = rev_intl[i] / rev_tot[i] * 100
        ax.text(x[i], rev_tot[i] + 80, f"{intl_pct:.1f}%\nIntl", ha="center", va="bottom", fontsize=7.6, color=NAVY, fontweight="bold")
    ax.set_ylim(0, max(rev_tot) * 1.18)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 - Revenue by Geography: United States vs. International (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "GoDaddy FY2023 & FY2025 10-K Geographic Disclosures, Q3 2026 8-K; Internal Draft Model.")
    generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4", "Core Priority / Revenue Model", "Revenue Model tab (U.S. vs. International)"))

    # -------------------------------------------------------------------------
    # CHART 05: Segment EBITDA Margin & Consolidated Margin Trajectory
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, ac_ebm, marker="o", lw=2.3, color=NAVY, label="A&C Segment EBITDA Margin (%)")
    ax.plot(x, core_ebm, marker="s", lw=2.1, color=LTBLUE, label="Core Platform Segment EBITDA Margin (%)")
    ax.plot(x, neb_m, marker="^", lw=2.0, linestyle="--", color=GREEN, label="Consolidated NEBITDA Margin (Non-GAAP, Excl. SBC)")
    ax.plot(x, ebit_m, marker="d", lw=2.2, color=ORANGE, label="Consolidated GAAP EBIT Margin (Strictly Post-SBC)")
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_ylim(0, 56)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 5 - Segment EBITDA Margins vs. Consolidated NEBITDA & GAAP EBIT Margins", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_segment_ebitda_margins.png", "GoDaddy FY2023 & FY2025 10-K Note 17, Q3 2026 10-Q Note 14; Internal Draft Model.")
    generated.append(("chart_05_segment_ebitda_margins.png", "Figure 5", "Financial Performance", "Revenue Model & Income Statement tabs"))

    # -------------------------------------------------------------------------
    # CHART 06: Company Milestones Timeline
    # -------------------------------------------------------------------------
    milestones = [
        (1997, "Founded as Jomax\nTechnologies"),
        (2005, "World's #1\nRegistrar"),
        (2011, "KKR/Silver Lake\n$2.25B LBO"),
        (2015, "NYSE IPO\nat $20/sh"),
        (2017, "Host Europe\n€1.69B Acq."),
        (2019, "Aman Bhutani\nNamed CEO"),
        (2021, "Poynt Acq. &\nStarboard 13D"),
        (2024, "S&P 500 Entry &\nAiro Launch"),
        (2026, "Airo >$100M ARR\n& AI Builder"),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 3.8))
    yrs = [m[0] for m in milestones]
    pos = np.linspace(0, 10, len(milestones))
    ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
    for i, (yr, txt) in enumerate(milestones):
        side = 1 if i % 2 == 0 else -1
        ax.scatter(pos[i], 0, s=90, color=ORANGE if yr >= 2024 else NAVY, zorder=3)
        ax.vlines(pos[i], 0, side * 0.55, color=GREY, lw=1.0, zorder=2)
        ax.text(pos[i], side * 0.65, f"{yr}\n{txt}", ha="center", va="bottom" if side > 0 else "top",
                fontsize=8.0, fontweight="bold" if yr >= 2024 else "normal", color=NAVY if yr < 2024 else ORANGE)
    ax.set_ylim(-1.35, 1.35); ax.set_xlim(-0.7, 10.7)
    ax.axis("off")
    ax.set_title("Figure 6 - GoDaddy Strategic Transformation Timeline (1997–2026)", fontsize=12, fontweight="bold", pad=8)
    save_fig(fig, "chart_06_company_milestones_timeline.png", "GoDaddy SEC Filings (FY2015–FY2025 Form 10-Ks, Q3 2026 Form 8-K, GoDaddy Newsroom).")
    generated.append(("chart_06_company_milestones_timeline.png", "Figure 6", "Company 101 / History", "SEC filings & company press releases"))

    # -------------------------------------------------------------------------
    # CHART 07: Total Bookings, ARR & Deferred Revenue Float
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    bw = 0.27
    ax.bar(x - bw, bookings, bw, color=NAVY, label="Total Bookings ($M)")
    ax.bar(x, arr, bw, color=LTBLUE, label="Annualized Recurring Revenue — ARR ($M)")
    ax.bar(x + bw, def_rev, bw, color=GREEN, label="Total Deferred Revenue Float — Curr+NC ($M)")
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 7 - Bookings, ARR & Negative-Working-Capital Deferred Revenue Float", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_07_bookings_arr_deferred_rev.png", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q/8-K; Internal Draft Model.")
    generated.append(("chart_07_bookings_arr_deferred_rev.png", "Figure 7", "SaaS Unit Economics", "Revenue Model & Balance Sheet tabs"))

    # -------------------------------------------------------------------------
    # CHART 08: Total Customers vs. ARPU Expansion
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x, cust, width=0.52, color=PALEBLUE, edgecolor=NAVY, lw=0.8, label="Total Paying Customers (M)")
    ax1.set_ylim(18.0, 23.0)
    ax1.set_ylabel("Total Customers (Millions)", fontsize=10, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, arpu, color=ORANGE, marker="o", lw=2.4, markersize=6, label="ARPU ($)")
    for xi, av in zip(x, arpu):
        ax2.text(xi, av + 5.5, f"${av:.0f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=ORANGE)
    ax2.set_ylim(160, 330)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylabel("Average Revenue Per User — ARPU ($)", fontsize=10, fontweight="bold", color=ORANGE)
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax1.set_title("Figure 8 - Total Customers (M) vs. ARPU Expansion Trajectory (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    save_fig(fig, "chart_08_arpu_and_customers.png", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 8-K (ARPU $253, 20.5M customers); Internal Draft Model.")
    generated.append(("chart_08_arpu_and_customers.png", "Figure 8", "SaaS Unit Economics", "Revenue Model tab (Customers & ARPU)"))

    # -------------------------------------------------------------------------
    # CHART 09: Disclosed 2017 Cohort Economics (FY25 10-K p. 62)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3))
    ax1.bar(["2017 Cohort\nMarketing Spend", "Cumulative Bookings\nThrough YE2025"], [253.2, 3000.0], color=[ORANGE, NAVY], width=0.52)
    ax1.text(0, 253.2 + 70, "$253.2M\n(~$50.64 Gross CAC)", ha="center", fontsize=8.8, fontweight="bold", color=ORANGE)
    ax1.text(1, 3000.0 + 70, "$3,000M (~11.8x\nBookings / CAC!)", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 3550); ax1.set_ylabel("USD Millions ($M)", fontsize=9.5, fontweight="bold")
    ax1.set_title("2017 Cohort Bookings vs. Acquisition Spend", fontsize=10.5, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ret_lbls = ["Overall Annual\nLogo Retention", ">3-Year Tenure\nCustomer Retention", "Prior-Year Customer\nShare of FY25 Rev", "2017 Cohort Avg\n7-Yr Rev Retention"]
    ret_vals = [85.0, 90.0, 89.0, 91.0]
    bars_r = ax2.barh(ret_lbls, ret_vals, color=[LTBLUE, BLUE, NAVY, GREEN], height=0.52)
    for b, v in zip(bars_r, ret_vals):
        ax2.text(v + 0.8, b.get_y() + b.get_height()/2, f"{v:.0f}%+", va="center", fontsize=9, fontweight="bold")
    ax2.set_xlim(0, 105); ax2.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Disclosed Retention & Cohort Durability (FY25 10-K)", fontsize=10.5, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 9 - GoDaddy Customer Cohort Economics & Retention Moat", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_09_2017_cohort_economics.png", "GoDaddy FY2025 Form 10-K (p. 62, Customer Composition & 2017 Cohort Disclosure).")
    generated.append(("chart_09_2017_cohort_economics.png", "Figure 9", "Customers & Unit Economics", "FY2025 10-K p. 62 Cohort Disclosure"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Margin, GAAP EBIT Margin & Net Margin
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.plot(x, gm_pct, marker="o", lw=2.3, color=NAVY, label="Gross Margin excl. D&A (%)")
    ax.plot(x, ebit_m, marker="s", lw=2.3, color=BLUE, label="GAAP Operating Margin — EBIT (%)")
    ax.plot(x, ni_m, marker="^", lw=2.0, linestyle="--", color=GREEN, label="GAAP Net Margin (%) [FY23/24 DTA Tax Benefits]")
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_ylim(0, 72); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 10 - GAAP Profitability Margin Expansion (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_gross_and_operating_margins.png", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q; Internal Draft Model (Income Statement tab).")
    generated.append(("chart_10_gross_and_operating_margins.png", "Figure 10", "Financial Performance", "Income Statement tab (Margins)"))

    # -------------------------------------------------------------------------
    # CHART 11: Operating Expense Leverage (% of Revenue)
    # -------------------------------------------------------------------------
    td_p = [ws_is.cell(10, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    ma_p = [ws_is.cell(11, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    care_p = [ws_is.cell(12, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    ga_p = [ws_is.cell(13, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    da_p = [ws_is.cell(15, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, td_p, marker="o", lw=2.2, color=NAVY, label="Technology & Development (% Rev)")
    ax.plot(x, ma_p, marker="s", lw=2.0, color=ORANGE, label="Marketing & Advertising (% Rev)")
    ax.plot(x, ga_p, marker="^", lw=2.0, color=BLUE, label="General & Administrative (% Rev)")
    ax.plot(x, care_p, marker="d", lw=2.0, color=GREEN, label="Customer Care (% Rev)")
    ax.plot(x, da_p, marker="x", lw=1.8, linestyle="--", color=GREY, label="Depreciation & Amortization (% Rev)")
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_ylim(0, 22); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax.set_ylabel("% of Total Revenue", fontsize=10, fontweight="bold")
    ax.set_title("Figure 11 - Structural Operating Expense Leverage & D&A Roll-Off (% of Revenue)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", ncol=2, fontsize=8.0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_opex_leverage_breakdown.png", "GoDaddy FY2023 & FY2025 10-K; Internal Draft Model (Income Statement tab).")
    generated.append(("chart_11_opex_leverage_breakdown.png", "Figure 11", "Financial Performance", "Income Statement tab (OpEx % Rev)"))

    # -------------------------------------------------------------------------
    # CHART 12: Management Non-GAAP FCF vs. True Post-SBC FCF & SBC % Rev
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    w = 0.36
    ax1.bar(x - w/2, mgmt_fcf, w, color=PALEBLUE, edgecolor=NAVY, lw=0.7, label="Mgmt Non-GAAP FCF (Pre-SBC, $M)")
    ax1.bar(x + w/2, postsbc_fcf, w, color=NAVY, label="True Post-SBC Levered FCF (CFO - CapEx - SBC, $M)")
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_ylim(0, 2150); ax1.set_ylabel("Free Cash Flow ($M)", fontsize=10, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, sbc_pct, color=RED, marker="o", lw=2.1, label="SBC % of Revenue (Right Axis)")
    ax2.set_ylim(0, 10); ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylabel("Stock-Based Compensation (% Rev)", fontsize=10, fontweight="bold", color=RED)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax1.set_title("Figure 12 - Management FCF vs. True Post-SBC FCF & SBC Dilution Discipline", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    save_fig(fig, "chart_12_fcf_reconciliation_postsbc.png", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q/8-K; Internal Draft Model (Cash Flow Statement tab).")
    generated.append(("chart_12_fcf_reconciliation_postsbc.png", "Figure 12", "Cash Flow & SBC Discipline", "Cash Flow Statement tab (Mgmt vs Post-SBC FCF)"))

    # -------------------------------------------------------------------------
    # CHART 13: Share Repurchases & Diluted Share Count Shrinkage
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x, buybacks, width=0.55, color=BLUE, alpha=0.88, label="Annual Share Repurchases ($M)")
    ax1.set_ylim(0, 2000); ax1.set_ylabel("Share Repurchases ($M)", fontsize=10, fontweight="bold", color=BLUE)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=NAVY, marker="o", lw=2.5, markersize=6, label="Weighted-Avg Diluted Shares (M)")
    for xi, sv in zip(x, dil_sh):
        ax2.text(xi, sv + 3.0, f"{sv:.1f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.set_ylim(80, 190); ax2.set_ylabel("Diluted Shares Outstanding (M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax1.set_title("Figure 13 - Aggressive Share Buybacks ($M) & Diluted Share Count Compounding", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_13_buybacks_and_share_count.png", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 8-K ($1.4B YTD Oct 2026); Internal Draft Model.")
    generated.append(("chart_13_buybacks_and_share_count.png", "Figure 13", "Capital Allocation", "Cash Flow & Income Statement tabs"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & FY30E Outcomes
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5))
    sc_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # Exact verified Bear/Base/Bull revenue trajectories
    base_r = [4951.1] + rev_tot[5:]
    bear_r = [4951.1, 5185.3, 5315.4, 5426.3, 5527.1, 5625.4]
    bull_r = [4951.1, 5289.1, 5684.5, 6095.8, 6515.1, 6946.4]
    xs = np.arange(len(sc_yrs))
    ax1.plot(xs, bull_r, marker="^", lw=2.3, color=GREEN, label="Bull Case (7.0% CAGR)")
    ax1.plot(xs, base_r, marker="o", lw=2.4, color=NAVY, label="Base Case (5.1% CAGR)")
    ax1.plot(xs, bear_r, marker="v", lw=2.1, color=RED, linestyle="--", label="Bear Case (2.6% CAGR)")
    ax1.fill_between(xs, bear_r, bull_r, color=PALEBLUE, alpha=0.25)
    ax1.set_xticks(xs); ax1.set_xticklabels(sc_yrs, fontsize=9)
    ax1.set_ylabel("Consolidated Revenue ($M)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Revenue Trajectory by Scenario", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.3)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    sc_lbls = ["Bear Case\n(20% Prob)", "Base Case\n(60% Prob)", "Bull Case\n(20% Prob)", "Prob-Weighted\nExpected Value"]
    sc_px = [103.42, 154.68, 213.68, 156.23]
    bars_s = ax2.bar(sc_lbls, sc_px, color=[RED, NAVY, GREEN, BLUE], width=0.55)
    ax2.axhline(103.07, color=DARK, linestyle="--", lw=1.3, label="Spot: $103.07")
    for b, v in zip(bars_s, sc_px):
        ax2.text(b.get_x() + b.get_width()/2, v + 4, f"${v:.2f}", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax2.set_ylim(0, 248); ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylabel("Implied Target Price ($/sh)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Blended Target Price by Scenario", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Operating & Valuation Outcomes", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_revenue_and_ebit.png", "Internal Draft Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    generated.append(("chart_14_scenario_revenue_and_ebit.png", "Figure 14", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

    # -------------------------------------------------------------------------
    # CHART 15: TAM / SAM / SOM Market Opportunity Breakdown [ASSUMPTION]
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    cats = ["SMB Commerce &\nPayments Net Pool", "SMB Cloud Email,\nProd. & Marketing", "SMB Web Presence,\nHosting & Builders", "Global Domains &\nRegistry Services"]
    tam_vals = [57.5, 50.0, 40.0, 11.0]  # Total ~$158.5B midpoint TAM [ASSUMPTION]
    sam_vals = [12.0, 14.0, 13.0, 6.0]   # Total ~$45.0B SAM [ASSUMPTION]
    xc = np.arange(len(cats))
    ax.bar(xc - 0.18, tam_vals, 0.35, color=PALEBLUE, edgecolor=NAVY, lw=0.8, label="Global TAM (~$159B Midpoint) [ASSUMPTION]")
    ax.bar(xc + 0.18, sam_vals, 0.35, color=NAVY, label="GoDaddy SAM (~$45B Targetable) [ASSUMPTION]")
    for i in range(len(cats)):
        ax.text(xc[i] - 0.18, tam_vals[i] + 1.2, f"${tam_vals[i]:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
        ax.text(xc[i] + 0.18, sam_vals[i] + 1.2, f"${sam_vals[i]:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 68); ax.set_xticks(xc); ax.set_xticklabels(cats, fontsize=9)
    ax.set_ylabel("Annual Addressable Market ($B)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 15 - Global SMB Digital Presence & Commerce TAM vs. GoDaddy SAM (~$5.18B LTM = 11.5% SAM)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_15_tam_sam_som_opportunity.png", "VeriSign DNIB, World Bank MSME data, Internal Draft Market Sizing [ASSUMPTION].")
    generated.append(("chart_15_tam_sam_som_opportunity.png", "Figure 15", "Market Opportunity", "Task 1 Section 8 TAM/SAM estimates [ASSUMPTION]"))

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Positioning Matrix (Strategic Map)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    # X = Breadth of SMB Commerce/SaaS Suite (1-10), Y = Domain / Recurring Infrastructure Scale & Margin (1-10), Size = Market Cap proxy
    pts = [
        ("GoDaddy (GDDY)", 7.6, 8.8, 420, ORANGE),
        ("VeriSign (VRSN)", 1.8, 9.6, 480, NAVY),
        ("Wix (WIX)", 7.2, 4.4, 180, LTBLUE),
        ("Squarespace (Priv.)", 6.8, 6.2, 220, GREY),
        ("Shopify (SHOP)", 9.4, 6.5, 680, GREEN),
        ("Block (XYZ)", 8.3, 5.2, 450, BLUE),
        ("Intuit (INTU)", 8.8, 8.2, 540, "#7030A0"),
        ("Cloudflare (NET)", 3.5, 7.8, 580, "#00B0F0"),
    ]
    for nm, xp, yp, sz, col in pts:
        ax.scatter(xp, yp, s=sz, color=col, alpha=0.82, edgecolors=DARK, lw=1.0)
        dy = 0.35 if nm != "Squarespace (Priv.)" else -0.50
        ax.text(xp, yp + dy, nm, ha="center", va="center", fontsize=8.8, fontweight="bold" if "GoDaddy" in nm else "normal")
    ax.axvline(5.5, color=GREY, linestyle=":", lw=1.0); ax.axhline(6.5, color=GREY, linestyle=":", lw=1.0)
    ax.set_xlim(1, 10.5); ax.set_ylim(3, 10.6)
    ax.set_xlabel("Breadth of SMB Software, AI Builder & Commerce Ecosystem (1–10 Qualitative Score) [ASSUMPTION]", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Domain / Recurring Infrastructure Scale & Cash Margin (1–10) [ASSUMPTION]", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 16 - Competitive Positioning Matrix: SMB Ecosystem Breadth vs. Infrastructure Scale", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_16_competitive_positioning_matrix.png", "Company SEC Filings, yfinance Market Caps (2026-11-27), Internal Qualitative Assessment [ASSUMPTION].")
    generated.append(("chart_16_competitive_positioning_matrix.png", "Figure 16", "Competitive Landscape", "Task 1 Section 7 qualitative positioning [ASSUMPTION]"))

    # -------------------------------------------------------------------------
    # CHART 17: Global Domain Market Share (FY2025 10-K / VeriSign DNIB)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.6))
    # Strictly disclosed: GoDaddy ~81M of ~387M global domains = ~21% (FY2025 10-K p. 9)! Do NOT invent competitor domain shares!
    labels_d = ["GoDaddy Domains Under Management\n(~81M Domains | 20.9% Global Share)", "Rest of Global Domain Market\n(~306M Domains across 2,000+ Registrars)"]
    vals_d = [81.0, 306.0]
    wedges, texts, autotexts = ax.pie(
        vals_d, labels=labels_d, autopct="%1.1f%%", startangle=140,
        colors=[NAVY, PALEBLUE], explode=(0.06, 0.0), textprops={"fontsize": 9.5},
        wedgeprops={"edgecolor": "white", "linewidth": 1.5}
    )
    for at in autotexts:
        at.set_fontweight("bold"); at.set_color("white")
    autotexts[1].set_color(NAVY)
    ax.set_title("Figure 17 - Global Domain Name Market Share (~387M Total Domains Worldwide, YE2025)", fontsize=11.5, fontweight="bold", pad=12)
    save_fig(fig, "chart_17_global_domain_share.png", "GoDaddy FY2025 Form 10-K (p. 9) citing VeriSign Domain Name Industry Brief (as of Dec 31, 2025).")
    generated.append(("chart_17_global_domain_share.png", "Figure 17", "Competitive Landscape", "FY2025 10-K p. 9 (81M of 387M global domains)"))

    # -------------------------------------------------------------------------
    # CHART 18: Debt Maturity Schedule (FY25 10-K Note 9) & Net Leverage Path
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    mat_yrs = ["2026", "2027\n(600M Notes)", "2028", "2029\n(TL+800M Nts)", "2030", "2031+\n(2031 TL)"]
    mat_vals = [24.6, 624.6, 24.6, 2210.3, 10.0, 935.1]
    bars_m = ax1.bar(mat_yrs, mat_vals, color=[LTBLUE, ORANGE, LTBLUE, RED, LTBLUE, NAVY], width=0.58)
    for b, v in zip(bars_m, mat_vals):
        ax1.text(b.get_x() + b.get_width()/2, v + 45, f"${v:,.0f}M", ha="center", fontsize=8.0, fontweight="bold")
    ax1.set_ylim(0, 2600); ax1.set_ylabel("Principal Maturities ($M)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Debt Maturity Wall (as of YE2025, $3.83B)", fontsize=10.5, fontweight="bold")
    ax1.tick_params(axis="x", labelsize=8.0)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(x, net_lev, marker="o", lw=2.3, color=NAVY, label="Net Debt / NEBITDA (x)")
    ax2.axhline(2.0, color=GREY, linestyle="--", lw=1.1, label="2.0x Target Comfort Ceiling")
    ax2.axvline(last_act_idx + 0.5, color=GREY, linestyle=":", lw=1.0)
    ax2.set_xticks(x); ax2.set_xticklabels(ann_lbls, rotation=32, ha="right", fontsize=8.0)
    ax2.set_ylim(0, 3.8); ax2.set_ylabel("Net Leverage (x NEBITDA)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Net Leverage De-Risking Trajectory", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=False, fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 18 - Debt Maturity Profile & Net Leverage Trajectory (FY2021A–FY2030E)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_18_debt_maturity_and_leverage.png", "GoDaddy FY2025 Form 10-K Note 9, Q3 2026 10-Q ($1.2B undrawn Revolver extended to Jul 2031); Internal Draft Model.")
    generated.append(("chart_18_debt_maturity_and_leverage.png", "Figure 18", "Balance Sheet & Credit", "FY25 10-K Note 9 & Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 19: DTA Burn-Down vs. Cash Tax Rate Normalization
    # -------------------------------------------------------------------------
    f_yrs = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    xf = np.arange(len(f_yrs))
    dta_f = [dta[4]] + dta[5:]
    ctax_r = [1.5, 5.0, 11.5, 17.5, 21.5, 23.5]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.5))
    ax1.bar(xf, dta_f, width=0.52, color=PALEBLUE, edgecolor=NAVY, lw=0.8, label="Remaining Deferred Tax Assets ($M)")
    for xi, dv in zip(xf, dta_f):
        ax1.text(xi, dv + 25, f"${dv:,.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 1250); ax1.set_ylabel("Deferred Tax Assets ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(xf, ctax_r, color=RED, marker="o", lw=2.3, markersize=6, label="Effective Cash Tax Rate (% of EBIT)")
    for xi, tr in zip(xf, ctax_r):
        ax2.text(xi, tr + 1.0, f"{tr:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=RED)
    ax2.set_ylim(0, 29); ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Effective Cash Tax Rate (%)", fontsize=10, fontweight="bold", color=RED)
    ax1.set_xticks(xf); ax1.set_xticklabels(f_yrs, fontsize=9.5)
    ax1.set_title("Figure 19 - Deferred Tax Asset Shield Burn-Down & Cash Tax Normalization", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper center", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_19_dta_and_cash_tax_normalization.png", "GoDaddy FY2025 10-K Note 15, Q3 2026 10-Q ($845.7M DTA); Internal Draft Model (Balance Sheet & DCF tabs).")
    generated.append(("chart_19_dta_and_cash_tax_normalization.png", "Figure 19", "Tax & Cash Flow Quality", "Balance Sheet & DCF tabs"))

    # -------------------------------------------------------------------------
    # CHART 20: GAAP Diluted EPS Compounding Trajectory
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    bar_cols = [NAVY if i <= last_act_idx else GREEN for i in range(len(ann_lbls))]
    bars_e = ax.bar(x, dil_eps, width=0.58, color=bar_cols, alpha=0.90)
    for i, (b, v) in enumerate(zip(bars_e, dil_eps)):
        note = "*" if ann_lbls[i] in ("FY2023A", "FY2024A") else ""
        ax.text(b.get_x() + b.get_width()/2, v + 0.25, f"${v:.2f}{note}", ha="center", fontsize=8.3, fontweight="bold")
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", lw=1.0)
    ax.text(last_act_idx + 0.65, 13.5, "FY25A–FY30E GAAP EPS CAGR: +15.4% [ASSUMPTION]", fontsize=8.8, fontweight="bold", color=GREEN)
    ax.set_ylim(0, 14.8); ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=9)
    ax.set_ylabel("GAAP Diluted EPS ($)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 20 - GAAP Diluted EPS Compounding (*FY23A & FY24A Reflect One-Time DTA Tax Benefits)", fontsize=11.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_20_diluted_eps_compounding.png", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q; Internal Draft Model (Income Statement tab).")
    generated.append(("chart_20_diluted_eps_compounding.png", "Figure 20", "Earnings Power", "Income Statement tab (Diluted EPS)"))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF Sensitivity 5x5 Heatmap (WACC x Terminal g — float-safe!)
    # -------------------------------------------------------------------------
    wacc_ax = [float(ws_d.cell(r, 2).value) * 100 for r in range(72, 77)]
    tg_ax = [float(ws_d.cell(71, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_d.cell(r, c).value) for c in range(3, 8)] for r in range(72, 77)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in tg_ax])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn",
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
        annot_kws={"size": 10, "weight": "bold"}
    )
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 21 - Post-SBC DCF Sensitivity Heatmap ($/share): WACC vs. Terminal Growth (Base: $173.02)", fontsize=11.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal Draft Model (DCF tab rows 71–76, live SUMPRODUCT formulas; Spot $103.07).")
    generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 21", "Core Priority / Valuation DCF", "DCF tab 5x5 Sensitivity Grid"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_d["C49"].value)
    pv_tv = float(ws_d["C53"].value)
    ev_tot = float(ws_d["C54"].value)
    g_debt = float(ws_d["C15"].value)
    cash_v = float(ws_d["C18"].value)
    eq_inv = float(ws_d["C19"].value)
    eq_tot = float(ws_d["C61"].value)

    wf_lbls = ["PV of 5Y\nUFCFs", "PV of\nTerm. Value", "Implied\nEV", "Less:\nGross Debt", "Plus: Cash\n& Eq. Inv.", "Implied\nEquity Val"]
    wf_vals = [pv_ufcf, pv_tv, ev_tot, -g_debt, cash_v + eq_inv, eq_tot]
    bottoms = [0, pv_ufcf, 0, ev_tot - g_debt, ev_tot - g_debt, 0]
    heights = [pv_ufcf, pv_tv, ev_tot, g_debt, cash_v + eq_inv, eq_tot]
    wf_cols = [BLUE, LTBLUE, NAVY, RED, GREEN, ORANGE]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, heights, bottom=bottoms, width=0.56, color=wf_cols, alpha=0.90)
    for i, (h, b, raw) in enumerate(zip(heights, bottoms, wf_vals)):
        y_txt = (b + h) + 450
        sign = "-" if raw < 0 else ("+" if i in (1, 4) else "")
        ax.text(xw[i], y_txt, f"{sign}${abs(raw)/1000:.2f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=wf_cols[i])
    ax.text(5, eq_tot / 2, "$173.02/sh\n(122.95M sh)", ha="center", va="center", fontsize=9.0, fontweight="bold", color="white")
    ax.set_ylim(0, ev_tot * 1.16)
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=9.2)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 22 - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($M)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal Draft Model (DCF tab rows 49–63; WACC 8.79%, Terminal g 2.50%).")
    generated.append(("chart_29_dcf_value_bridge_waterfall.png", "Figure 22", "Valuation DCF", "DCF tab Equity Bridge"))

    # -------------------------------------------------------------------------
    # CHART 30: Trading Comps Peer Comparison (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    # Panel 1: Positive GAAP EV/EBITDA peers + GDDY GAAP & Non-GAAP
    eb_peers = []
    for r in range(5, 15):
        nm = ws_c.cell(r, 1).value.split("(")[-1].replace(")", "")
        v = ws_c.cell(r, 14).value
        if isinstance(v, (int, float)) and v > 0:
            eb_peers.append((nm, float(v)))
    eb_peers.append(("GDDY\n(GAAP)", float(ws_c["N24"].value)))
    eb_peers.append(("GDDY\n(NEBITDA)", float(ws_c["N25"].value)))
    eb_peers.sort(key=lambda t: t[1])
    lbl_e = [t[0] for t in eb_peers]; val_e = [t[1] for t in eb_peers]
    col_e = [ORANGE if "GDDY" in l else NAVY for l in lbl_e]
    bars1 = ax1.barh(lbl_e, val_e, color=col_e, height=0.60)
    for b, v in zip(bars1, val_e):
        ax1.text(v + 0.9, b.get_y() + b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax1.set_xlim(0, max(val_e) * 1.18); ax1.set_xlabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax1.set_title("EV / LTM EBITDA (GAAP vs. GDDY NEBITDA)", fontsize=10.2, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Panel 2: Forward P/E (cap visual at 65x, annotate NET 178x cleanly or exclude extreme outlier >100x with footnote!)
    pe_peers = []
    for r in range(5, 15):
        nm = ws_c.cell(r, 1).value.split("(")[-1].replace(")", "")
        v = ws_c.cell(r, 15).value
        if isinstance(v, (int, float)) and 0 < v < 100:
            pe_peers.append((nm, float(v)))
    pe_peers.append(("GDDY\n(FY27E GAAP)", float(ws_c["O24"].value)))
    pe_peers.sort(key=lambda t: t[1])
    lbl_p = [t[0] for t in pe_peers]; val_p = [t[1] for t in pe_peers]
    col_p = [ORANGE if "GDDY" in l else BLUE for l in lbl_p]
    bars2 = ax2.barh(lbl_p, val_p, color=col_p, height=0.60)
    for b, v in zip(bars2, val_p):
        ax2.text(v + 0.8, b.get_y() + b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax2.set_xlim(0, max(val_p) * 1.18); ax2.set_xlabel("Forward P/E (x)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Forward P/E (Excl. NET 178x Outlier)", fontsize=10.2, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 23 - Comparable Companies Trading Multiples Benchmarking (as of 2026-11-27)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance (yfinance) live market data as of 2026-11-27; Internal Draft Model (Comparable Companies tab).")
    generated.append(("chart_30_comps_growth_vs_multiple.png", "Figure 23", "Comparable Companies", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field (Horizontal Range Bars)
    # -------------------------------------------------------------------------
    methods = [
        "DCF: Perpetuity Growth\n(45% Wt | Post-SBC)",
        "DCF: Exit Multiple 11.0x\n(15% Wt | FY30E GAAP EBITDA)",
        "Comps: FY27E GAAP EV/EBITDA\n(25% Wt | 10.5x–14.5x)",
        "Comps: FY27E Post-SBC P/FCF\n(15% Wt | 10.5x–14.5x)",
        "Precedent M&A Cross-Check\n(0% Wt | SQSP Takeout Ref.)",
        "Scenario Range\n(Bear USD 103.42 – Bull USD 213.68)",
    ]
    lows = [float(ws_v.cell(r, 2).value) for r in range(6, 11)] + [103.42]
    bases = [float(ws_v.cell(r, 3).value) for r in range(6, 11)] + [154.68]
    highs = [float(ws_v.cell(r, 4).value) for r in range(6, 11)] + [213.68]

    fig, ax = plt.subplots(figsize=(9.4, 5.4))
    yp = np.arange(len(methods))[::-1]
    ff_cols = [NAVY, BLUE, GREEN, LTBLUE, GREY, GOLD]
    for i, (m, lo, ba, hi) in enumerate(zip(methods, lows, bases, highs)):
        y_i = yp[i]
        ax.barh(y_i, hi - lo, left=lo, height=0.52, color=ff_cols[i], alpha=0.84)
        ax.scatter([ba], [y_i], color="white", edgecolor=DARK, s=48, zorder=5)
        ax.text(lo - 2.2, y_i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 2.2, y_i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(103.07, color=RED, linestyle="--", lw=1.9, label="Current Price: $103.07 (2026-11-27)")
    ax.axvline(155.00, color=DARK, linestyle="-", lw=2.0, label="12M Target Price: $155.00 (+50.4% BUY)")
    ax.set_xlim(72, 242)
    ax.set_yticks(yp); ax.set_yticklabels(methods, fontsize=9.0)
    ax.set_xlabel("Implied Equity Value per Share ($)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 24 - GoDaddy Inc. (GDDY) Multi-Methodology Valuation Football Field", fontsize=12, fontweight="bold", pad=26)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.10), ncol=2, frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    save_fig(fig, "chart_32_valuation_football_field.png", "Internal Draft Model (Valuation Summary tab); Market Price as of 2026-11-27 (yfinance).")
    generated.append(("chart_32_valuation_football_field.png", "Figure 24", "Core Priority / Valuation Summary", "Valuation Summary tab"))

    # Verify every PNG opens cleanly via Pillow and write chart_index.txt
    index_lines = [
        "GODADDY INC. (NYSE: GDDY) — INSTITUTIONAL CHART INDEX (TASK 4)",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 88,
        "",
        f"GENERATED CHARTS ({len(generated)} Verified 300 DPI PNGs):",
        "-" * 88,
    ]
    for fname, fig_lbl, sec, src in generated:
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        kb = fpath.stat().st_size / 1024.0
        assert kb > 25, f"Chart {fname} unexpectedly small ({kb:.1f} KB)"
        index_lines.append(f"{fig_lbl:10s} | {fname:46s} | {w_px}x{h_px} ({kb:5.1f} KB) | {sec} | {src}")

    index_lines.extend([
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "-" * 88,
        "- Annual Multi-Cohort Churn Curves (FY2018–FY2025 cohorts): Omitted because GoDaddy discloses",
        "  detailed multi-year cohort bookings only for the representative 2017 cohort (covered in Figure 9).",
        "- Sub-Regional Country Revenue Splits (e.g., Germany/UK/India): Omitted because GoDaddy reports",
        "  only United States vs. International in Note 2 (no single foreign country >10% of revenue).",
        "- Historical 5-Year Forward NTM P/E Band Series: Omitted because point-in-time historical consensus",
        "  estimates require a paid FactSet/Bloomberg feed not configured in this workspace.",
        "- Individual Institutional Holder Pie Chart Beyond >5% Filers: DEF 14A discloses Vanguard (14.3%),",
        "  BlackRock (10.7%), and insider ownership (~0.93%); documented in prose rather than extrapolated.",
    ])

    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated & verified {len(generated)} 300 DPI PNG charts + chart_index.txt!")


if __name__ == "__main__":
    main()
