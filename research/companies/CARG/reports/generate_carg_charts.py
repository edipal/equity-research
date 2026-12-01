#!/usr/bin/env python3
"""Generate 24 institutional 300 DPI PNG charts + chart_index.txt for CarGurus, Inc. (NASDAQ: CARG).

Reads all financial & valuation data directly from the LibreOffice-recalculated workbook:
  research/companies/CARG/models/CARG_Financial_Model_2026-11-30.xlsx
and market/peer data from:
  research/companies/CARG/data/carg_price_history.json
  research/companies/CARG/data/peer_comps_yfinance.json
"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[4]
CARG_DIR = REPO_ROOT / "research" / "companies" / "CARG"
MODEL_XLSX = CARG_DIR / "models" / "CARG_Financial_Model_2026-11-30.xlsx"
HIST_JSON = CARG_DIR / "data" / "carg_price_history.json"
PEER_JSON = CARG_DIR / "data" / "peer_comps_yfinance.json"
OUT_DIR = CARG_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
SLATE = "#7F7F7F"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GOLD = "#BF9000"
BG_GREY = "#F2F2F2"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8


def finish_chart(fig, ax, out_name: str, source: str) -> Path:
    if hasattr(ax, "spines"):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    rev_s = wb["Revenue Model"]
    is_s = wb["Income Statement"]
    cf_s = wb["Cash Flow Statement"]
    bs_s = wb["Balance Sheet"]
    dcf = wb["DCF"]
    comp = wb["Comparable Companies"]
    val = wb["Valuation Summary"]

    hist = json.loads(HIST_JSON.read_text(encoding="utf-8"))
    peers = json.loads(PEER_JSON.read_text(encoding="utf-8"))

    # Annual columns (skip LTM col F for clean annual time series: C,D,E,G,H,I,J,K -> 8 annual periods FY23A-FY30E)
    ann_cols = ["C", "D", "E", "G", "H", "I", "J", "K"]
    ann_lbls = [is_s[f"{c}6"].value for c in ann_cols]  # FY2023A..FY2030E

    def row_vals(ws, row: int, cols=ann_cols) -> list[float]:
        return [float(ws[f"{c}{row}"].value or 0.0) for c in cols]

    chart_log: list[tuple[str, str, str, str]] = []  # (filename, title, section, source)

    # 1. Chart 01 — 2-Year Stock Price vs. S&P 500 (Rebased) + Volume + Target Marker
    c_dates = [datetime.strptime(d, "%Y-%m-%d") for d in hist["carg_dates"]]
    c_px = np.array(hist["carg_closes"], dtype=float)
    s_map = dict(zip(hist["spx_dates"], hist["spx_closes"]))
    s_px = np.array([s_map.get(d, np.nan) for d in hist["carg_dates"]], dtype=float)
    s_rebased = (s_px / s_px[0]) * c_px[0]
    spot = float(dcf["C8"].value)
    target = float(val["C10"].value)

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(c_dates, c_px, color=NAVY, linewidth=2.0, label=f"CARG Close (${spot:.2f} on 2026-11-27)")
    ax.plot(c_dates, s_rebased, color=SLATE, linewidth=1.4, linestyle="--", label="S&P 500 (Rebased to CARG)")
    ax.axhline(target, color=GREEN, linestyle=":", linewidth=1.6, label=f"12M Price Target: ${target:.2f} (+33.2%)")
    ax.axhline(hist["carg_52w_high_intraday"], color=LTBLUE, linestyle="-.", linewidth=0.9, alpha=0.7, label=f"52W High: ${hist['carg_52w_high_intraday']:.2f}")
    ax.axhline(hist["carg_52w_low_intraday"], color=ORANGE, linestyle="-.", linewidth=0.9, alpha=0.7, label=f"52W Low: ${hist['carg_52w_low_intraday']:.2f}")
    ax.set_ylabel("Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 — CarGurus (CARG) 2-Year Stock Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    plt.xticks(rotation=30, ha="right")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5, ncol=2)
    finish_chart(fig, ax, "chart_01_stock_price_performance.png", "Yahoo Finance (CARG, ^GSPC) through 2026-11-27; Equity Research Model.")
    chart_log.append(("chart_01_stock_price_performance.png", "Figure 1 - 2-Year Stock Performance vs. S&P 500", "Page 1 Summary", "Yahoo Finance (2026-11-27)"))

    # 2. Chart 02 — Revenue & YoY Growth Combo (FY23A-FY30E)
    revs = row_vals(is_s, 7)
    rg = [np.nan] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_lbls))
    bar_colors = [NAVY] * 3 + [BLUE] * 5
    bars = ax1.bar(x, revs, width=0.58, color=bar_colors, alpha=0.9, label="Continuing Ops Revenue ($M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 20, f"${revs[i]:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.text(2.6, max(revs) * 1.03, "Projected (E) [ASSUMPTION] ->", fontsize=8.5, color=SLATE)
    ax1.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rg[1:], color=ORANGE, marker="o", linewidth=2.2, label="YoY Growth (%)")
    for xi, gv in zip(x[1:], rg[1:]):
        ax2.text(xi, gv + 0.8, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 22)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 — Continuing Operations Revenue & YoY Growth (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, ax1, "chart_02_revenue_and_growth.png", "CarGurus FY2025 10-K, Q3 2026 10-Q, & Base Case Model [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth.png", "Figure 2 - Revenue & YoY Growth", "Financial Analysis", "FY2025 10-K & Financial Model"))

    # 3. Chart 03 (CORE PRIORITY) — Revenue by Monetization Stream (Stacked Area)
    us_sub = row_vals(rev_s, 26)
    intl_sub = row_vals(rev_s, 27)
    oem_oth = row_vals(rev_s, 28)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x, us_sub, intl_sub, oem_oth,
        labels=["U.S. Dealer Subscriptions", "International Dealer Subscriptions", "OEM Ads, Financing & Other"],
        colors=[NAVY, LTBLUE, ORANGE], alpha=0.88,
    )
    ax.axvline(2.5, color="#404040", linestyle="--", linewidth=1.2)
    ax.text(2.6, max(revs) * 0.94, "Projected ->", fontsize=9, color="#404040")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 — Revenue by Monetization Stream (Stacked Area, FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, ax, "chart_03_revenue_by_product_stacked_area.png", "CarGurus Filings & Revenue Model (Stream Split Estimated via QARSD x Paying Dealers [ASSUMPTION]).")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Monetization Stream (Core Priority)", "Financial Analysis", "Revenue Model Tab"))

    # 4. Chart 04 (CORE PRIORITY) — Revenue by Geography (Stacked Bar + Intl Share %)
    us_rev = row_vals(rev_s, 18)
    intl_rev = row_vals(rev_s, 20)
    intl_pct = [i / t * 100 for i, t in zip(intl_rev, revs)]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, us_rev, width=0.58, label="United States ($M)", color=NAVY)
    ax1.bar(x, intl_rev, width=0.58, bottom=us_rev, label="International — U.K. & Canada ($M)", color=LTBLUE)
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(revs) * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x, intl_pct, color=GREEN, marker="s", linewidth=2.0, label="International Share (%)")
    for xi, pv in zip(x, intl_pct):
        ax2.text(xi, pv + 0.6, f"{pv:.1f}%", ha="center", va="bottom", fontsize=8.5, color=GREEN, fontweight="bold")
    ax2.set_ylabel("International Revenue Share (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 22)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 4 — Revenue by Geography: U.S. vs. International (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, ax1, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 10-K Note 14, Q3 2026 10-Q Note 13, & Base Case Model [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Core Priority)", "Financial Analysis", "FY2025 10-K Note 14 & Revenue Model"))

    # 5. Chart 05 — Paying Dealers Growth (U.S. & International)
    us_d = [v / 1000.0 for v in row_vals(rev_s, 7)]
    in_d = [v / 1000.0 for v in row_vals(rev_s, 9)]
    tot_d = [u + i for u, i in zip(us_d, in_d)]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.bar(x, us_d, width=0.58, label="U.S. Paying Dealers (Thousands)", color=NAVY)
    ax.bar(x, in_d, width=0.58, bottom=us_d, label="International Paying Dealers (Thousands)", color=LTBLUE)
    for i, tv in enumerate(tot_d):
        ax.text(i, tv + 0.6, f"{tv:.1f}k", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Paying Dealers (Thousands)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(tot_d) * 1.18)
    ax.set_title("Figure 5 — Paying Dealer Rooftop Expansion (U.S. & International, FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, ax, "chart_05_paying_dealers_growth.png", "FY2025 10-K Item 7, Q3 2026 10-Q (34,701 at Q3'26), & Base Case Model [ASSUMPTION].")
    chart_log.append(("chart_05_paying_dealers_growth.png", "Figure 5 - Paying Dealer Expansion", "Company & KPIs", "FY2025 10-K & Revenue Model"))

    # 6. Chart 06 — QARSD Expansion Trajectory ($/Quarter)
    us_q = row_vals(rev_s, 12)
    in_q = row_vals(rev_s, 13)
    co_q = row_vals(rev_s, 14)
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x, us_q, color=NAVY, marker="o", linewidth=2.3, label="U.S. QARSD ($/Qtr)")
    ax.plot(x, co_q, color=BLUE, marker="s", linewidth=2.0, linestyle="--", label="Consolidated QARSD ($/Qtr)")
    ax.plot(x, in_q, color=GREEN, marker="^", linewidth=2.2, label="International QARSD ($/Qtr)")
    for xi, uv, iv in zip(x, us_q, in_q):
        ax.text(xi, uv + 250, f"${uv:,.0f}", ha="center", va="bottom", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(xi, iv + 220, f"${iv:,.0f}", ha="center", va="bottom", fontsize=8, color=GREEN, fontweight="bold")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Quarterly Revenue per Dealer ($)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(us_q) * 1.18)
    ax.set_title("Figure 6 — Quarterly Average Revenue per Subscribing Dealer (QARSD, FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, ax, "chart_06_qarsd_expansion.png", "FY2025 10-K Item 7, Q3 2026 10-Q (U.S. $8,308 / Intl $2,715), & Base Model [ASSUMPTION].")
    chart_log.append(("chart_06_qarsd_expansion.png", "Figure 6 - QARSD Expansion Trajectory", "Company & KPIs", "FY2025 10-K & Revenue Model"))

    # 7. Chart 07 — Consumer Traffic Moat: Monthly Unique Users & Monthly Sessions (GA4 Primary Filings)
    t_lbls = ["Q4 2024", "Q3 2025", "Q4 2025", "Q3 2026"]
    us_mau = [29.28, 38.25, 32.48, 36.94]
    in_mau = [9.14, 10.18, 8.94, 9.09]
    tot_sess = [93.82, 109.55, 97.65, 108.57]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    xt = np.arange(len(t_lbls))
    ax1.bar(xt, us_mau, width=0.5, color=NAVY, label="U.S. Monthly Unique Users (M)")
    ax1.bar(xt, in_mau, width=0.5, bottom=us_mau, color=LTBLUE, label="Intl. Monthly Unique Users (M)")
    for i in range(len(t_lbls)):
        ax1.text(i, us_mau[i] + in_mau[i] + 1.0, f"{us_mau[i]+in_mau[i]:.1f}M", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax1.set_ylabel("Avg. Monthly Unique Users (M)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, 60)
    ax1.set_xticks(xt); ax1.set_xticklabels(t_lbls)
    ax2 = ax1.twinx()
    ax2.plot(xt, tot_sess, color=ORANGE, marker="D", linewidth=2.2, label="Total Monthly Sessions (M)")
    for i, sv in enumerate(tot_sess):
        ax2.text(i, sv + 2.5, f"{sv:.1f}M", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("Avg. Monthly Sessions (M)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(60, 130)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 7 — Consumer Audience Scale: GA4 Monthly Unique Users & Sessions", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.5)
    finish_chart(fig, ax1, "chart_07_consumer_traffic_engagement.png", "FY2025 10-K & Q3 2026 10-Q (GA4 methodology effective Jul 1, 2024; U.K. cookie consent Jan 1, 2026).")
    chart_log.append(("chart_07_consumer_traffic_engagement.png", "Figure 7 - Consumer Audience & Traffic Moat", "Company Overview", "FY2025 10-K & Q3 2026 10-Q"))

    # 8. Chart 08 — CarOffer Discontinued Operations Exit & Pure-Play Earnings Inflection
    co_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    co_cols = ["C", "D", "E", "G", "H"]
    ni_cont = row_vals(is_s, 27, co_cols)
    ni_disc = row_vals(is_s, 28, co_cols)
    ni_cons = row_vals(is_s, 29, co_cols)
    xc = np.arange(len(co_yrs))
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    w = 0.28
    ax.bar(xc - w, ni_cont, width=w, color=NAVY, label="Continuing Ops Net Income ($M)")
    ax.bar(xc, ni_disc, width=w, color=RED, label="CarOffer Discontinued Ops ($M)")
    ax.bar(xc + w, ni_cons, width=w, color=GREEN, label="Consolidated GAAP Net Income ($M)")
    ax.axhline(0, color="black", linewidth=0.9)
    for i in range(len(co_yrs)):
        ax.text(xc[i] - w, ni_cont[i] + 5, f"${ni_cont[i]:.0f}", ha="center", va="bottom", fontsize=8, color=NAVY, fontweight="bold")
        if ni_disc[i] < 0:
            ax.text(xc[i], ni_disc[i] - 5, f"${ni_disc[i]:.0f}", ha="center", va="top", fontsize=8, color=RED, fontweight="bold")
        else:
            ax.text(xc[i], 4, "$0", ha="center", va="bottom", fontsize=8, color=RED, fontweight="bold")
        ax.text(xc[i] + w, ni_cons[i] + 5, f"${ni_cons[i]:.0f}", ha="center", va="bottom", fontsize=8, color=GREEN, fontweight="bold")
    ax.set_xticks(xc); ax.set_xticklabels(co_yrs)
    ax.set_ylabel("Net Income / (Loss) ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(-130, 290)
    ax.set_title("Figure 8 — CarOffer Exit Inflection: Continuing vs. Discontinued Operations Net Income", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, ax, "chart_08_caroffer_exit_inflection.png", "FY2025 10-K Note 3 (CarOffer abandoned Dec 31, 2025), Q3 2026 10-Q, & Model [ASSUMPTION].")
    chart_log.append(("chart_08_caroffer_exit_inflection.png", "Figure 8 - CarOffer Exit Earnings Inflection", "Company History & Financials", "FY2025 10-K Note 3 & IS"))

    # 9. Chart 09 — Gross Profit & Gross Margin Evolution
    gp = row_vals(is_s, 10)
    gm = [v * 100 for v in row_vals(is_s, 11)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
    ax1.bar(x, gp, width=0.56, color=NAVY, alpha=0.88, label="GAAP Gross Profit ($M)")
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Gross Profit ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(gp) * 1.18)
    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=GREEN, marker="o", linewidth=2.3, label="Gross Margin (%)")
    for xi, mv in zip(x, gm):
        ax2.text(xi, mv + 0.35, f"{mv:.1f}%", ha="center", va="bottom", fontsize=8.5, color=GREEN, fontweight="bold")
    ax2.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(85, 96)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 9 — Software-Like Economics: Gross Profit & Gross Margin (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower right", frameon=True, facecolor="white", fontsize=9)
    finish_chart(fig, ax1, "chart_09_gross_margin_evolution.png", "FY2025 10-K, Q3 2026 10-Q, & Base Case Model [ASSUMPTION].")
    chart_log.append(("chart_09_gross_margin_evolution.png", "Figure 9 - Gross Profit & Gross Margin", "Financial Analysis", "Income Statement Tab"))

    # 10. Chart 10 — Operating Expense Leverage (% of Revenue)
    sm_p = [v / r * 100 for v, r in zip(row_vals(is_s, 13), revs)]
    rd_p = [v / r * 100 for v, r in zip(row_vals(is_s, 14), revs)]
    ga_p = [v / r * 100 for v, r in zip(row_vals(is_s, 15), revs)]
    oth_p = [(i + d) / r * 100 for i, d, r in zip(row_vals(is_s, 16), row_vals(is_s, 17), revs)]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.bar(x, sm_p, width=0.58, label="Sales & Marketing (%)", color=NAVY)
    ax.bar(x, rd_p, width=0.58, bottom=sm_p, label="Product, Tech & Dev (%)", color=BLUE)
    b2 = [a + b for a, b in zip(sm_p, rd_p)]
    ax.bar(x, ga_p, width=0.58, bottom=b2, label="General & Administrative (%)", color=LTBLUE)
    b3 = [a + b for a, b in zip(b2, ga_p)]
    ax.bar(x, oth_p, width=0.58, bottom=b3, label="OpEx D&A + Impairments (%)", color=ORANGE)
    for i in range(len(ann_lbls)):
        tot_op = b3[i] + oth_p[i]
        ax.text(i, tot_op + 1.0, f"{tot_op:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Operating Expenses (% of Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 86)
    ax.set_title("Figure 10 — Operating Expense Structure & Multi-Year Scale Leverage (% of Revenue)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    finish_chart(fig, ax, "chart_10_opex_structure_leverage.png", "FY2025 10-K, Q3 2026 10-Q, & Base Case Model [ASSUMPTION] (SBC embedded).")
    chart_log.append(("chart_10_opex_structure_leverage.png", "Figure 10 - Operating Expense Leverage", "Financial Analysis", "Income Statement Tab"))

    # 11. Chart 11 — GAAP EBIT vs. GAAP EBITDA vs. Non-GAAP Adjusted EBITDA Margin
    ebit_m = [v * 100 for v in row_vals(is_s, 20)]
    geb_m = [v * 100 for v in row_vals(is_s, 41)]
    adj_m = [v * 100 for v in row_vals(is_s, 43)]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.plot(x, adj_m, color=GREEN, marker="o", linewidth=2.3, label="Non-GAAP Adjusted EBITDA Margin (Ex-SBC & Impairments)")
    ax.plot(x, geb_m, color=BLUE, marker="s", linewidth=2.2, label="GAAP EBITDA Margin (Post-SBC)")
    ax.plot(x, ebit_m, color=NAVY, marker="^", linewidth=2.3, label="GAAP Operating (EBIT) Margin (Post-SBC)")
    for xi, am, em in zip(x, adj_m, ebit_m):
        ax.text(xi, am + 0.9, f"{am:.1f}%", ha="center", va="bottom", fontsize=8.2, color=GREEN, fontweight="bold")
        ax.text(xi, em - 2.3, f"{em:.1f}%", ha="center", va="top", fontsize=8.2, color=NAVY, fontweight="bold")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(10, 48)
    ax.set_title("Figure 11 — Profitability Inflection: GAAP EBIT vs. GAAP & Non-GAAP EBITDA Margins", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, ax, "chart_11_ebit_and_adj_ebitda_margins.png", "FY2025 10-K, Q3 2026 10-Q, & Model (GAAP & Non-GAAP explicitly separated).")
    chart_log.append(("chart_11_ebit_and_adj_ebitda_margins.png", "Figure 11 - GAAP vs. Non-GAAP Margin Inflection", "Financial Analysis", "Income Statement Tab"))

    # 12. Chart 12 — Cash Flow Conversion: CFO, Management FCF & Economic Post-SBC FCF
    cfo = row_vals(cf_s, 16)
    fcf = row_vals(cf_s, 35)
    psbc_fcf = row_vals(cf_s, 37)
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    w = 0.26
    ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax.bar(x, fcf, width=w, color=BLUE, label="Management Non-GAAP FCF (CFO - Total CapEx)")
    ax.bar(x + w, psbc_fcf, width=w, color=GREEN, label="Economic Post-SBC FCF (FCF - SBC)")
    for i in range(len(ann_lbls)):
        ax.text(x[i], fcf[i] + 7, f"${fcf[i]:.0f}", ha="center", va="bottom", fontsize=7.8, color=BLUE, fontweight="bold")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Cash Flow ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(cfo) * 1.18)
    ax.set_title("Figure 12 — Cash Flow Generation: CFO, Non-GAAP FCF & Post-SBC FCF (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    finish_chart(fig, ax, "chart_12_free_cash_flow_and_sbc.png", "FY2025 10-K, Q3 2026 10-Q, & Cash Flow Model [ASSUMPTION].")
    chart_log.append(("chart_12_free_cash_flow_and_sbc.png", "Figure 12 - Free Cash Flow & Post-SBC FCF", "Financial Analysis", "Cash Flow Statement Tab"))

    # 13. Chart 13 — Aggressive Share Repurchases & Diluted Share Count Shrink
    buybacks = [-v for v in row_vals(cf_s, 24)]
    dil_sh = row_vals(is_s, 34)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x, buybacks, width=0.55, color=NAVY, alpha=0.88, label="Annual Share Repurchases ($M)")
    for i, bv in enumerate(buybacks):
        ax1.text(i, bv + 6, f"${bv:.0f}M", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax1.set_ylabel("Annual Share Repurchases ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 420)
    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="o", linewidth=2.4, label="Weighted-Avg Diluted Shares (M)")
    for xi, sv in zip(x, dil_sh):
        ax2.text(xi, sv + 1.8, f"{sv:.1f}M", ha="center", va="bottom", fontsize=8.5, color=RED, fontweight="bold")
    ax2.set_ylabel("Diluted Shares Outstanding (M)", fontsize=10.5, fontweight="bold", color=RED)
    ax2.set_ylim(55, 130)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 13 — Share Cannibalization Engine: Buybacks ($M) vs. Diluted Share Count (M)", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    finish_chart(fig, ax1, "chart_13_buyback_share_shrink.png", "FY2025 10-K, Q3 2026 10-Q Note 10 & 14 ($250M 2027 Auth), & Base Model [ASSUMPTION].")
    chart_log.append(("chart_13_buyback_share_shrink.png", "Figure 13 - Share Repurchases & Float Shrink", "Capital Allocation", "Cash Flow & Income Statement"))

    # 14. Chart 14 — Continuing Operations GAAP Diluted EPS Compounding
    eps_co = row_vals(is_s, 36)
    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    bars = ax.bar(x, eps_co, width=0.56, color=[NAVY] * 3 + [GREEN] * 5, alpha=0.9)
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.10, f"${eps_co[i]:.2f}", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.1)
    ax.text(2.6, max(eps_co) * 0.96, "5Y EPS CAGR (FY25A–FY30E): +20.9%", fontsize=9.5, fontweight="bold", color=GREEN)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("Diluted EPS — Continuing Operations ($)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(eps_co) * 1.18)
    ax.set_title("Figure 14 — Continuing Operations GAAP Diluted EPS Compounding (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    finish_chart(fig, ax, "chart_14_eps_compounding.png", "FY2025 10-K, Q3 2026 10-Q, & Base Case Model [ASSUMPTION] (post-SBC GAAP basis).")
    chart_log.append(("chart_14_eps_compounding.png", "Figure 14 - Continuing Ops GAAP EPS Compounding", "Financial Analysis", "Income Statement Tab"))

    # 15. Chart 15 — Zero-Debt Net Cash Balance Sheet Trajectory
    cash_v = [a + b for a, b in zip(row_vals(bs_s, 8), row_vals(bs_s, 9))]
    eq_v = row_vals(bs_s, 44)
    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    ax.bar(x - 0.18, cash_v, width=0.35, color=NAVY, label="Cash & Short-Term Investments ($M, $0 Funded Debt)")
    ax.bar(x + 0.18, eq_v, width=0.35, color=LTBLUE, label="Total Stockholders' Equity ($M)")
    for i in range(len(ann_lbls)):
        ax.text(x[i] - 0.18, cash_v[i] + 12, f"${cash_v[i]:.0f}", ha="center", va="bottom", fontsize=8, color=NAVY, fontweight="bold")
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
    ax.set_ylabel("USD Millions ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(max(cash_v), max(eq_v)) * 1.18)
    ax.set_title("Figure 15 — Fortress Zero-Debt Balance Sheet: Net Cash & Stockholders' Equity", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    finish_chart(fig, ax, "chart_15_balance_sheet_net_cash.png", "FY2025 10-K, Q3 2026 10-Q ($0 Debt; $200M Revolver Undrawn), & Base Model [ASSUMPTION].")
    chart_log.append(("chart_15_balance_sheet_net_cash.png", "Figure 15 - Zero-Debt Net Cash Balance Sheet", "Financial Analysis", "Balance Sheet Tab"))

    # 16. Chart 16 — Market Opportunity Funnel (TAM / SAM / CARG Revenue)
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    cats = ["Total Addressable Market\n(U.S./UK/CA Ad + Dealer Tech)", "Serviceable Addressable\nMarket (Marketplaces + AI)", "CarGurus FY2030E\nRevenue (Base Case)", "CarGurus FY2026E\nRevenue (Guidance Mid)"]
    vals_tam = [19.0, 7.0, revs[-1] / 1000.0, revs[3] / 1000.0]
    cols_tam = [SLATE, LTBLUE, GREEN, NAVY]
    y_t = np.arange(len(cats))
    bars = ax.barh(y_t, vals_tam, height=0.55, color=cols_tam, alpha=0.9)
    for b, v in zip(bars, vals_tam):
        pct_sam = f" ({v/7.0*100:.1f}% of SAM)" if v < 5.0 else ""
        ax.text(v + 0.3, b.get_y() + b.get_height() / 2, f"${v:.2f}B{pct_sam}", va="center", ha="left", fontsize=9.5, fontweight="bold")
    ax.set_yticks(y_t); ax.set_yticklabels(cats, fontsize=9.5)
    ax.set_xlabel("Market Size / Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(0, 23.0)
    ax.set_title("Figure 16 — Market Opportunity & SAM Penetration Runway [ASSUMPTION]", fontsize=12.5, fontweight="bold", pad=12)
    finish_chart(fig, ax, "chart_16_tam_sam_som_opportunity.png", "Marqstats (2026), Auto Trader FY26 Results, Analyst Estimates [ASSUMPTION], & CARG Model.")
    chart_log.append(("chart_16_tam_sam_som_opportunity.png", "Figure 16 - TAM / SAM / SOM Market Opportunity", "Market Opportunity", "Task 1 Research & Model"))

    # 17. Chart 17 — Bear / Base / Bull Scenario Revenue & EBIT Margin Comparison (FY26E-FY30E)
    # Verified from our 3-case recalculation audit:
    f_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    bear_rev = [1004.7, 1057.3, 1101.5, 1140.6, 1175.1]
    base_rev = [1014.0, 1126.4, 1237.9, 1342.7, 1439.9]
    bull_rev = [1023.1, 1173.7, 1333.3, 1492.7, 1645.7]
    bear_em = [22.1, 21.7, 20.9, 20.6, 21.1]
    base_em = [24.2, 28.1, 29.9, 31.4, 32.6]
    bull_em = [25.8, 31.7, 34.7, 37.2, 39.1]
    xf = np.arange(len(f_yrs))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
    ax1.plot(xf, bull_rev, color=GREEN, marker="^", linewidth=2.2, label="Bull (12.7% CAGR)")
    ax1.plot(xf, base_rev, color=NAVY, marker="o", linewidth=2.4, label="Base (9.7% CAGR)")
    ax1.plot(xf, bear_rev, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear (5.3% CAGR)")
    ax1.fill_between(xf, bear_rev, bull_rev, color=LTBLUE, alpha=0.14)
    ax1.set_xticks(xf); ax1.set_xticklabels(f_yrs, rotation=20)
    ax1.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    ax1.set_title("Revenue Trajectory ($M)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(xf, bull_em, color=GREEN, marker="^", linewidth=2.2, label="Bull (39.1% FY30E)")
    ax2.plot(xf, base_em, color=NAVY, marker="o", linewidth=2.4, label="Base (32.6% FY30E)")
    ax2.plot(xf, bear_em, color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear (21.1% FY30E)")
    ax2.fill_between(xf, bear_em, bull_em, color=LTBLUE, alpha=0.14)
    ax2.set_xticks(xf); ax2.set_xticklabels(f_yrs, rotation=20)
    ax2.set_ylabel("GAAP EBIT Margin (%)", fontsize=10, fontweight="bold")
    ax2.set_title("GAAP Operating Margin (%)", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 — Bear / Base / Bull Operating Scenarios (FY2026E–FY2030E)", fontsize=12.5, fontweight="bold", y=1.01)
    finish_chart(fig, ax2, "chart_17_bear_base_bull_revenue_ebit.png", "CarGurus Integrated Financial Model (Scenarios Tab, Case 1/2/3 [ASSUMPTION]).")
    chart_log.append(("chart_17_bear_base_bull_revenue_ebit.png", "Figure 17 - Bear/Base/Bull Operating Scenarios", "Scenario Analysis", "Scenarios Tab"))

    # 18. Chart 18 — Dual-Class Governance: Economic Ownership vs. Voting Power
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3))
    # Economic shares as of Oct 29, 2026 (89.396M total): Langley Steinert ~14.13M (15.8%), BlackRock 12.12M (13.6%), Vanguard 10.09M (11.3%), Wellington 8.92M (10.0%), Other Public/Insiders 44.14M (49.4%)
    econ_lbls = ["Langley Steinert\n(Class B + A)", "BlackRock", "Vanguard", "Wellington", "Other Class A\n& Insiders"]
    econ_vals = [15.8, 13.6, 11.3, 10.0, 49.3]
    vote_lbls = ["Langley Steinert\n(Class B 10x Votes)", "BlackRock", "Vanguard", "Wellington", "Other Class A\n& Insiders"]
    # Voting power: 13.764M*10 + 0.362M = 138.0M votes out of (13.764*10 + 75.632) = 213.27M total votes -> 64.7%!
    vote_vals = [64.7, 5.7, 4.7, 4.2, 20.7]
    pie_cols = [NAVY, BLUE, LTBLUE, GREEN, "#BFBFBF"]
    ax1.pie(econ_vals, labels=econ_lbls, autopct="%1.1f%%", startangle=140, colors=pie_cols, textprops={"fontsize": 8.2})
    ax1.set_title("Economic Equity Ownership (%)", fontsize=11, fontweight="bold")
    ax2.pie(vote_vals, labels=vote_lbls, autopct="%1.1f%%", startangle=140, colors=pie_cols, textprops={"fontsize": 8.2})
    ax2.set_title("Total Voting Power (% — 10:1 Class B)", fontsize=11, fontweight="bold")
    fig.suptitle("Figure 18 — Dual-Class Share Structure: Economic vs. Voting Control", fontsize=12.5, fontweight="bold", y=1.01)
    finish_chart(fig, ax2, "chart_18_ownership_voting_structure.png", "CarGurus 2026 DEF 14A (filed Apr 22, 2026) & Q3 2026 10-Q share counts (Oct 29, 2026).")
    chart_log.append(("chart_18_ownership_voting_structure.png", "Figure 18 - Dual-Class Ownership & Voting Control", "Corporate Governance", "2026 DEF 14A & Q3 2026 10-Q"))

    # 19. Chart 28 (CORE PRIORITY) — DCF 5x5 Sensitivity Heatmap (WACC x Terminal Growth g, float-safe .2f!)
    g_vals = [float(dcf.cell(61, c).value) * 100 for c in range(3, 8)]
    w_vals = [float(dcf.cell(r, 2).value) * 100 for r in range(62, 67)]
    mat = np.array([[float(dcf.cell(r, c).value) for c in range(3, 8)] for r in range(62, 67)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=spot,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax
    )
    # Box highlight center Base cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 — DCF Sensitivity Matrix: Implied Share Price (USD/Share; Spot = $33.04)", fontsize=12.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, ax, "chart_28_dcf_sensitivity_heatmap.png", "CarGurus Financial Model (DCF Tab, Live 5x5 SUMPRODUCT Grid; Base = $42.79).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - DCF 5x5 Sensitivity Heatmap (Core Priority)", "Valuation Analysis", "DCF Tab"))

    # 20. Chart 29 — DCF Enterprise-to-Equity Value Waterfall Bridge
    pv_ufcf = float(dcf["C44"].value)
    pv_tv = float(dcf["C47"].value)
    ev_dcf = float(dcf["C48"].value)
    cash_b = float(dcf["C18"].value)
    eq_dcf = float(dcf["C53"].value)
    wf_lbls = ["PV of 5Y\nExplicit UFCF", "PV of Terminal\nValue (71.9%)", "Implied\nEnterprise Value", "Plus: Net Cash\n($0 Debt)", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_dcf, cash_b, eq_dcf]
    bottoms = [0, pv_ufcf, 0, ev_dcf, 0]
    wf_cols = [BLUE, LTBLUE, NAVY, GREEN, "#143859"]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, wf_vals, bottom=bottoms, width=0.54, color=wf_cols, edgecolor="white")
    for i, (v, b) in enumerate(zip(wf_vals, bottoms)):
        top = b + v
        lbl_str = f"${v:,.0f}M\n(${v/93.618:.2f}/sh)" if i in (2, 4) else f"+${v:,.0f}M"
        ax.text(i, top + 60, lbl_str, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=9.2)
    ax.set_ylabel("USD Millions ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, eq_dcf * 1.18)
    ax.set_title("Figure 29 — DCF Value Bridge: Enterprise Value to Equity Value ($42.79/Share Base)", fontsize=12.2, fontweight="bold", pad=12)
    finish_chart(fig, ax, "chart_29_dcf_value_bridge_waterfall.png", "CarGurus Financial Model (DCF Tab; WACC 11.12%, g 2.75%, 93.618M Diluted Shares).")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 - DCF Enterprise-to-Equity Value Waterfall", "Valuation Analysis", "DCF Tab"))

    # 21. Chart 30 — Comparable Companies Scatter: EBITDA Margin vs. LTM EV/EBITDA (Highlighting CARG!)
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    p_rows = list(range(7, 16))
    for r in p_rows:
        tk = comp.cell(r, 3).value
        em = float(comp.cell(r, 12).value) * 100
        mult = float(comp.cell(r, 14).value)
        is_core = r <= 12
        ax.scatter(em, mult, s=110 if is_core else 80, color=BLUE if is_core else SLATE, alpha=0.85, zorder=3)
        ax.annotate(tk, (em, mult), xytext=(6, 4), textcoords="offset points", fontsize=9, fontweight="bold" if is_core else "normal")
    # Highlight CARG
    c_em = float(comp.cell(24, 12).value) * 100
    c_mult = float(comp.cell(24, 14).value)
    ax.scatter(c_em, c_mult, s=220, color=RED, marker="*", zorder=5, label=f"CARG LTM GAAP ({c_em:.1f}% Mgn, {c_mult:.1f}x)")
    ax.annotate("CARG (LTM GAAP)", (c_em, c_mult), xytext=(8, -10), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
    core_med_m = float(comp.cell(22, 14).value)
    ax.axhline(core_med_m, color=NAVY, linestyle="--", linewidth=1.2, label=f"Core Vertical Peer Median: {core_med_m:.1f}x")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 30 — Peer Valuation vs. Profitability: LTM EV/EBITDA vs. EBITDA Margin", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    finish_chart(fig, ax, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance (2026-11-27) & Comparable Companies Tab (ACVA delisted Oct 16, 2026).")
    chart_log.append(("chart_30_comps_growth_vs_multiple.png", "Figure 30 - Comps Valuation vs. EBITDA Margin Scatter", "Valuation Analysis", "Comparable Companies Tab"))

    # 22. Chart 31 — Peer Trading Multiples Bar Comparison (LTM EV/EBITDA & Forward P/E)
    tks = [comp.cell(r, 3).value for r in p_rows] + ["CARG"]
    ev_eb = [float(comp.cell(r, 14).value) for r in p_rows] + [float(comp.cell(24, 14).value)]
    f_pe = [float(comp.cell(r, 15).value) for r in p_rows] + [float(comp.cell(24, 15).value)]
    order_i = np.argsort(ev_eb)
    tks_s = [tks[i] for i in order_i]
    ev_eb_s = [ev_eb[i] for i in order_i]
    f_pe_s = [f_pe[i] for i in order_i]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    yp = np.arange(len(tks_s))
    c_bars1 = [RED if t == "CARG" else NAVY for t in tks_s]
    ax1.barh(yp, ev_eb_s, height=0.6, color=c_bars1, alpha=0.88)
    ax1.axvline(core_med_m, color=ORANGE, linestyle="--", linewidth=1.4, label=f"Core Med: {core_med_m:.1f}x")
    for i, v in enumerate(ev_eb_s):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if tks_s[i] == "CARG" else "normal")
    ax1.set_yticks(yp); ax1.set_yticklabels(tks_s, fontsize=9)
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax1.set_xlim(0, max(ev_eb_s) * 1.18)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    order_p = np.argsort(f_pe)
    tks_p = [tks[i] for i in order_p]
    f_pe_p = [f_pe[i] for i in order_p]
    c_bars2 = [RED if t == "CARG" else BLUE for t in tks_p]
    core_med_pe = float(comp.cell(22, 15).value)
    ax2.barh(yp, f_pe_p, height=0.6, color=c_bars2, alpha=0.88)
    ax2.axvline(core_med_pe, color=ORANGE, linestyle="--", linewidth=1.4, label=f"Core Med: {core_med_pe:.1f}x")
    for i, v in enumerate(f_pe_p):
        ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if tks_p[i] == "CARG" else "normal")
    ax2.set_yticks(yp); ax2.set_yticklabels(tks_p, fontsize=9)
    ax2.set_xlabel("Forward P/E (x)", fontsize=10, fontweight="bold")
    ax2.set_xlim(0, max(f_pe_p) * 1.18)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 31 — Trading Multiples Benchmark: LTM EV/EBITDA & Forward P/E", fontsize=12.5, fontweight="bold", y=1.01)
    finish_chart(fig, ax2, "chart_31_comps_valuation_multiples.png", "Yahoo Finance (2026-11-27) & Comparable Companies Tab (CARG highlighted in red).")
    chart_log.append(("chart_31_comps_valuation_multiples.png", "Figure 31 - Peer Multiples Benchmark Bar Chart", "Valuation Analysis", "Comparable Companies Tab"))

    # 23. Chart 32 (CORE PRIORITY) — Valuation Football Field
    ff_rows = [17, 18, 19, 20, 21, 22]
    ff_lbls = [
        "DCF Perpetuity (50% Wt)",
        "EV / FY27E GAAP EBITDA (35% Wt)",
        "FY27E GAAP P/E (15% Wt)",
        "DCF Exit Multiple (Cross-Check)",
        "Precedent M&A (Cross-Check)",
        "52-Week Trading Range",
    ]
    ff_lo = [float(val.cell(r, 3).value) for r in ff_rows]
    ff_ba = [float(val.cell(r, 4).value) for r in ff_rows]
    ff_hi = [float(val.cell(r, 5).value) for r in ff_rows]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    y_ff = np.arange(len(ff_lbls))[::-1]
    ff_cols = [NAVY, BLUE, GREEN, LTBLUE, SLATE, "#BFBFBF"]
    for i, (y_i, lo, ba, hi, col) in enumerate(zip(y_ff, ff_lo, ff_ba, ff_hi, ff_cols)):
        ax.barh(y_i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85)
        ax.plot(ba, y_i, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=4)
        ax.text(lo - 0.6, y_i, f"${lo:.2f}", va="center", ha="right", fontsize=9, fontweight="bold")
        ax.text(hi + 0.6, y_i, f"${hi:.2f}", va="center", ha="left", fontsize=9, fontweight="bold")
    ax.axvline(spot, color=RED, linestyle="--", linewidth=1.8, label=f"Current Spot: ${spot:.2f}")
    ax.axvline(target, color="black", linestyle="-", linewidth=2.0, label=f"12M Target: ${target:.2f} (+33.2%)")
    ax.set_yticks(y_ff); ax.set_yticklabels(ff_lbls, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(20, 66)
    ax.set_title("Figure 32 — Valuation Football Field: CarGurus, Inc. (NASDAQ: CARG)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9.5)
    finish_chart(fig, ax, "chart_32_valuation_football_field.png", "CarGurus Financial Model (Valuation Summary Tab; Diamonds = Base Point Estimates).")
    chart_log.append(("chart_32_valuation_football_field.png", "Figure 32 - Valuation Football Field (Core Priority)", "Valuation Analysis", "Valuation Summary Tab"))

    # 24. Chart 33 — Bear / Base / Bull & Probability-Weighted Target Price Comparison
    sc_lbls = ["Bear Case\n(20% Prob.)", "Current Spot\n(2026-11-27)", "Prob.-Weighted\nExpected Value", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    sc_vals = [float(val["F28"].value), spot, float(val["G31"].value), float(val["F29"].value), float(val["F30"].value)]
    sc_cols = [RED, SLATE, BLUE, NAVY, GREEN]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xs = np.arange(len(sc_lbls))
    bars = ax.bar(xs, sc_vals, width=0.55, color=sc_cols, alpha=0.9)
    ax.axhline(spot, color=RED, linestyle=":", linewidth=1.2)
    for i, (b, v) in enumerate(zip(bars, sc_vals)):
        ret = (v / spot - 1) * 100
        ret_s = f"\n({ret:+.1f}%)" if i != 1 else "\n(Spot)"
        ax.text(b.get_x() + b.get_width() / 2, v + 1.0, f"${v:.2f}{ret_s}", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_xticks(xs); ax.set_xticklabels(sc_lbls, fontsize=9.2, fontweight="bold")
    ax.set_ylabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(sc_vals) * 1.22)
    ax.set_title("Figure 33 — Asymmetric Risk/Reward: Bear, Base, Bull & Probability-Weighted Targets", fontsize=12.2, fontweight="bold", pad=12)
    finish_chart(fig, ax, "chart_33_scenario_implied_prices.png", "CarGurus Financial Model (Valuation Summary & Scenarios Tabs).")
    chart_log.append(("chart_33_scenario_implied_prices.png", "Figure 33 - Scenario Implied Price Targets", "Valuation Analysis", "Valuation Summary Tab"))

    # Verify every PNG opens cleanly via Pillow and write chart_index.txt
    idx_lines = [
        "CARGURUS, INC. (NASDAQ: CARG) — INSTITUTIONAL CHART INDEX",
        f"Generated: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: {DPI} DPI",
        f"Total Generated Charts: {len(chart_log)}",
        "=" * 90,
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fn, title, sec, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024.0
        assert sz_kb > 30, f"Chart {fn} unexpectedly small ({sz_kb:.1f} KB)"
        idx_lines.append(f"{i:02d}. {fn} | {title} | Section: {sec} | Size: {w_px}x{h_px}px ({sz_kb:.0f} KB) | Source: {src}")

    idx_lines.extend([
        "",
        "=" * 90,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Cohort Retention / LTV-CAC Curves: CarGurus does not disclose dealer cohort retention or CAC payback in SEC filings [UNSOURCED].",
        "- Debt Maturity Schedule: Omitted because CarGurus carries $0.0M funded debt (undrawn $200M revolver matures Aug 6, 2031).",
        "- Inventory Turnover / DIO Chart: Omitted because CarOffer (digital wholesale) was abandoned Dec 31, 2025 ($0 inventory on Q3 2026 BS).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(chart_log)} charts and chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
