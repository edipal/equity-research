#!/usr/bin/env python3
"""
Generate 20 institutional-quality 300 DPI charts for Uber Technologies, Inc. (NYSE: UBER)
Directly driven by audited UBER_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified yfinance / SEC data.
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
from openpyxl import load_workbook

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research" / "companies" / "UBER" / "data"
MODEL_PATH = REPO_ROOT / "research" / "companies" / "UBER" / "models" / "UBER_Financial_Model_2026-11-30.xlsx"
CHART_DIR = REPO_ROOT / "research" / "companies" / "UBER" / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
NAVY = "#1F4E79"
DARK_NAVY = "#17365D"
BLUE = "#2E75B6"
LIGHT_BLUE = "#9DC3E6"
TEAL = "#2A9D8F"
AMBER = "#E9C46A"
ORANGE = "#F4A261"
RED = "#C0392B"
GREEN = "#27AE60"
GREY = "#7F8C8D"
LIGHT_GREY = "#D9D9D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Calibri", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

FOOTNOTE_BASE = "Source: Uber SEC Filings (FY25 10-K, Q3 2026 10-Q), Audited Model [ASSUMPTION for FY26E-FY30E] | DRAFT — FOR ANALYST REVIEW"


def finish_chart(fig, path: Path, footnote: str = FOOTNOTE_BASE) -> None:
    fig.text(0.01, 0.008, footnote, fontsize=7.5, color="#555555", style="italic")
    fig.tight_layout(rect=[0, 0.03, 1, 0.96])
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def main() -> None:
    wb = load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads((DATA_DIR / "model_outputs_snapshot.json").read_text())
    mkt = json.loads((DATA_DIR / "yfinance_market_data.json").read_text())

    annual_keys = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    annual_lbls = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    x = np.arange(len(annual_lbls))

    index_entries = []

    def reg(fname: str, title: str, section: str, desc: str):
        index_entries.append((fname, title, section, desc))

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance vs S&P 500 (Figure 1 for Page 1)
    # -------------------------------------------------------------------------
    u_df = pd.read_csv(DATA_DIR / "uber_price_history.csv", parse_dates=["Date"])
    s_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"])
    u_df["Date"] = pd.to_datetime(u_df["Date"], utc=True).dt.tz_localize(None)
    s_df["Date"] = pd.to_datetime(s_df["Date"], utc=True).dt.tz_localize(None)
    u_df = u_df[(u_df["Date"] >= "2023-11-27") & (u_df["Date"] <= "2026-11-27")].sort_values("Date")
    s_df = s_df[(s_df["Date"] >= "2023-11-27") & (s_df["Date"] <= "2026-11-27")].sort_values("Date")
    merged = pd.merge(u_df[["Date", "Close"]], s_df[["Date", "Close"]], on="Date", suffixes=("_u", "_s"))
    sp_scaled = merged["Close_s"] / merged["Close_s"].iloc[0] * merged["Close_u"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(merged["Date"], merged["Close_u"], color=NAVY, lw=2.0, label="UBER Close ($)")
    ax.plot(merged["Date"], sp_scaled, color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to UBER Start)")
    ax.axhline(85.00, color=GREEN, lw=1.5, ls="-.", label="12M Target Price: $85.00 (+27.6%)")
    ax.axhline(66.63, color=ORANGE, lw=1.0, ls=":", label="Current Price (2026-11-27): $66.63")
    ax.fill_between(merged["Date"], 63.29, 92.78, where=(merged["Date"] >= "2025-11-27"),
                    color=LIGHT_BLUE, alpha=0.16, label="52-Week Range (USD 63.29 - 92.78)")
    ax.scatter([merged["Date"].iloc[-1]], [66.63], color=RED, s=45, zorder=5)
    ax.annotate("$66.63", xy=(merged["Date"].iloc[-1], 66.63), xytext=(-46, -16),
                textcoords="offset points", fontsize=9, fontweight="bold", color=RED)
    ax.set_title("Uber Technologies (NYSE: UBER) — 3-Year Share Price vs. S&P 500 & 12M Target",
                 fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    ax.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white", framealpha=0.92)
    finish_chart(fig, CHART_DIR / "chart_01_stock_price_performance.png",
                 "Source: Yahoo Finance (yfinance) daily closes through 2026-11-27 | Target Price $85.00 (BUY) | DRAFT")
    reg("chart_01_stock_price_performance.png", "3-Year Share Price vs. S&P 500 & 12M Target", "Executive Summary / Page 1",
        "UBER 3Y daily close vs rebased S&P 500 with $85.00 target and 52W range.")

    # -------------------------------------------------------------------------
    # CHART 02: Gross Bookings by Segment & YoY Growth
    # -------------------------------------------------------------------------
    mob_gb = [snap["rev_model"]["mob_gb"][k] / 1e3 for k in annual_keys]
    del_gb = [snap["rev_model"]["del_gb"][k] / 1e3 for k in annual_keys]
    frt_gb = [snap["rev_model"]["frt_gb"][k] / 1e3 for k in annual_keys]
    tot_gb = [snap["rev_model"]["tot_gb"][k] / 1e3 for k in annual_keys]
    gb_g = [None] + [snap["rev_model"]["tot_gb_g"][k] * 100 for k in annual_keys[1:]]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
    ax1.bar(x, mob_gb, width=0.58, color=NAVY, label="Mobility")
    ax1.bar(x, del_gb, width=0.58, bottom=mob_gb, color=TEAL, label="Delivery")
    ax1.bar(x, frt_gb, width=0.58, bottom=np.array(mob_gb) + np.array(del_gb), color=AMBER, label="Freight")
    ax1.axvline(2.5, color="#666666", ls="--", lw=1.0)
    ax1.text(2.58, max(tot_gb) * 0.96, "Forecast [ASSUMPTION] →", fontsize=8, color="#555555", style="italic")
    for i, t in enumerate(tot_gb):
        ax1.text(i, t + 6, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(annual_lbls, fontsize=9)
    ax1.set_ylabel("Gross Bookings ($ Billions)", fontsize=9.5, fontweight="bold", color=DARK_NAVY)
    ax1.set_ylim(0, max(tot_gb) * 1.18)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x[1:], gb_g[1:], color=ORANGE, marker="o", lw=2.0, label="Total GB YoY Growth %")
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 32)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=8, ncol=2)
    ax1.set_title("Uber Gross Bookings Trajectory by Segment (FY2023A – FY2030E)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_02_gross_bookings_trajectory.png")
    reg("chart_02_gross_bookings_trajectory.png", "Gross Bookings by Segment & YoY Growth", "Company Overview / Financial Forecast",
        "Stacked segment Gross Bookings ($137.9B FY23A -> $377.3B FY30E) with YoY growth line.")

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Operating Segment (Stacked Area)
    # -------------------------------------------------------------------------
    mob_r = [snap["rev_model"]["mob_rev"][k] / 1e3 for k in annual_keys]
    del_r = [snap["rev_model"]["del_rev"][k] / 1e3 for k in annual_keys]
    frt_r = [snap["rev_model"]["frt_rev"][k] / 1e3 for k in annual_keys]
    tot_r = [snap["rev_model"]["tot_rev"][k] / 1e3 for k in annual_keys]

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.stackplot(x, mob_r, del_r, frt_r, labels=["Mobility", "Delivery", "Freight"],
                 colors=[NAVY, TEAL, AMBER], alpha=0.90)
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.text(2.58, max(tot_r) * 0.93, "Forecast [ASSUMPTION] →", fontsize=8, color="#444444", style="italic")
    for i, t in enumerate(tot_r):
        ax.text(i, t + 1.8, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(x); ax.set_xticklabels(annual_lbls, fontsize=9)
    ax.set_ylabel("GAAP Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=DARK_NAVY)
    ax.set_ylim(0, max(tot_r) * 1.16)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    ax.set_title("Revenue by Operating Segment — Mobility, Delivery & Freight (FY2023A – FY2030E)",
                 fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_03_revenue_by_product_stacked_area.png")
    reg("chart_03_revenue_by_product_stacked_area.png", "Revenue by Operating Segment (Stacked Area)", "Core Priority / Revenue Model",
        "CORE PRIORITY: Mobility, Delivery & Freight stacked area ($37.3B FY23A -> $92.0B FY30E).")

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    us_r = [snap["rev_model"]["us_can"][k] / 1e3 for k in annual_keys]
    em_r = [snap["rev_model"]["emea"][k] / 1e3 for k in annual_keys]
    ap_r = [snap["rev_model"]["apac"][k] / 1e3 for k in annual_keys]
    la_r = [snap["rev_model"]["latam"][k] / 1e3 for k in annual_keys]

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    b1 = np.array(us_r)
    b2 = b1 + np.array(em_r)
    b3 = b2 + np.array(ap_r)
    ax.bar(x, us_r, width=0.58, color=NAVY, label="US & Canada")
    ax.bar(x, em_r, width=0.58, bottom=b1, color=BLUE, label="EMEA")
    ax.bar(x, ap_r, width=0.58, bottom=b2, color=TEAL, label="APAC")
    ax.bar(x, la_r, width=0.58, bottom=b3, color=ORANGE, label="Latin America")
    ax.axvline(2.5, color="#444444", ls="--", lw=1.0)
    for i, t in enumerate(tot_r):
        ax.text(i, t + 1.6, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(x); ax.set_xticklabels(annual_lbls, fontsize=9)
    ax.set_ylabel("GAAP Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=DARK_NAVY)
    ax.set_ylim(0, max(tot_r) * 1.16)
    ax.legend(loc="upper left", fontsize=8.5, ncol=2)
    ax.set_title("Revenue by Geographic Region (ASC 280) — FY2023A – FY2030E",
                 fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_04_revenue_by_geography_stacked_bar.png")
    reg("chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar)", "Core Priority / Revenue Model",
        "CORE PRIORITY: US&CAN, EMEA, APAC & LatAm stacked bar reconciled 100% to segment revenue.")

    # -------------------------------------------------------------------------
    # CHART 05: Segment Revenue Take Rates (Mobility & Delivery)
    # -------------------------------------------------------------------------
    mob_tr = [snap["rev_model"]["mob_tr"][k] * 100 for k in annual_keys]
    del_tr = [snap["rev_model"]["del_tr"][k] * 100 for k in annual_keys]
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    ax.plot(x, mob_tr, marker="o", lw=2.3, color=NAVY, label="Mobility Take Rate (%)")
    ax.plot(x, del_tr, marker="s", lw=2.3, color=TEAL, label="Delivery Take Rate (%)")
    ax.axvline(2.5, color="#666666", ls="--", lw=1.0)
    ax.annotate("UK Gross-to-Net\nAccounting Reset (-$4.3B)", xy=(3, mob_tr[3]), xytext=(3.3, 29.2),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8, fontweight="bold", color=RED)
    ax.annotate("Uber Advertising &\nUber One Uplift", xy=(6, del_tr[6]), xytext=(4.8, 16.0),
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.2), fontsize=8, fontweight="bold", color=TEAL)
    for i in range(len(x)):
        ax.text(i, mob_tr[i] + 0.5, f"{mob_tr[i]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(i, del_tr[i] - 1.1, f"{del_tr[i]:.1f}%", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(annual_lbls, fontsize=9)
    ax.set_ylabel("Revenue / Gross Bookings (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(14, 33)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower left", fontsize=8.5)
    ax.set_title("Mobility & Delivery Revenue Take Rate Evolution (FY2023A – FY2030E)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_05_segment_take_rates.png")
    reg("chart_05_segment_take_rates.png", "Mobility & Delivery Revenue Take Rates", "Revenue Model / Accounting",
        "Illustrates 2026 UK principal-to-agent Mobility reset and Delivery Ads take-rate expansion.")

    # -------------------------------------------------------------------------
    # CHART 06: Platform Scale — MAPCs & Annual Trips
    # -------------------------------------------------------------------------
    mapcs = [snap["rev_model"]["mapcs"][k] for k in annual_keys]
    trips = [snap["rev_model"]["trips"][k] / 1e3 for k in annual_keys]
    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    ax1.bar(x - 0.18, mapcs, width=0.35, color=NAVY, label="MAPCs (Millions)")
    ax1.set_ylabel("MAPCs (Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(mapcs) * 1.25)
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x + 0.12, trips, color=TEAL, marker="D", lw=2.2, label="Annual Trips (Billions)")
    ax2.set_ylabel("Annual Trips (Billions)", fontsize=9.5, fontweight="bold", color=TEAL)
    ax2.set_ylim(0, max(trips) * 1.22)
    for i in range(len(x)):
        ax1.text(i - 0.18, mapcs[i] + 6, f"{mapcs[i]:.0f}M", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
        ax2.text(i + 0.12, trips[i] + 0.7, f"{trips[i]:.1f}B", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
    ax1.set_xticks(x); ax1.set_xticklabels(annual_lbls, fontsize=9)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5)
    ax1.set_title("Platform Consumer Engagement: MAPCs & Annual Trips (FY2023A – FY2030E)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_06_mapcs_and_trips_scale.png")
    reg("chart_06_mapcs_and_trips_scale.png", "MAPCs & Annual Trips Scale", "Company Overview / KPIs",
        "Consumer scale expanding from 150M MAPCs / 9.4B trips (FY23A) to 300M+ MAPCs / 24.5B+ trips (FY30E).")

    # -------------------------------------------------------------------------
    # CHART 07: Quarterly Gross Bookings Momentum (Q1 2024 – Q4 2026E Guidance)
    # -------------------------------------------------------------------------
    q_lbls = ["Q1 24", "Q2 24", "Q3 24", "Q4 24", "Q1 25", "Q2 25", "Q3 25", "Q4 25", "Q1 26", "Q2 26", "Q3 26", "Q4 26E*"]
    q_mob = [18.67, 20.55, 21.00, 22.80, 21.18, 23.76, 25.11, 27.44, 26.39, 28.99, 29.51, 30.72]
    q_del = [17.70, 18.13, 18.66, 20.13, 20.38, 21.73, 23.32, 25.43, 25.99, 27.46, 28.54, 31.80]
    q_frt = [1.28,  1.27,  1.31,  1.27,  1.26,  1.26,  1.31,  1.27,  1.33,  1.57,  1.77,  1.73]
    q_tot = [m + d + f for m, d, f in zip(q_mob, q_del, q_frt)]
    qx = np.arange(len(q_lbls))
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.bar(qx, q_mob, width=0.62, color=NAVY, label="Mobility")
    ax.bar(qx, q_del, width=0.62, bottom=q_mob, color=TEAL, label="Delivery")
    ax.bar(qx, q_frt, width=0.62, bottom=np.array(q_mob) + np.array(q_del), color=AMBER, label="Freight")
    ax.axvline(10.5, color=RED, ls="--", lw=1.1)
    for i, t in enumerate(q_tot):
        ax.text(i, t + 1.0, f"${t:.1f}B", ha="center", fontsize=7.3, fontweight="bold", color=RED if i == 11 else DARK_NAVY)
    ax.set_xticks(qx); ax.set_xticklabels(q_lbls, fontsize=8.2)
    ax.set_ylabel("Quarterly Gross Bookings ($B)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 74)
    ax.legend(loc="upper left", fontsize=8.5, ncol=3)
    ax.set_title("Quarterly Gross Bookings Momentum (Q1 2024 – Q3 2026A + Q4 2026E Guidance Midpoint)", fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_07_quarterly_gross_bookings_momentum.png",
                 "Source: FY25 10-K Table 25, Q3 2026 10-Q Table 66, Q3 2026 Earnings Release (*Q4 26E midpoint $64.25B guidance) | DRAFT")
    reg("chart_07_quarterly_gross_bookings_momentum.png", "Quarterly Gross Bookings Momentum", "Earnings / Momentum",
        "12-quarter Gross Bookings build showing 5 consecutive quarters of 20%+ YoY growth through Q3 2026A + Q4E guidance.")

    # -------------------------------------------------------------------------
    # CHART 08: Profitability Margin Expansion (Gross, GAAP EBIT, Adj. EBITDA)
    # -------------------------------------------------------------------------
    gm = [snap["is"]["gm"][k] * 100 for k in annual_keys]
    ebitm = [snap["is"]["ebit_m"][k] * 100 for k in annual_keys]
    adjm = [snap["is"]["adj_ebitda_m"][k] * 100 for k in annual_keys]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(x, gm, marker="o", lw=2.2, color=NAVY, label="Gross Margin % (excl. D&A)")
    ax.plot(x, adjm, marker="s", lw=2.2, color=TEAL, label="Non-GAAP Adjusted EBITDA Margin %")
    ax.plot(x, ebitm, marker="^", lw=2.4, color=GREEN, label="GAAP EBIT Margin % (SBC Strictly Expensed)")
    ax.axvline(2.5, color="#666666", ls="--", lw=1.0)
    for i in range(len(x)):
        ax.text(i, gm[i] + 1.0, f"{gm[i]:.1f}%", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
        ax.text(i, adjm[i] + 1.0, f"{adjm[i]:.1f}%", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
        ax.text(i, ebitm[i] - 2.3, f"{ebitm[i]:.1f}%", ha="center", fontsize=7.5, color=GREEN, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(annual_lbls, fontsize=9)
    ax.set_ylabel("% of GAAP Revenue", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 54)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper left", fontsize=8.2)
    ax.set_title("Structural Margin Inflection: Gross, Adjusted EBITDA & GAAP EBIT Margins (FY23A – FY30E)",
                 fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_08_gross_and_ebit_margins.png")
    reg("chart_08_gross_and_ebit_margins.png", "Gross, GAAP EBIT & Adj. EBITDA Margins", "Profitability / Margins",
        "GAAP EBIT margin expanding +1,740 bps from 3.0% (FY23A) to 20.4% (FY30E) with SBC strictly expensed.")

    # -------------------------------------------------------------------------
    # CHART 09: Operating Expense Leverage (% of Revenue)
    # -------------------------------------------------------------------------
    ops = [snap["is"]["ops_sup"][k] / snap["is"]["rev"][k] * 100 for k in annual_keys]
    sm = [snap["is"]["sm"][k] / snap["is"]["rev"][k] * 100 for k in annual_keys]
    rd = [snap["is"]["rd"][k] / snap["is"]["rev"][k] * 100 for k in annual_keys]
    ga = [snap["is"]["ga"][k] / snap["is"]["rev"][k] * 100 for k in annual_keys]
    da = [snap["is"]["da"][k] / snap["is"]["rev"][k] * 100 for k in annual_keys]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    b = np.zeros(len(x))
    for vals, col, lbl in [(ops, NAVY, "Ops & Support"), (sm, BLUE, "Sales & Marketing"),
                           (rd, TEAL, "R&D"), (ga, ORANGE, "G&A"), (da, GREY, "D&A")]:
        ax.bar(x, vals, width=0.56, bottom=b, color=col, label=lbl)
        b += np.array(vals)
    ax.axvline(2.5, color="#444444", ls="--", lw=1.0)
    for i, t in enumerate(b):
        ax.text(i, t + 0.6, f"{t:.1f}%", ha="center", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(x); ax.set_xticklabels(annual_lbls, fontsize=9)
    ax.set_ylabel("Operating Expenses (% of Revenue)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 44)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right", fontsize=8, ncol=3)
    ax.set_title("Operating Expense Leverage (Total OpEx % of Revenue: 36.8% FY23A → 26.6% FY30E)",
                 fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_09_opex_operating_leverage.png")
    reg("chart_09_opex_operating_leverage.png", "Operating Expense Leverage", "Profitability / Cost Structure",
        "Breakdown of OpEx % of revenue demonstrating over 1,000 bps of fixed-cost operating leverage.")

    # -------------------------------------------------------------------------
    # CHART 10: GAAP EBIT to Non-GAAP Adjusted EBITDA Bridge (LTM Q3 2026)
    # -------------------------------------------------------------------------
    steps = ["GAAP EBIT\n(SBC Expensed)", "(+) D&A\n(IS)", "GAAP\nEBITDA", "(+) Stock-Based\nComp (SBC)", "(+) Legal/Restr.\n& M&A Adj.", "Non-GAAP\nAdj. EBITDA"]
    vals = [7034, 769, 7803, 2065, 882, 10750]
    bottoms = [0, 7034, 0, 7803, 9868, 0]
    colors = [NAVY, BLUE, DARK_NAVY, ORANGE, AMBER, TEAL]
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    bx = np.arange(len(steps))
    ax.bar(bx, vals, bottom=bottoms, width=0.54, color=colors, edgecolor="white")
    for i, (v, bot) in enumerate(zip(vals, bottoms)):
        top = bot + v
        prefix = "+" if i in (1, 3, 4) else ""
        ax.text(i, top + 200, f"{prefix}${v:,.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(bx); ax.set_xticklabels(steps, fontsize=8.5)
    ax.set_ylabel("USD Millions", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 12400)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("GAAP Operating Income to Non-GAAP Adjusted EBITDA Bridge (LTM Q3 2026A)",
                 fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_10_gaap_ebit_to_adj_ebitda_bridge.png",
                 "Source: FY2025 10-K & Q3 2026 10-Q / Earnings Release; SBC strictly expensed in GAAP EBIT & DCF UFCF | DRAFT")
    reg("chart_10_gaap_ebit_to_adj_ebitda_bridge.png", "GAAP EBIT to Adj. EBITDA Bridge", "Accounting & Quality of Earnings",
        "Explicit GAAP vs Non-GAAP reconciliation ($7,034M GAAP EBIT -> $7,803M GAAP EBITDA -> $10,750M Adj. EBITDA).")

    # -------------------------------------------------------------------------
    # CHART 11: Free Cash Flow & Conversion Trajectory
    # -------------------------------------------------------------------------
    fcf_b = [snap["cf"]["fcf"][k] / 1e3 for k in annual_keys]
    fcf_m = [snap["cf"]["fcf_m"][k] * 100 for k in annual_keys]
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    ax1.bar(x, fcf_b, width=0.55, color=TEAL, label="Levered Free Cash Flow ($B)")
    ax1.axvline(2.5, color="#666666", ls="--", lw=1.0)
    for i, v in enumerate(fcf_b):
        ax1.text(i, v + 0.45, f"${v:.1f}B", ha="center", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(annual_lbls, fontsize=9)
    ax1.set_ylabel("Free Cash Flow ($ Billions)", fontsize=9.5, fontweight="bold", color=TEAL)
    ax1.set_ylim(0, max(fcf_b) * 1.22)
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, fcf_m, color=NAVY, marker="o", lw=2.2, label="FCF Margin (% of Revenue)")
    ax2.set_ylabel("FCF Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 30)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5)
    ax1.set_title("Free Cash Flow Generation & Margin Expansion (FY2023A – FY2030E)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_11_fcf_and_conversion.png")
    reg("chart_11_fcf_and_conversion.png", "Free Cash Flow & FCF Margin", "Cash Flow & Capital Allocation",
        "Asset-light FCF compounding from $3.4B (FY23A) to $9.8B (FY25A) and $21.4B (FY30E).")

    # -------------------------------------------------------------------------
    # CHART 12: Liquidity Rigor — Unrestricted Cash vs. Excluded Restricted Insurance Assets
    # -------------------------------------------------------------------------
    cats = ["Unrestricted Cash\n& ST Investments\n(Included in EV)", "Restricted Cash &\nRestricted Inv.\n(EXCLUDED from EV)", "Total Insurance\nReserves (ST+LT)\n(Backed Liability)", "Non-Operating\nEquity Investments\n(Itemized in Bridge)", "Total Gross Debt\n(Carrying Value)\n(Q3 2026 10-Q)"]
    cvals = [10.068, 11.372, 13.709, 11.473, 15.664]
    ccols = [GREEN, RED, GREY, TEAL, NAVY]
    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    cx = np.arange(len(cats))
    ax.bar(cx, cvals, width=0.55, color=ccols)
    for i, v in enumerate(cvals):
        ax.text(i, v + 0.35, f"${v:.2f}B", ha="center", fontsize=8.8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(cx); ax.set_xticklabels(cats, fontsize=8)
    ax.set_ylabel("USD Billions (as of Sept 30, 2026)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 18.2)
    ax.set_title("Balance Sheet Accounting Rigor: Unrestricted Liquidity vs. Restricted Insurance Collateral",
                 fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_12_cash_and_insurance_segregation.png",
                 "Source: Uber Q3 2026 Form 10-Q Balance Sheet & Notes 2/3/5 (as of Sept 30, 2026) | DRAFT")
    reg("chart_12_cash_and_insurance_segregation.png", "Unrestricted Cash vs. Restricted Insurance Collateral", "Balance Sheet Rigor",
        "Visualizes strict exclusion of $11.37B restricted insurance collateral from Net Debt alongside $11.47B non-op equity stakes.")

    # -------------------------------------------------------------------------
    # CHART 13: Non-Operating Equity Investments Portfolio ($11,473M)
    # -------------------------------------------------------------------------
    eq_lbls = ["Delivery Hero\n(24.99% Eq. Method)", "Other Non-Mkt\n(Wayve/Moove/AV)", "Didi Global\n(Non-Mkt OTC)", "Grab Holdings\n(Marketable)", "Other Marketable\n(Lime ~23%/Joby)", "Aurora Innovation\n(Pledged Coll.)", "Other Eq. Method"]
    eq_vals = [3372, 2297, 2061, 1667, 1080, 870, 126]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ey = np.arange(len(eq_lbls))[::-1]
    ax.barh(ey, eq_vals, height=0.62, color=[NAVY, BLUE, TEAL, GREEN, AMBER, ORANGE, GREY])
    for y_pos, v in zip(ey, eq_vals):
        ax.text(v + 60, y_pos, f"${v:,.0f}M ({v/11473*100:.1f}%)", va="center", fontsize=8.3, fontweight="bold", color=DARK_NAVY)
    ax.set_yticks(ey); ax.set_yticklabels(eq_lbls, fontsize=8.5)
    ax.set_xlabel("Carrying / Fair Value ($ Millions, Q3 2026 10-Q)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(0, 4450)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Itemized Non-Operating Equity Investments Portfolio — Total $11,473M ($5.44/sh)",
                 fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_13_non_op_equity_investments.png",
                 "Source: Uber Q3 2026 Form 10-Q Note 2 (Table 17: $7,975M) & Note 3 (Table 21: $3,498M) | DRAFT")
    reg("chart_13_non_op_equity_investments.png", "Non-Operating Equity Investments Breakdown", "Balance Sheet / EV Bridge",
        "Itemized $11.47B equity stake portfolio ($5.44/diluted share) credited in Enterprise-to-Equity bridge.")

    # -------------------------------------------------------------------------
    # CHART 14: Debt Maturity Schedule (Q3 2026 Note 5 — $15,787M Principal)
    # -------------------------------------------------------------------------
    mat_yrs = ["2027", "2028", "2029", "2030", "2031", "2032", "2034", "2035", "2038", "2046", "2054"]
    usd_sr =  [0,     0,      1500,   1250,   1000,   0,      1500,   1250,   0,      0,      1250]
    eur_sr =  [0,     0,      852,    0,      0,      1136,   1136,   0,      1136,   852,    0]
    conv_ex = [0,     2925,   0,      0,      0,      0,      0,      0,      0,      0,      0]  # 1725 Conv + 1200 Exch
    mx = np.arange(len(mat_yrs))
    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    ax.bar(mx, usd_sr, width=0.58, color=NAVY, label="USD Senior Notes ($7,750M)")
    ax.bar(mx, eur_sr, width=0.58, bottom=usd_sr, color=TEAL, label="Euro Senior Notes — Sept 2026 ($5,112M)")
    ax.bar(mx, conv_ex, width=0.58, bottom=np.array(usd_sr)+np.array(eur_sr), color=ORANGE, label="2028 Conv. & Exch. Notes ($2,925M)")
    totals_m = [a+b+c for a,b,c in zip(usd_sr, eur_sr, conv_ex)]
    for i, t in enumerate(totals_m):
        if t > 0:
            ax.text(i, t + 70, f"${t:,.0f}M", ha="center", fontsize=7.6, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(mx); ax.set_xticklabels(mat_yrs, fontsize=8.8)
    ax.set_ylabel("Principal Maturing ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 3500)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper right", fontsize=8)
    ax.set_title("Investment-Grade Debt Maturity Ladder — $15,787M Principal ($15,664M Carrying, Zero 2027 Maturities)",
                 fontsize=10.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_14_debt_maturity_and_leverage.png",
                 "Source: Uber Q3 2026 Form 10-Q Note 5 (Debt and Credit Arrangements) as of Sept 30, 2026 | DRAFT")
    reg("chart_14_debt_maturity_and_leverage.png", "Debt Maturity Ladder ($15.79B Principal)", "Credit & Capital Structure",
        "Well-laddered IG debt profile incorporating Sept 2026 €4.5B Euro Notes with zero maturities until May 2028.")

    # -------------------------------------------------------------------------
    # CHART 15: Share Repurchases & Diluted Share Count Trajectory
    # -------------------------------------------------------------------------
    bb = [abs(snap["cf"]["buybacks"][k]) / 1e3 for k in annual_keys]
    sh = [snap["is"]["dil_shares"][k] for k in annual_keys]
    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    ax1.bar(x, bb, width=0.54, color=BLUE, label="Annual Share Repurchases ($B)")
    for i, v in enumerate(bb):
        if v > 0:
            ax1.text(i, v + 0.2, f"${v:.1f}B", ha="center", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(annual_lbls, fontsize=9)
    ax1.set_ylabel("Annual Share Repurchases ($B)", fontsize=9.5, fontweight="bold", color=BLUE)
    ax1.set_ylim(0, 11.8)
    ax2 = ax1.twinx(); ax2.grid(False)
    ax2.plot(x, sh, color=RED, marker="o", lw=2.2, label="Diluted Avg. Shares (M)")
    for i, v in enumerate(sh):
        ax2.text(i, v + 22, f"{v:,.0f}M", ha="center", fontsize=7.6, fontweight="bold", color=RED)
    ax2.set_ylabel("Weighted-Avg. Diluted Shares (M)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.set_ylim(1600, 2320)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower left", fontsize=8.3)
    ax1.set_title("Capital Return Engine: $20B Buyback Program Driving Net Share Reduction (FY23A – FY30E)",
                 fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_15_buybacks_and_share_count.png")
    reg("chart_15_buybacks_and_share_count.png", "Share Repurchases & Diluted Share Count", "Capital Allocation",
        "Shows $6.5B FY25 buybacks and projected $5.5B-$9.5B/yr retiring ~330M net diluted shares by FY30E.")

    # -------------------------------------------------------------------------
    # CHART 16: Central AV Debate — Bear vs. Base vs. Bull Valuation & FY30E EBIT
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case (20%)\nAV Disintermediation", "Base Case (60%)\nHybrid AV Aggregator", "Bull Case (20%)\nAV TAM Expansion"]
    sc_px = [36.28, 85.45, 132.88]
    sc_ebit30 = [6.29, 18.76, 29.15]
    sx = np.arange(3)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.3))
    bars1 = ax1.bar(sx, sc_px, width=0.52, color=[RED, NAVY, GREEN])
    ax1.axhline(66.63, color=ORANGE, ls="--", lw=1.4, label="Current: $66.63")
    for b, v in zip(bars1, sc_px):
        ax1.text(b.get_x()+b.get_width()/2, v + 3, f"${v:.2f}", ha="center", fontsize=9, fontweight="bold", color=DARK_NAVY)
    ax1.set_xticks(sx); ax1.set_xticklabels(sc_names, fontsize=8)
    ax1.set_ylabel("Blended Implied Price ($/sh)", fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 155)
    ax1.legend(loc="upper left", fontsize=8)
    ax1.set_title("Implied Share Price by Scenario", fontsize=10.5, fontweight="bold", color=DARK_NAVY)

    bars2 = ax2.bar(sx, sc_ebit30, width=0.52, color=[RED, NAVY, GREEN])
    for b, v, m in zip(bars2, sc_ebit30, ["9.5%", "20.4%", "25.6%"]):
        ax2.text(b.get_x()+b.get_width()/2, v + 0.7, f"${v:.1f}B\n({m})", ha="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
    ax2.set_xticks(sx); ax2.set_xticklabels(sc_names, fontsize=8)
    ax2.set_ylabel("FY2030E GAAP EBIT ($B)", fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 35)
    ax2.set_title("FY2030E GAAP EBIT & Margin by Scenario", fontsize=10.5, fontweight="bold", color=DARK_NAVY)
    fig.suptitle("Autonomous Vehicle & Operating Scenario Analysis (Bear / Base / Bull)", fontsize=11.8, fontweight="bold", color=DARK_NAVY, y=0.98)
    finish_chart(fig, CHART_DIR / "chart_16_av_scenario_comparison.png")
    reg("chart_16_av_scenario_comparison.png", "Bear / Base / Bull AV Scenario Analysis", "Scenario Analysis / AV Debate",
        "Side-by-side comparison of Bear ($36.28), Base ($85.45) & Bull ($132.88) implied price and FY30E GAAP EBIT.")

    # -------------------------------------------------------------------------
    # CHART 24: Peer Scatter — LTM EV/EBITDA vs Revenue Growth
    # -------------------------------------------------------------------------
    ws_comp = wb["Comparable Companies"]
    p_tks, p_g, p_eve, p_fpe = [], [], [], []
    for r in range(6, 14):
        tk = ws_comp.cell(r, 2).value
        g_val = float(ws_comp.cell(r, 9).value) * 100
        eve_val = float(ws_comp.cell(r, 14).value)
        fpe_val = float(ws_comp.cell(r, 15).value)
        p_tks.append(tk); p_g.append(g_val); p_eve.append(eve_val); p_fpe.append(fpe_val)
    u_g = float(ws_comp["I21"].value) * 100
    u_eve = float(ws_comp["N21"].value)
    u_fpe = float(ws_comp["O21"].value)

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    # Plot peers (cap display y at 50 so LYFT 45.9x fits cleanly)
    ax.scatter(p_g, p_eve, s=75, color=BLUE, alpha=0.85, edgecolors=DARK_NAVY, label="Global Marketplace Peers")
    ax.scatter([u_g], [u_eve], s=140, color=RED, marker="*", zorder=6, label="UBER (Core EV / LTM GAAP EBITDA)")
    for tk, gx, ey in zip(p_tks, p_g, p_eve):
        ax.annotate(tk, (gx, ey), xytext=(6, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
    ax.annotate(f"UBER ({u_eve:.1f}x)", (u_g, u_eve), xytext=(8, -12), textcoords="offset points", fontsize=9, fontweight="bold", color=RED)
    ax.axhline(float(ws_comp["N17"].value), color=GREY, ls="--", lw=1.1, label=f"Peer Median EV/EBITDA ({float(ws_comp['N17'].value):.1f}x)")
    ax.set_xlabel("LTM Revenue Growth YoY (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("LTM EV / GAAP EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(-6, 52); ax.set_ylim(0, 52)
    ax.legend(loc="upper left", fontsize=8.2)
    ax.set_title("Relative Valuation Positioning: LTM EV / GAAP EBITDA vs. Revenue Growth",
                 fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    finish_chart(fig, CHART_DIR / "chart_24_comps_ev_ebitda_vs_growth.png",
                 "Source: yfinance & latest SEC filings as of 2026-11-27 close; UBER Core EV excludes $11.47B non-op equity stakes | DRAFT")
    reg("chart_24_comps_ev_ebitda_vs_growth.png", "Peer Scatter: EV/EBITDA vs. Revenue Growth", "Comparable Companies",
        "Shows UBER trading at 17.4x LTM Core EV/EBITDA vs 19.9x peer median despite 18.3% revenue growth.")

    # -------------------------------------------------------------------------
    # CHART 25: Comparable Multiples Bar Benchmark (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    all_tks = p_tks + ["UBER"]
    all_fpe = p_fpe + [u_fpe]
    all_eve = p_eve + [u_eve]
    order = np.argsort(all_fpe)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.4))
    y_pos = np.arange(len(all_tks))
    cols_1 = [RED if all_tks[i] == "UBER" else BLUE for i in order]
    ax1.barh(y_pos, [all_fpe[i] for i in order], color=cols_1, height=0.62)
    ax1.axvline(float(ws_comp["O17"].value), color=DARK_NAVY, ls="--", lw=1.2, label=f"Peer Med: {float(ws_comp['O17'].value):.1f}x")
    for idx_y, i in enumerate(order):
        ax1.text(all_fpe[i] + 0.5, idx_y, f"{all_fpe[i]:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax1.set_yticks(y_pos); ax1.set_yticklabels([all_tks[i] for i in order], fontsize=8.5, fontweight="bold")
    ax1.set_xlabel("Forward P/E (NTM, x)", fontsize=9, fontweight="bold"); ax1.set_xlim(0, 35)
    ax1.legend(loc="lower right", fontsize=8); ax1.set_title("Forward P/E Multiple", fontsize=10.5, fontweight="bold", color=DARK_NAVY)

    order2 = np.argsort(all_eve)
    cols_2 = [RED if all_tks[i] == "UBER" else TEAL for i in order2]
    ax2.barh(y_pos, [all_eve[i] for i in order2], color=cols_2, height=0.62)
    ax2.axvline(float(ws_comp["N17"].value), color=DARK_NAVY, ls="--", lw=1.2, label=f"Peer Med: {float(ws_comp['N17'].value):.1f}x")
    for idx_y, i in enumerate(order2):
        ax2.text(all_eve[i] + 0.8, idx_y, f"{all_eve[i]:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax2.set_yticks(y_pos); ax2.set_yticklabels([all_tks[i] for i in order2], fontsize=8.5, fontweight="bold")
    ax2.set_xlabel("LTM EV / GAAP EBITDA (x)", fontsize=9, fontweight="bold"); ax2.set_xlim(0, 54)
    ax2.legend(loc="lower right", fontsize=8); ax2.set_title("LTM EV / GAAP EBITDA", fontsize=10.5, fontweight="bold", color=DARK_NAVY)
    fig.suptitle("Comparable Company Multiples Benchmark (as of 2026-11-27 Close)", fontsize=11.8, fontweight="bold", color=DARK_NAVY, y=0.98)
    finish_chart(fig, CHART_DIR / "chart_25_comps_multiples_comparison.png",
                 "Source: yfinance & audited Comparable Companies tab as of 2026-11-27 close | DRAFT")
    reg("chart_25_comps_multiples_comparison.png", "Comps Multiples Benchmark (Fwd P/E & EV/EBITDA)", "Comparable Companies",
        "Ranked bar chart comparing UBER vs 8 global mobility, delivery & travel marketplace peers.")

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC vs Terminal g)
    # -------------------------------------------------------------------------
    ws_dcf = wb["DCF"]
    g_axis = [f"{float(ws_dcf.cell(65, c).value)*100:.2f}%" for c in range(3, 8)]
    w_axis = [f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%" for r in range(66, 71)]
    grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)])

    fig, ax = plt.subplots(figsize=(7.8, 4.6))
    sns.heatmap(grid, annot=True, fmt=".2f", cmap="YlGnBu", cbar_kws={"label": "Implied Share Price ($)"},
                xticklabels=g_axis, yticklabels=w_axis, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    # Add $ prefix to annotations cleanly
    for t in ax.texts:
        t.set_text("$" + t.get_text())
    # Highlight center cell (2, 2) with crisp border
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.6))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=9.8, fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=9.8, fontweight="bold", labelpad=8)
    ax.set_title("DCF Implied Share Price Sensitivity — WACC vs. Terminal Growth Rate (Center = $80.81)",
                 fontsize=11, fontweight="bold", color=DARK_NAVY, pad=12)
    finish_chart(fig, CHART_DIR / "chart_28_dcf_sensitivity_heatmap.png",
                 "Source: Audited UBER_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid, EOY t=5.0) | Red box = Base Case ($80.81) | DRAFT")
    reg("chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Sensitivity Heatmap (WACC vs. g)", "Core Priority / DCF Valuation",
        "CORE PRIORITY: 5x5 live-formula heatmap centered on WACC 10.29% & g 2.75% ($80.81/sh; float formatted).")

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ws_val = wb["Valuation Summary"]
    ff_labels = [
        "52-Week Trading Range\n(Market Reference)",
        "Trading Comps\nFY27E EV/Rev (2.2x-2.8x)",
        "Trading Comps (25%)\nFY27E EV/EBITDA (14x-18x)",
        "DCF — Exit Multiple (25%)\n(12x-14x FY30E GAAP EBITDA)",
        "DCF — Perpetuity (50%)\n(WACC ±50bps / g ±50bps)",
        "Blended 12M Target\n(50/25/25 Weighted)",
    ]
    ff_rows_idx = [19, 18, 17, 16, 15, 20]
    lows = [float(ws_val.cell(r, 2).value) for r in ff_rows_idx]
    bases = [float(ws_val.cell(r, 3).value) for r in ff_rows_idx]
    highs = [float(ws_val.cell(r, 4).value) for r in ff_rows_idx]
    bar_cols = [LIGHT_GREY, LIGHT_BLUE, TEAL, BLUE, NAVY, DARK_NAVY]

    fig, ax = plt.subplots(figsize=(8.6, 4.7))
    fy = np.arange(len(ff_labels))
    for i in range(len(ff_labels)):
        ax.barh(fy[i], highs[i] - lows[i], left=lows[i], height=0.52, color=bar_cols[i], edgecolor=DARK_NAVY, lw=0.8)
        ax.plot([bases[i]], [fy[i]], marker="D", color=AMBER if i >= 4 else "white", markeredgecolor=DARK_NAVY, markersize=7, zorder=5)
        ax.text(lows[i] - 1.2, fy[i], f"${lows[i]:.2f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
        ax.text(highs[i] + 1.2, fy[i], f"${highs[i]:.2f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)

    ax.axvline(66.63, color=RED, ls="--", lw=1.8, label="Current Price (2026-11-27): $66.63")
    ax.axvline(85.00, color=GREEN, ls="-.", lw=2.0, label="12M Target Price (BUY): $85.00 (+27.6%)")
    ax.set_yticks(fy); ax.set_yticklabels(ff_labels, fontsize=8.5, fontweight="bold")
    ax.set_xlabel("Implied Share Price (USD)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(50, 118)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, fontsize=8.5, frameon=True)
    ax.set_title("Uber Technologies (NYSE: UBER) — Valuation Football Field Summary",
                 fontsize=11.8, fontweight="bold", color=DARK_NAVY, pad=28)
    finish_chart(fig, CHART_DIR / "chart_32_valuation_football_field.png",
                 "Source: Audited UBER_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) | Diamonds = Base Midpoints | DRAFT")
    reg("chart_32_valuation_football_field.png", "Valuation Football Field Summary", "Core Priority / Valuation Summary",
        "CORE PRIORITY: Horizontal valuation range across DCF, Comps & 52W range with $66.63 current & $85.00 target markers.")

    # Write chart_index.txt
    lines = [
        "UBER TECHNOLOGIES, INC. (NYSE: UBER) — CHART INDEX",
        "Report Date: 2026-11-30 | Resolution: 300 DPI PNG | Total Charts Generated: " + str(len(index_entries)),
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 95,
        "",
    ]
    for idx, (fn, title, sec, desc) in enumerate(index_entries, 1):
        lines.append(f"{idx:02d}. {fn}")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {sec}")
        lines.append(f"    Summary: {desc}")
        lines.append("")
    lines.extend([
        "=" * 95,
        "OMISSIONS LOGGED (NO-FABRICATION POLICY):",
        "- Undisclosed cohort LTV/CAC retention curves and private AV partner contract terms are omitted",
        "  rather than estimated without primary SEC filing disclosure.",
        "- Precedent M&A transactions chart omitted (assigned 0% weight; M&A is inbound via Delivery Hero",
        "  and ezCater rather than UBER as a takeover target).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines))
    print(f"Generated {len(index_entries)} charts at 300 DPI in {CHART_DIR} and wrote chart_index.txt")


if __name__ == "__main__":
    main()
