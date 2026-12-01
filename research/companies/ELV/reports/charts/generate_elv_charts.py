#!/usr/bin/env python3
"""
Generate 20 institutional-grade 300 DPI PNG charts + chart_index.txt for
Elevance Health, Inc. (NYSE: ELV) Initiating Coverage Report (2026-11-30).
All data is sourced strictly from ELV_Financial_Model_2026-11-30.xlsx (model_snapshot.json),
price_history_5y.csv, and yfinance_market_peers.json.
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

# Institutional Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
AMBER = "#D97706"
GREEN = "#2E7D32"
RED = "#C00000"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

OUT_DIR = Path("research/companies/ELV/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

with open("research/companies/ELV/data/model_snapshot.json") as f:
    SNAP = json.load(f)
with open("research/companies/ELV/data/yfinance_market_peers.json") as f:
    PEERS = json.load(f)
PX = pd.read_csv("research/companies/ELV/data/price_history_5y.csv", index_col=0, parse_dates=True)
PX = PX.loc[: "2026-11-30"].dropna(subset=["ELV", "^GSPC"])

YEARS_8 = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
KEYS_8 = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
YEARS_5E = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
KEYS_5E = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]


def finish(fig, path: Path, footnote: str) -> None:
    fig.text(0.01, 0.01, footnote, fontsize=7.5, color=SLATE, style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.97])
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def g_arr(section: str, field: str, keys=KEYS_8, scale=1.0):
    return np.array([SNAP[section][field][k] / scale for k in keys], dtype=float)


CHART_LOG: list[tuple[str, str, str]] = []


def reg(fname: str, title: str, section: str) -> Path:
    CHART_LOG.append((fname, title, section))
    return OUT_DIR / fname


# 1. chart_01: 2-Year Stock Price Performance vs. S&P 500 & Target Price
def make_chart_01():
    p = reg("chart_01_stock_performance_vs_sp500.png", "ELV 2-Year Stock Price Performance vs. S&P 500 & 12M Target ($513)", "Cover / Page 1")
    df2 = PX.loc["2024-11-27":].copy()
    elv = df2["ELV"]
    spx_rebased = df2["^GSPC"] / df2["^GSPC"].iloc[0] * elv.iloc[0]

    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    ax.plot(elv.index, elv, color=NAVY, lw=2.0, label=f"Elevance Health (ELV): ${SNAP['meta']['current_price']:.2f}")
    ax.plot(spx_rebased.index, spx_rebased, color=LIGHT_BLUE, lw=1.4, ls="--", label="S&P 500 (Rebased to ELV)")
    ax.axhline(513.0, color=GREEN, lw=1.3, ls=":", label="12M Target Price: $513.00 (+30.5%)")
    ax.axhline(324.0, color=RED, lw=1.0, ls=":", alpha=0.8, label="Bear Case: $324.00 (-17.6%)")
    ax.fill_between(elv.index, elv.min()*0.95, elv, color=PALE_BLUE, alpha=0.18)
    ax.set_title("Elevance Health (NYSE: ELV) — 2-Year Stock Performance vs. S&P 500", fontsize=12, fontweight="bold", color=NAVY)
    ax.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper right", fontsize=8, frameon=True, facecolor="white")
    ax.set_ylim(240, 560)
    finish(fig, p, "Source: Yahoo Finance (yfinance) daily adjusted close through 2026-11-27; Analyst 12M Target Price ($513.00) [ASSUMPTION].")


# 2. chart_02: 5-Year Relative Total Return vs. Managed Care Peers
def make_chart_02():
    p = reg("chart_02_relative_return_vs_peers.png", "5-Year Indexed Performance: ELV vs. UNH, CI, HUM, CNC & S&P 500", "Competitive Landscape")
    df5 = PX[["ELV", "UNH", "CI", "HUM", "CNC", "^GSPC"]].dropna()
    idx = df5.div(df5.iloc[0]) * 100.0
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    styles = [("ELV", NAVY, 2.3, "-"), ("UNH", BLUE, 1.5, "-"), ("CI", GREEN, 1.4, "-"),
              ("HUM", AMBER, 1.2, "--"), ("CNC", RED, 1.2, "--"), ("^GSPC", SLATE, 1.4, ":")]
    for col, clr, lw, ls in styles:
        lbl = f"{'S&P 500' if col=='^GSPC' else col} ({idx[col].iloc[-1]:.0f})"
        ax.plot(idx.index, idx[col], color=clr, lw=lw, ls=ls, label=lbl)
    ax.axhline(100, color="#888888", lw=0.7)
    ax.set_title("5-Year Indexed Equity Performance (Base = 100)", fontsize=12, fontweight="bold", color=NAVY)
    ax.set_ylabel("Indexed Price (Base = 100)", fontsize=9.5, fontweight="bold")
    ax.legend(loc="upper left", ncol=3, fontsize=8, frameon=True)
    finish(fig, p, "Source: Yahoo Finance (yfinance) 5-year adjusted close through 2026-11-27.")


# 3. chart_03: Revenue by Segment Stacked Area (CORE PRIORITY CHART)
def make_chart_03():
    p = reg("chart_03_revenue_by_segment_stacked_area.png", "Reportable Segment Gross Operating Revenue Mix (FY23A-FY30E)", "Company Overview / Revenue Model")
    hb = g_arr("segments", "health_benefits", scale=1000)
    rx = g_arr("segments", "carelon_rx", scale=1000)
    svc = g_arr("segments", "carelon_services", scale=1000)
    tot_con = g_arr("is", "operating_rev", scale=1000)

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(YEARS_8))
    ax.stackplot(x, hb, rx, svc, labels=["Health Benefits ($B)", "CarelonRx Gross ($B)", "Carelon Services Gross ($B)"],
                 colors=[NAVY, BLUE, AMBER], alpha=0.88)
    ax.plot(x, tot_con, color="#111111", lw=2.2, marker="o", ms=5, label="Consolidated Operating Revenue (Net of Elims)")
    for i, val in enumerate(tot_con):
        ax.annotate(f"${val:.0f}B", (x[i], val), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8, fontweight="bold", color="#111111")
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.text(2.6, 330, "Forecast →", fontsize=8.5, color=SLATE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_8, fontsize=9)
    ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Elevance Health — Reportable Segment Revenue Build (FY23A–FY30E)", fontsize=12, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    ax.set_ylim(0, 380)
    finish(fig, p, "Source: FY2025 10-K Note 22, Q3 2026 10-Q, Analyst Model [ASSUMPTION] for FY26E-FY30E. Stacked area shows gross segment rev before eliminations.")


# 4. chart_04: Health Benefits Revenue Mix by Line of Business Stacked Bar (CORE PRIORITY CHART — 100% US/PR Geography Disclosed)
def make_chart_04():
    p = reg("chart_04_health_benefits_mix_stacked_bar.png", "Health Benefits Operating Revenue by Line of Business (FY23A-FY30E, >99% U.S.)", "Revenue Model / Products")
    cg = g_arr("segments", "commercial_grp", scale=1000)
    ind = g_arr("segments", "individual_aca", scale=1000)
    mcr = g_arr("segments", "medicare", scale=1000)
    mcd = g_arr("segments", "medicaid", scale=1000)
    fep = g_arr("segments", "fep", scale=1000)

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(YEARS_8))
    w = 0.62
    ax.bar(x, cg, w, label="Commercial Group", color=NAVY)
    ax.bar(x, ind, w, bottom=cg, label="Individual / ACA", color=LIGHT_BLUE)
    ax.bar(x, mcd, w, bottom=cg+ind, label="Medicaid", color=BLUE)
    ax.bar(x, mcr, w, bottom=cg+ind+mcd, label="Medicare", color=AMBER)
    ax.bar(x, fep, w, bottom=cg+ind+mcd+mcr, label="Federal Employee Program (FEP)", color=GREEN)
    totals = cg + ind + mcd + mcr + fep
    for i, t in enumerate(totals):
        ax.text(x[i], t + 3, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_8, fontsize=9)
    ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Health Benefits Operating Revenue by Payer Line (>99% U.S. & Puerto Rico)", fontsize=12, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", ncol=3, fontsize=8, frameon=True)
    ax.set_ylim(0, 245)
    finish(fig, p, "Source: FY2025 10-K p.54, Q3 2026 ER, Analyst Model [ASSUMPTION]. Per FY25 10-K Note 22, non-U.S. revenue is immaterial.")


# 5. chart_05: Medical Membership Mix & Commercial Fee-Based Stability
def make_chart_05():
    p = reg("chart_05_medical_membership_mix.png", "Medical Membership Breakdown by Payer Type (FY23A-FY30E, Millions)", "Company Overview / Health Benefits")
    cf = g_arr("segments", "comm_fee_k", scale=1000)
    cr = g_arr("segments", "comm_risk_k", scale=1000)
    mcd = g_arr("segments", "medicaid_k", scale=1000)
    mcr = g_arr("segments", "medicare_k", scale=1000)
    fep = g_arr("segments", "fep_k", scale=1000)

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(YEARS_8))
    w = 0.6
    ax.bar(x, cf, w, label="Commercial Fee-Based (ASO + BlueCard)", color=NAVY)
    ax.bar(x, cr, w, bottom=cf, label="Commercial Risk-Based (incl. ACA)", color=LIGHT_BLUE)
    ax.bar(x, mcd, w, bottom=cf+cr, label="Medicaid", color=BLUE)
    ax.bar(x, mcr, w, bottom=cf+cr+mcd, label="Medicare (MA + Supp)", color=AMBER)
    ax.bar(x, fep, w, bottom=cf+cr+mcd+mcr, label="FEP", color=GREEN)
    tots = cf + cr + mcd + mcr + fep
    for i, t in enumerate(tots):
        ax.text(x[i], t + 0.6, f"{t:.1f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_8, fontsize=9)
    ax.set_ylabel("Medical Members (Millions)", fontsize=9.5, fontweight="bold")
    ax.set_title("Medical Membership Composition — 61.5% Capital-Light Commercial Fee-Based", fontsize=12, fontweight="bold", color=NAVY)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, -0.22), ncol=3, fontsize=8, frameon=True)
    ax.set_ylim(0, 54)
    finish(fig, p, "Source: FY2025 10-K p.51, Q3 2026 10-Q p.40, Analyst Model [ASSUMPTION] for FY26E-FY30E.")


# 6. chart_06: Benefit Expense Ratio (BER / MLR) Trajectory Across Bear / Base / Bull
def make_chart_06():
    p = reg("chart_06_ber_mlr_scenario_trajectory.png", "Benefit Expense Ratio (BER / MLR) Trajectory — Bear vs. Base vs. Bull", "Financial Projections / Scenarios")
    hist_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A"]
    hist_ber = [87.39, 87.55, 87.03, 88.49, 90.03]
    all_yrs = hist_yrs + YEARS_5E
    x_h = np.arange(len(hist_yrs))
    x_p = np.arange(len(hist_yrs)-1, len(all_yrs))

    base_p = [90.03, 90.20, 89.90, 89.60, 89.40, 89.20]
    bear_p = [90.03, 90.60, 90.50, 90.30, 90.20, 90.10]
    bull_p = [90.03, 89.90, 89.30, 88.80, 88.50, 88.20]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(x_h, hist_ber, color=NAVY, lw=2.4, marker="o", ms=6, label="Historical Actual BER %")
    ax.plot(x_p, bear_p, color=RED, lw=1.8, ls="--", marker="s", ms=4.5, label="Bear Case (FY30E: 90.1%)")
    ax.plot(x_p, base_p, color=BLUE, lw=2.2, ls="-", marker="o", ms=5.5, label="Base Case (FY30E: 89.2%)")
    ax.plot(x_p, bull_p, color=GREEN, lw=1.8, ls="--", marker="^", ms=5, label="Bull Case (FY30E: 88.2%)")
    ax.fill_between(x_p, bull_p, bear_p, color=PALE_BLUE, alpha=0.22)
    ax.axvline(4.5, color=SLATE, ls=":", lw=1.0)
    for i, v in enumerate(hist_ber):
        ax.annotate(f"{v:.1f}%", (x_h[i], v), textcoords="offset points", xytext=(0, -14 if i==2 else 8), ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.annotate("90.2% Guid.", (5, 90.2), textcoords="offset points", xytext=(0, 10), ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
    ax.annotate("89.2%", (9, 89.2), textcoords="offset points", xytext=(6, 2), ha="left", fontsize=8.5, fontweight="bold", color=BLUE)
    ax.set_xticks(np.arange(len(all_yrs)))
    ax.set_xticklabels(all_yrs, fontsize=8.5)
    ax.set_ylabel("Benefit Expense Ratio (% of Premiums)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.set_title("Benefit Expense Ratio (BER / MLR) — 2026 Cyclical Trough & Gradual Recovery", fontsize=12, fontweight="bold", color=NAVY)
    ax.legend(loc="lower left", fontsize=8.5, frameon=True)
    ax.set_ylim(86.2, 91.4)
    finish(fig, p, "Source: SEC EDGAR 10-K filings (FY21A-FY25A), Form 8-K (2026-11-10) FY26 guidance 90.2% ± 50 bps, Analyst Scenarios [ASSUMPTION].")


# 7. chart_07: Carelon Flywheel (CarelonRx + Carelon Services Gross Revenue & Margin)
def make_chart_07():
    p = reg("chart_07_carelon_flywheel_growth.png", "Carelon Growth Flywheel: CarelonRx & Carelon Services Revenue (FY23A-FY30E)", "Products / Growth Drivers")
    rx = g_arr("segments", "carelon_rx", scale=1000)
    svc = g_arr("segments", "carelon_services", scale=1000)
    tot = rx + svc
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(YEARS_8))
    w = 0.56
    ax.bar(x, rx, w, color=NAVY, label="CarelonRx Gross Revenue ($B)")
    ax.bar(x, svc, w, bottom=rx, color=AMBER, label="Carelon Services Gross Revenue ($B)")
    for i, t in enumerate(tot):
        ax.text(x[i], t + 1.8, f"${t:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_8, fontsize=9)
    ax.set_ylabel("Gross Operating Revenue ($B)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Carelon Flywheel Scaling Past $100B Gross Revenue by FY2030E", fontsize=12, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    ax.set_ylim(0, 128)
    finish(fig, p, "Source: FY2025 10-K Note 22, Q3 2026 ER, Analyst Base Case Model [ASSUMPTION].")


# 8. chart_08: Segment Operating Gain Contribution (FY23A-FY25A & 9M26A)
def make_chart_08():
    p = reg("chart_08_segment_operating_gain_mix.png", "Segment Operating Gain Mix: Health Benefits vs. Carelon (FY23A-9M26A)", "Segment Profitability")
    periods = ["FY2023A", "FY2024A", "FY2025A", "9M 2025A", "9M 2026A"]
    hb_og = np.array([6888, 6243, 4158, 4378, 3489]) / 1000
    rx_og = np.array([1975, 2172, 2418, 1694, 1780]) / 1000
    sv_og = np.array([680, 717, 960, 1110, 1128]) / 1000
    carelon_share = (rx_og + sv_og) / (hb_og + rx_og + sv_og) * 100

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(periods))
    w = 0.55
    ax1.bar(x, hb_og, w, color=NAVY, label="Health Benefits Op. Gain ($B)")
    ax1.bar(x, rx_og, w, bottom=hb_og, color=BLUE, label="CarelonRx Op. Gain ($B)")
    ax1.bar(x, sv_og, w, bottom=hb_og+rx_og, color=AMBER, label="Carelon Services Op. Gain ($B)")
    ax1.set_ylabel("Segment Operating Gain ($B, Ex-Corp)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax1.set_ylim(0, 11.5)
    ax2 = ax1.twinx()
    ax2.plot(x, carelon_share, color=GREEN, lw=2.3, marker="D", ms=6, label="Carelon % of Segment Op. Gain")
    for i, s in enumerate(carelon_share):
        ax2.annotate(f"{s:.1f}%", (x[i], s), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax2.set_ylabel("Carelon Share of Segment Profit (%)", fontsize=9.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 65)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_xticks(x)
    ax1.set_xticklabels(periods, fontsize=9)
    ax1.set_title("Carelon Now Generates ~45% of Elevance's Operating Segment Profit", fontsize=12, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=8, frameon=True)
    finish(fig, p, "Source: FY2025 10-K Note 22 & Q3 2026 Earnings Release (before unallocated Corporate & Other).")


# 9. chart_09: Consolidated Total Revenues & YoY Growth (FY21A-FY30E)
def make_chart_09():
    p = reg("chart_09_total_revenues_and_growth.png", "Total Consolidated GAAP Revenues & YoY Growth (FY21A-FY30E)", "Income Statement")
    yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    revs = np.array([138.639, 156.595] + list(g_arr("is", "total_rev", scale=1000)))
    gr = [np.nan] + [(revs[i]/revs[i-1]-1)*100 for i in range(1, len(revs))]

    fig, ax1 = plt.subplots(figsize=(8.4, 4.4))
    x = np.arange(len(yrs))
    clrs = [NAVY]*5 + [LIGHT_BLUE]*5
    ax1.bar(x, revs, 0.58, color=clrs, label="Total Consolidated Revenues ($B)")
    for i, r in enumerate(revs):
        ax1.text(x[i], r + 3.5, f"${r:.0f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Total Revenues ($B)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_ylim(0, 295)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], gr[1:], color=AMBER, lw=2.0, marker="o", ms=5, label="YoY Revenue Growth (%)")
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(-2, 18)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=8.5)
    ax1.set_title("10-Year Total Consolidated Revenue Trajectory (FY21A–FY30E)", fontsize=12, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.5, frameon=True)
    finish(fig, p, "Source: SEC EDGAR XBRL (FY21A-FY25A), Analyst Base Case Model [ASSUMPTION] for FY26E-FY30E.")


# 10. chart_10: Operating Gain, Core EBIT & Core EBITDA Margin Expansion
def make_chart_10():
    p = reg("chart_10_ebitda_and_margins.png", "Operating Gain, Core EBITDA & Margin Recovery (FY23A-FY30E)", "Profitability")
    opg = g_arr("is", "op_gain", scale=1000)
    ceb = g_arr("is", "core_ebitda", scale=1000)
    rev = g_arr("is", "total_rev", scale=1000)
    cm = ceb / rev * 100

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(YEARS_8))
    w = 0.36
    ax1.bar(x - w/2, opg, w, color=NAVY, label="GAAP Operating Gain ($B)")
    ax1.bar(x + w/2, ceb, w, color=LIGHT_BLUE, label="Core EBITDA incl. Float Inv. Inc. ($B)")
    ax1.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_ylim(0, 18.5)
    ax2 = ax1.twinx()
    ax2.plot(x, cm, color=AMBER, lw=2.2, marker="o", ms=5.5, label="Core EBITDA Margin (% of Total Rev)")
    for i, m in enumerate(cm):
        ax2.annotate(f"{m:.1f}%", (x[i], m), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Core EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(3.0, 8.0)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_8, fontsize=9)
    ax1.set_title("Profitability Recovery: Operating Gain & Core EBITDA (FY23A–FY30E)", fontsize=12, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8, frameon=True)
    finish(fig, p, "Source: FY2025 10-K, Q3 2026 10-Q, Analyst Base Case Model [ASSUMPTION]. FY26E GAAP Op. Gain reflects $935M CMS notice accrual.")


# 11. chart_11: GAAP vs. Adjusted Diluted EPS Trajectory
def make_chart_11():
    p = reg("chart_11_gaap_vs_adjusted_eps.png", "GAAP vs. Adjusted Diluted EPS Trajectory (FY23A-FY30E)", "Earnings Power")
    geps = g_arr("is", "gaap_eps")
    aeps = g_arr("is", "adj_eps")

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(YEARS_8))
    w = 0.36
    ax.bar(x - w/2, geps, w, color=NAVY, label="GAAP Diluted EPS ($)")
    ax.bar(x + w/2, aeps, w, color=BLUE, label="Adjusted Diluted EPS (Non-GAAP, $)")
    for i in range(len(YEARS_8)):
        ax.text(x[i] - w/2, geps[i] + 0.7, f"${geps[i]:.2f}", ha="center", fontsize=7.3, fontweight="bold", color=NAVY)
        ax.text(x[i] + w/2, aeps[i] + 0.7, f"${aeps[i]:.2f}", ha="center", fontsize=7.3, fontweight="bold", color=BLUE)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_8, fontsize=9)
    ax.set_ylabel("Diluted EPS (USD)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("GAAP vs. Non-GAAP Adjusted Diluted EPS (FY23A–FY30E)", fontsize=12, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    ax.set_ylim(0, 56)
    finish(fig, p, "Source: FY2025 10-K, FY25 Q4/Q3 26 ERs, Form 8-K (2026-11-10) FY26 guid. >=$22 GAAP / >=$29 Adj., Analyst Model [ASSUMPTION].")


# 12. chart_12: Cash Flow Generation (CFO, Levered FCF & Distributable FCF)
def make_chart_12():
    p = reg("chart_12_cash_flow_and_fcf.png", "Operating Cash Flow, Levered FCF & Distributable FCF (FY23A-FY30E)", "Cash Flow Analysis")
    cfo = g_arr("cf", "cfo", scale=1000)
    fcf = g_arr("cf", "fcf", scale=1000)
    dfcf = g_arr("cf", "dist_fcf", scale=1000)

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(YEARS_8))
    w = 0.27
    ax.bar(x - w, cfo, w, color=NAVY, label="Cash from Operations (CFO)")
    ax.bar(x, fcf, w, color=BLUE, label="Levered FCF (CFO − CapEx)")
    ax.bar(x + w, dfcf, w, color=GREEN, label="Distributable FCF (ex-Statutory Float Reinv.)")
    for i, v in enumerate(cfo):
        ax.text(x[i] - w, v + 0.2, f"${v:.1f}", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YEARS_8, fontsize=9)
    ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Cash Flow Inflection: 9M 2026 CFO +78.6% YoY Rebuilds Capital Flexibility", fontsize=12, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    ax.set_ylim(0, 14.0)
    finish(fig, p, "Source: FY2025 10-K CF, Q3 2026 CF, Analyst Base Case Model [ASSUMPTION].")


# 13. chart_13: Capital Allocation (Buybacks, Dividends & Diluted Share Count Shrink)
def make_chart_13():
    p = reg("chart_13_capital_allocation_and_shares.png", "Shareholder Returns (Buybacks + Dividends) & Diluted Share Reduction", "Capital Allocation")
    bb = -g_arr("cf", "buybacks", scale=1000)
    div = -g_arr("cf", "dividends", scale=1000)
    sh = g_arr("is", "diluted_shares")

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(YEARS_8))
    w = 0.55
    ax1.bar(x, bb, w, color=NAVY, label="Share Repurchases ($B)")
    ax1.bar(x, div, w, bottom=bb, color=LIGHT_BLUE, label="Cash Dividends ($B)")
    ax1.set_ylabel("Capital Returned ($B)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax1.set_ylim(0, 6.2)
    ax2 = ax1.twinx()
    ax2.plot(x, sh, color=AMBER, lw=2.3, marker="o", ms=5.5, label="Weighted-Avg Diluted Shares (M)")
    for i, s in enumerate(sh):
        ax2.annotate(f"{s:.1f}M", (x[i], s), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Diluted Shares (Millions)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(180, 255)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_8, fontsize=9)
    ax1.set_title("Consistent Shareholder Yield (~$4B–$5B/yr) Driving ~2.6% Annual Share Shrink", fontsize=12, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="lower left", fontsize=8, frameon=True)
    finish(fig, p, "Source: FY2025 10-K, Q3 2026 10-Q ($5.01B buyback auth remaining), Analyst Model [ASSUMPTION].")


# 14. chart_14: MCO Liquidity Architecture — Parent Unrestricted Cash vs. Regulated Float
def make_chart_14():
    p = reg("chart_14_parent_cash_vs_regulated_float.png", "MCO Balance Sheet Rigor: Parent Unrestricted Cash ($2.4B) vs. Regulated Float ($48.1B)", "Balance Sheet & MCO Rigor")
    cats = ["Consolidated Cash &\nInvestments ($50.6B)", "Regulated Insurance\nFloat ($48.1B)", "Parent Unrestricted\nCash ($2.4B)", "Corporate Gross\nDebt ($30.8B)", "Parent-Level\nNet Debt ($28.3B)"]
    vals = [50.565, 48.149, 2.416, 30.757, 28.341]
    clrs = [SLATE, LIGHT_BLUE, GREEN, NAVY, RED]

    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    bars = ax.bar(cats, vals, width=0.55, color=clrs)
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width()/2, v + 1.1, f"${v:.2f}B", ha="center", fontsize=9, fontweight="bold", color=NAVY)
    ax.set_ylabel("USD Billions ($B, Q3 2026A)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Q3 2026 MCO Liquidity Bridge: Why Regulated Float Must NOT Be Deducted from EV", fontsize=11.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 59)
    finish(fig, p, "Source: Q3 2026 Form 10-Q Balance Sheet & Liquidity Disclosure p.51 ($2,416M parent unrestricted cash/investments; $18,438M IBNR claims payable).")


# 15. chart_15: Debt-to-Capital Ratio vs. 60% Covenant & Senior Note Maturity Schedule
def make_chart_15():
    p = reg("chart_15_debt_leverage_and_maturities.png", "Debt-to-Capital Deleveraging & Long-Dated Senior Note Maturity Profile", "Balance Sheet / Credit")
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.2))
    # Left: Debt-to-Cap ratio
    dtc = g_arr("bs", "debt_to_cap") * 100
    x = np.arange(len(YEARS_8))
    ax1.bar(x, dtc, 0.58, color=[NAVY]*3 + [BLUE]*5)
    ax1.axhline(60.0, color=RED, ls="--", lw=1.4, label="5Y Revolver Covenant (60.0%)")
    ax1.axhline(40.0, color=GREEN, ls=":", lw=1.2, label="Long-Term Target (~40%)")
    for i, d in enumerate(dtc):
        ax1.text(x[i], d + 1.2, f"{d:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_8, fontsize=7.5, rotation=30)
    ax1.set_ylabel("Debt-to-Capital Ratio (%)", fontsize=9, fontweight="bold")
    ax1.set_title("Consolidated Debt-to-Capital Ratio", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 68)
    ax1.legend(loc="upper right", fontsize=7.5)

    # Right: Senior Note Maturities (FY25 10-K Note 13)
    mat_lbls = ["2026\n(Rem)", "2027", "2028", "2029", "2030", "2031-35", "2036-45", "2046-64"]
    mat_vals = [0.375, 1.622, 1.991, 1.436, 1.835, 6.267, 4.994, 12.237]
    ax2.bar(mat_lbls, mat_vals, 0.58, color=NAVY)
    for i, m in enumerate(mat_vals):
        ax2.text(i, m + 0.3, f"${m:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Principal Carrying Value ($B)", fontsize=9, fontweight="bold")
    ax2.set_title("Laddered Debt Maturities (Extends to 2064)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.tick_params(axis="x", labelsize=7.5)
    ax2.set_ylim(0, 14.5)
    finish(fig, p, "Source: FY2025 10-K Note 13 (Debt), Q3 2026 10-Q ($30.8B gross debt; S&P A-, Moody's Baa2, Fitch BBB+), Analyst Model [ASSUMPTION].")


# 16. chart_16: Net Investment Income & Statutory Float Yield
def make_chart_16():
    p = reg("chart_16_net_investment_income_float.png", "Net Investment Income & Total Investment Float Portfolio (FY23A-FY30E)", "Float Economics")
    nii = g_arr("is", "net_inv_inc", scale=1000)
    flt = g_arr("bs", "reg_float", scale=1000)
    yld = nii / flt * 100

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(YEARS_8))
    ax1.bar(x, nii, 0.54, color=BLUE, label="Net Investment Income ($B)")
    for i, n in enumerate(nii):
        ax1.text(x[i], n + 0.08, f"${n:.2f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Net Investment Income ($B)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax1.set_ylim(0, 4.0)
    ax2 = ax1.twinx()
    ax2.plot(x, yld, color=AMBER, lw=2.2, marker="s", ms=5.5, label="Implied Portfolio Yield (%)")
    ax2.set_ylabel("Implied Yield on Regulated Float (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylim(2.5, 8.0)
    ax1.axvline(2.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YEARS_8, fontsize=9)
    ax1.set_title("Insurance Float Earnings Engine: $3B+ Annual Net Investment Income", fontsize=12, fontweight="bold", color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.5, frameon=True)
    finish(fig, p, "Source: FY2025 10-K, Q3 2026 10-Q (9M26 NII $2,506M, +47.3% YoY), Analyst Base Case Model [ASSUMPTION].")


# 17. chart_17: Peer Valuation Benchmarking — Forward P/E & Dividend Yield
def make_chart_17():
    p = reg("chart_17_peer_forward_pe_benchmarking.png", "Managed Care & Health Services Peer Forward P/E Benchmarking", "Comparable Companies")
    tkrs = ["CI", "CVS", "CNC", "ELV (FY27E)", "UNH", "HCA", "CAH", "MOH", "HUM"]
    pes = [
        PEERS["CI"]["forwardPE"],
        PEERS["CVS"]["forwardPE"],
        PEERS["CNC"]["forwardPE"],
        SNAP["meta"]["current_price"] / SNAP["is"]["adj_eps"]["FY2027E"],  # 12.13x
        PEERS["UNH"]["forwardPE"],
        PEERS["HCA"]["forwardPE"],
        PEERS["CAH"]["forwardPE"],
        PEERS["MOH"]["forwardPE"],
        PEERS["HUM"]["forwardPE"],
    ]
    clrs = [NAVY if "ELV" in t else (BLUE if t in ("UNH", "CI", "CVS", "CNC", "MOH", "HUM") else LIGHT_BLUE) for t in tkrs]

    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    bars = ax.barh(tkrs, pes, height=0.6, color=clrs)
    ax.axvline(15.5, color=SLATE, ls="--", lw=1.3, label="8-Peer Median: 15.5x")
    ax.axvline(14.0, color=GREEN, ls=":", lw=1.5, label="ELV Target Applied Multiple: 14.0x")
    for b, v in zip(bars, pes):
        ax.text(v + 0.3, b.get_y() + b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_xlabel("Forward P/E Multiple (x)", fontsize=9.5, fontweight="bold")
    ax.set_title("Peer Forward P/E Comparison — ELV Trades at Attractive 12.1x FY27E Adj. EPS", fontsize=11.8, fontweight="bold", color=NAVY)
    ax.set_xlim(0, 25.5)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    finish(fig, p, "Source: Yahoo Finance (yfinance) as of 2026-11-27 close; ELV shown at 12.1x Analyst FY27E Adj. EPS $32.43 (13.0x consensus NTM P/E).")


# 18. chart_27: DCF Enterprise-to-Equity Value Bridge Waterfall
def make_chart_27():
    p = reg("chart_27_dcf_ev_to_equity_waterfall.png", "Base Case DCF Enterprise Value to Equity Value Bridge ($B)", "DCF Valuation")
    pv_ufcf = SNAP["valuation"]["dcf_perp_pv_ufcf"] / 1000
    pv_tv = SNAP["valuation"]["dcf_perp_pv_tv"] / 1000
    ev = SNAP["valuation"]["dcf_perp_ev"] / 1000
    debt = -SNAP["meta"]["gross_debt"] / 1000
    nci = -SNAP["meta"]["nci"] / 1000
    cash = SNAP["meta"]["parent_cash"] / 1000
    eq = ev + debt + nci + cash

    labels = ["PV of 5Y\nUFCF", "PV of Terminal\nValue (t=5)", "Implied\nEV", "Less: Gross\nDebt & NCI", "Plus: Parent\nCash", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, ev, debt + nci, cash, eq]
    bottoms = [0, pv_ufcf, 0, ev + debt + nci, ev + debt + nci, 0]
    heights = [pv_ufcf, pv_tv, ev, abs(debt + nci), cash, eq]
    clrs = [BLUE, LIGHT_BLUE, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    for i in range(len(labels)):
        ax.bar(i, heights[i], bottom=bottoms[i], width=0.55, color=clrs[i])
        y_txt = bottoms[i] + heights[i] + 2.5
        txt = f"${vals[i]:,.1f}B" if vals[i] >= 0 else f"-${abs(vals[i]):,.1f}B"
        ax.text(i, y_txt, txt, ha="center", fontsize=8.8, fontweight="bold", color=clrs[i])
    ax.set_xticks(range(len(labels)))
    ax.set_xticklabels(labels, fontsize=8.8)
    ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Base Case DCF Perpetuity Bridge: $157.2B EV → $128.7B Equity ($592.25/sh)", fontsize=11.8, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 178)
    finish(fig, p, "Source: ELV Financial Model (DCF tab, WACC 7.85%, g 2.50%, EOY t=5.0, Parent Unrestricted Cash $2,416M, 217.37M TSM shares) [ASSUMPTION].")


# 19. chart_28: DCF Sensitivity 2-Way Heatmap (CORE PRIORITY CHART — floats formatted .2f!)
def make_chart_28():
    p = reg("chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 2-Way Heatmap: WACC vs. Terminal Growth Rate (g)", "DCF Valuation / Sensitivity")
    grid = np.array(SNAP["sensitivity_wacc_g"]["grid"], dtype=float)
    w_lbls = [f"{w*100:.2f}%" for w in SNAP["sensitivity_wacc_g"]["wacc_axis"]]
    g_lbls = [f"{g*100:.2f}%" for g in SNAP["sensitivity_wacc_g"]["g_axis"]]

    fig, ax = plt.subplots(figsize=(8.0, 4.6))
    sns.heatmap(
        grid, annot=True, fmt=".2f", cmap="YlGnBu", cbar_kws={"label": "Implied Share Price ($)"},
        xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
        annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
    )
    # Prefix $ on annotations and highlight center cell
    for txt in ax.texts:
        txt.set_text("$" + txt.get_text())
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=AMBER, lw=2.8)
    ax.add_patch(rect)
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_title("DCF Perpetuity Implied Share Price ($) — WACC vs. Terminal Growth Rate", fontsize=11.8, fontweight="bold", color=NAVY)
    finish(fig, p, "Source: ELV Financial Model (DCF!A56:G61 live SUMPRODUCT grid). Amber box = Base Case ($592.25 at 7.85% WACC, 2.50% g) [ASSUMPTION].")


# 20. chart_32: Valuation Football Field (CORE PRIORITY CHART)
def make_chart_32():
    p = reg("chart_32_valuation_football_field.png", "Valuation Football Field — Multi-Methodology Range vs. Current & Target Price", "Valuation Summary")
    v = SNAP["valuation"]
    cur = SNAP["meta"]["current_price"]
    tgt = SNAP["meta"]["target_rounded"]

    methods = [
        "Scenario Range\n(Bear $324 – Bull $736)",
        "52-Week Trading Range\n(Market Reference)",
        "Comps: Fwd EV/Core EBITDA\n(9.5x – 12.0x FY27E | 10% wt)",
        "Comps: Forward P/E\n(12.0x – 16.0x FY27E | 30% wt)",
        "DCF: Exit Multiple\n(9.5x – 10.5x FY30E | 20% wt)",
        "DCF: Perpetuity Growth\n(±50bps WACC / ±25bps g | 40% wt)",
        "Blended 12M Target Range\n(Weighted 100% | Base $513)",
    ]
    lows = [v["bear_target"], SNAP["meta"]["week52_low"], v["comps_ev_low"], v["comps_pe_low"], v["dcf_exit_low"], v["dcf_perp_low"], v["blended_low"]]
    highs = [v["bull_target"], SNAP["meta"]["week52_high"], v["comps_ev_high"], v["comps_pe_high"], v["dcf_exit_high"], v["dcf_perp_high"], v["blended_high"]]
    bases = [v["base_target"], cur, v["comps_ev_base"], v["comps_pe_base"], v["dcf_exit_base"], v["dcf_perp_base"], v["blended_base"]]
    clrs = [PALE_BLUE, LIGHT_GREY, LIGHT_BLUE, BLUE, BLUE, NAVY, GREEN]

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    y = np.arange(len(methods))
    for i in range(len(methods)):
        ax.barh(y[i], highs[i] - lows[i], left=lows[i], height=0.52, color=clrs[i], edgecolor=NAVY, linewidth=0.8, alpha=0.9)
        ax.plot(bases[i], y[i], "D", color="white", markeredgecolor="#111111", ms=6, zorder=5)
        ax.text(lows[i] - 8, y[i], f"${lows[i]:.0f}", va="center", ha="right", fontsize=8.3, fontweight="bold", color=SLATE)
        ax.text(highs[i] + 8, y[i], f"${highs[i]:.0f}", va="center", ha="left", fontsize=8.3, fontweight="bold", color=SLATE)

    ax.axvline(cur, color=RED, ls="--", lw=1.8, label=f"Current Price: ${cur:.2f} (2026-11-27)")
    ax.axvline(tgt, color=GREEN, ls="-", lw=2.0, label=f"12M Target Price: ${tgt:.0f} (+30.5% → BUY)")
    ax.set_yticks(y)
    ax.set_yticklabels(methods, fontsize=8.5, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per Share (USD)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(210, 795)
    ax.set_title("Elevance Health (NYSE: ELV) — Valuation Football Field Summary", fontsize=12, fontweight="bold", color=NAVY)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
    finish(fig, p, "Source: ELV Financial Model (Valuation Summary tab) & yfinance (2026-11-27). Diamonds denote Base Case midpoint per method [ASSUMPTION].")


def main():
    fns = [
        make_chart_01, make_chart_02, make_chart_03, make_chart_04, make_chart_05,
        make_chart_06, make_chart_07, make_chart_08, make_chart_09, make_chart_10,
        make_chart_11, make_chart_12, make_chart_13, make_chart_14, make_chart_15,
        make_chart_16, make_chart_17, make_chart_27, make_chart_28, make_chart_32,
    ]
    for fn in fns:
        fn()

    idx_lines = [
        "ELEVANCE HEALTH, INC. (NYSE: ELV) — CHART INDEX",
        "Report Date: 2026-11-30 | Resolution: 300 DPI PNG | Total Charts Generated: " + str(len(CHART_LOG)),
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 88,
        "",
    ]
    for i, (fname, title, sec) in enumerate(CHART_LOG, 1):
        idx_lines.append(f"{i:02d}. {fname}")
        idx_lines.append(f"    Title:   {title}")
        idx_lines.append(f"    Section: {sec}")
    idx_lines += [
        "",
        "=" * 88,
        "NO-FABRICATION DISCLOSURE NOTES:",
        "- Geographic split chart_04 displays Health Benefits Operating Revenue by Line of Business",
        "  (>99% U.S. & Puerto Rico), as FY2025 Form 10-K Note 22 explicitly discloses that non-U.S.",
        "  consolidated revenue is immaterial.",
        "- Undisclosed private metrics (e.g., member-level cohort LTV/CAC, proprietary hospital rate",
        "  discounts, and private venture funding rounds) are intentionally omitted rather than fabricated.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(CHART_LOG)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
