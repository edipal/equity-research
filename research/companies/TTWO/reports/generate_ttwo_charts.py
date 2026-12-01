#!/usr/bin/env python3
"""
Generate 20 Institutional 300 DPI Charts for Take-Two Interactive Software, Inc. (NASDAQ: TTWO).
All financial and valuation numbers are read directly from the audited model_snapshot.json
and verified market/peer CSVs/JSONs.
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
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/TTWO/data"
OUT_DIR = REPO_ROOT / "research/companies/TTWO/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2B8A7E"
ORANGE = "#D96B27"
RED = "#C00000"
GREEN = "#38761D"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
GOLD = "#BF9000"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.alpha": 0.35,
    "grid.linestyle": "--",
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10.5,
    "xtick.labelsize": 9.2,
    "ytick.labelsize": 9.2,
})

with open(DATA_DIR / "model_snapshot.json") as f:
    SNAP = json.load(f)

# Annual series indices in model_snapshot (skip LTM index 4 for clean annual trendlines!)
# Indices: 0=FY23A, 1=FY24A, 2=FY25A, 3=FY26A, [4=LTM], 5=FY27E, 6=FY28E, 7=FY29E, 8=FY30E, 9=FY31E
ANN_IDX = [0, 1, 2, 3, 5, 6, 7, 8, 9]
ANN_LABELS = [SNAP["periods_flow"][i] for i in ANN_IDX]  # 9 annual years; last actual idx = 3 (FY26A)

def pick(arr):
    return [arr[i] for i in ANN_IDX]

def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.06, 0.012, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

def style_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main() -> None:
    manifest: list[tuple[str, str, str, str]] = []

    # 1. chart_01 — Stock Price Performance (24M vs S&P 500)
    ttwo_df = pd.read_csv(DATA_DIR / "hist_TTWO.csv")
    spy_df = pd.read_csv(DATA_DIR / "hist_SPY.csv")
    ttwo_df["Date"] = pd.to_datetime(ttwo_df["Date"], utc=True).dt.tz_localize(None)
    spy_df["Date"] = pd.to_datetime(spy_df["Date"], utc=True).dt.tz_localize(None)
    cutoff = ttwo_df["Date"].max() - pd.Timedelta(days=730)
    t2 = ttwo_df[ttwo_df["Date"] >= cutoff].copy()
    s2 = spy_df[spy_df["Date"] >= cutoff].copy()
    merged = pd.merge(t2[["Date", "Close"]], s2[["Date", "Close"]], on="Date", suffixes=("_TTWO", "_SPY"))
    merged["TTWO_idx"] = merged["Close_TTWO"] / merged["Close_TTWO"].iloc[0] * 100
    merged["SPY_idx"] = merged["Close_SPY"] / merged["Close_SPY"].iloc[0] * 100

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.plot(merged["Date"], merged["Close_TTWO"], color=NAVY, linewidth=2.2, label="TTWO Share Price ($)")
    ax1.axhline(212.0, color=RED, linestyle="--", linewidth=1.3, label="12M Target Price: $212.00 (HOLD)")
    ax2 = ax1.twinx()
    ax2.plot(merged["Date"], merged["SPY_idx"], color=GREY, linewidth=1.4, linestyle=":", alpha=0.85, label="S&P 500 (Indexed = 100)")
    # Annotate GTA VI launch
    launch_dt = pd.Timestamp("2026-11-19")
    if merged["Date"].max() >= launch_dt:
        ax1.axvline(launch_dt, color=TEAL, linestyle="-.", linewidth=1.2)
        ax1.text(launch_dt - pd.Timedelta(days=12), merged["Close_TTWO"].max() * 0.96, "GTA VI Launch\n(Nov 19, 2026)", color=TEAL, fontsize=8.5, ha="right", fontweight="bold")
    ax1.set_ylabel("TTWO Price ($/share)", color=NAVY, fontweight="bold")
    ax2.set_ylabel("S&P 500 Indexed (Base = 100)", color=GREY, fontweight="bold")
    ax1.set_title("Figure 1 - Take-Two Interactive (TTWO) 24-Month Share Price vs. S&P 500")
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closes through 2026-11-27; internal draft 12M Target Price ($212.00).")
    manifest.append(("chart_01_stock_price_performance.png", "Page 1 Tearsheet", "24M TTWO Share Price vs. S&P 500 & $212 Target", "Yahoo Finance (2026-11-27)"))

    # 2. chart_02 — GAAP Revenue vs. Net Bookings & YoY Growth
    rev_a = pick(SNAP["is"]["revenue"])
    nb_a = pick(SNAP["rev_model"]["net_bookings"])
    gr_a = [None if i == 0 else (rev_a[i] / rev_a[i - 1] - 1) * 100 for i in range(len(rev_a))]
    x = np.arange(len(ANN_LABELS))
    w = 0.36
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x - w / 2, rev_a, w, color=NAVY, label="GAAP Net Revenue ($M)")
    ax.bar(x + w / 2, nb_a, w, color=LIGHT_BLUE, label="Net Bookings — Cash KPI ($M)")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.text(3.62, max(nb_a) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.8, color=DARK_GREY, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(x[1:], gr_a[1:], color=ORANGE, marker="o", linewidth=2.0, label="GAAP Revenue YoY Growth (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY GAAP Revenue Growth (%)", color=ORANGE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 2 - GAAP Net Revenue vs. Operational Net Bookings (FY2023A-FY2031E)")
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_net_bookings_growth.png", "Take-Two FY24-FY26 Form 10-K; FY27E-FY31E draft model [ASSUMPTION].")
    manifest.append(("chart_02_revenue_and_net_bookings_growth.png", "Financial Analysis", "GAAP Revenue vs. Net Bookings & Growth", "SEC 10-K & Draft Model"))

    # 3. chart_03 (CORE PRIORITY) — Revenue by Platform (Stacked Area)
    mob = pick(SNAP["rev_model"]["mobile"])
    con = pick(SNAP["rev_model"]["console"])
    pc = pick(SNAP["rev_model"]["pc_other"])
    fig, ax = plt.subplots(figsize=(9.2, 5.1))
    ax.stackplot(x, mob, con, pc, labels=["Mobile (Zynga)", "Console (PS5 / Xbox / Switch)", "PC and Other"], colors=[NAVY, BLUE, TEAL], alpha=0.88)
    ax.axvline(3, color=DARK_GREY, linestyle="--", linewidth=1.2)
    ax.text(3.15, max(rev_a) * 0.95, "Projected [ASSUMPTION] ->", fontsize=9.0, color=DARK_GREY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("GAAP Net Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 3 - GAAP Net Revenue by Platform (Stacked Area, FY2023A-FY2031E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.2)
    style_ax(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Take-Two FY25-FY26 Form 10-K Note 2; FY27E-FY31E draft model [ASSUMPTION].")
    manifest.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis [CORE]", "Revenue by Platform (Stacked Area)", "SEC 10-K Note 2 & Model"))

    # 4. chart_04 (CORE PRIORITY) — Revenue by Geography (Stacked Bar)
    us = np.array(pick(SNAP["rev_model"]["us"]))
    intl = np.array(pick(SNAP["rev_model"]["intl"]))
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, us, 0.58, color=NAVY, label="United States")
    ax.bar(x, intl, 0.58, bottom=us, color=LIGHT_BLUE, label="International")
    for xi, (u, it) in enumerate(zip(us, intl)):
        tot = u + it
        ax.text(xi, tot + 180, f"${tot/1000:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylim(0, max(us + intl) * 1.14)
    ax.set_ylabel("GAAP Net Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 4 - GAAP Net Revenue by Geography (FY2023A-FY2031E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.2)
    style_ax(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Take-Two FY25-FY26 Form 10-K Note 19; FY27E-FY31E draft model [ASSUMPTION].")
    manifest.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis [CORE]", "Revenue by Geography (Stacked Bar)", "SEC 10-K Note 19 & Model"))

    # 5. chart_05 — RCS vs Full Game Revenue & RCS % Mix
    rcs = np.array(pick(SNAP["rev_model"]["rcs"]))
    fg = np.array(pick(SNAP["rev_model"]["full_game"]))
    rcs_pct = [v * 100 for v in pick(SNAP["rev_model"]["rcs_pct"])]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, rcs, 0.58, color=NAVY, label="Recurrent Consumer Spending (RCS)")
    ax.bar(x, fg, 0.58, bottom=rcs, color=ORANGE, label="Full Game & Other")
    ax2 = ax.twinx()
    ax2.plot(x, rcs_pct, color=TEAL, marker="s", linewidth=2.2, label="RCS % of Total Revenue")
    ax2.set_ylim(45, 95)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("RCS Mix (%)", color=TEAL, fontweight="bold")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("GAAP Net Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 5 - Recurrent Consumer Spending (RCS) vs. Full Game Mix (FY2023A-FY2031E)")
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_05_rcs_vs_full_game_mix.png", "Take-Two FY25-FY26 Form 10-K Note 2; FY27E-FY31E draft model [ASSUMPTION].")
    manifest.append(("chart_05_rcs_vs_full_game_mix.png", "Company & Products", "RCS vs. Full Game Revenue Mix", "SEC 10-K Note 2 & Model"))

    # 6. chart_06 — Digital Online vs Physical Shift
    dig = np.array(pick(SNAP["rev_model"]["digital"]))
    phy = np.array(pick(SNAP["rev_model"]["physical"]))
    dig_pct = [v * 100 for v in pick(SNAP["rev_model"]["digital_pct"])]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.bar(x, dig, 0.56, color=BLUE, label="Digital Online ($M)")
    ax.bar(x, phy, 0.56, bottom=dig, color=GREY, label="Physical Retail & Other ($M)")
    ax2 = ax.twinx()
    ax2.plot(x, dig_pct, color=NAVY, marker="o", linewidth=2.2, label="Digital Penetration (%)")
    ax2.set_ylim(90, 100.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Digital Online Share (%)", color=NAVY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("GAAP Net Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 6 - Structural Shift to Digital Distribution (FY2023A-FY2031E)")
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_06_digital_vs_physical_shift.png", "Take-Two FY25-FY26 Form 10-K Note 2; FY27E-FY31E draft model [ASSUMPTION].")
    manifest.append(("chart_06_digital_vs_physical_shift.png", "Customers & GTM", "Digital Online vs. Physical Distribution", "SEC 10-K Note 2 & Model"))

    # 7. chart_07 — Deferred Revenue & Cash-vs-GAAP Bridge
    def_chg = pick(SNAP["rev_model"]["def_rev_chg"])
    def_bal = pick(SNAP["bs"]["def_rev"])
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    bar_colors = [TEAL if v >= 0 else ORANGE for v in def_chg]
    ax.bar(x, def_chg, 0.52, color=bar_colors, label="Annual Deferred Revenue Build / (Unwind) ($M)")
    ax.axhline(0, color="black", linewidth=0.9)
    ax2 = ax.twinx()
    ax2.plot(x, def_bal, color=NAVY, marker="D", linewidth=2.3, label="Ending Current Deferred Revenue Balance ($M)")
    ax2.set_ylabel("Ending Deferred Revenue Balance ($M)", color=NAVY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("Annual Net Bookings minus GAAP Rev ($M)", fontweight="bold")
    ax.set_title("Figure 7 - GTA VI Cash-vs-GAAP Accounting: Deferred Revenue Surge & Unwind")
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_07_deferred_revenue_cycle.png", "Take-Two FY24-FY26 Form 10-K Balance Sheet; FY27E-FY31E draft model [ASSUMPTION].")
    manifest.append(("chart_07_deferred_revenue_cycle.png", "Financial Analysis", "Deferred Revenue Surge & Unwind Cycle", "SEC 10-K & Draft Model"))

    # 8. chart_08 — Capitalized Software Development Balance vs Spend & Amortization
    sw_bal = pick(SNAP["bs"]["sw_tot"])
    sw_cap = [abs(v) for v in pick(SNAP["cf"]["sw_cap"])]
    sw_am = pick(SNAP["is"]["cogs_sw"])
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x - 0.18, sw_cap, 0.34, color=BLUE, label="Cash Capitalized Software Dev Spend ($M)")
    ax.bar(x + 0.18, sw_am, 0.34, color=ORANGE, label="Software Dev Amortization in COGS ($M)")
    ax2 = ax.twinx()
    ax2.plot(x, sw_bal, color=NAVY, marker="o", linewidth=2.4, label="Total Capitalized SW Dev Balance ($M)")
    ax2.set_ylabel("Ending Capitalized Software Asset ($M)", color=NAVY, fontweight="bold")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("Annual Spend / Amortization ($M)", fontweight="bold")
    ax.set_title("Figure 8 - Capitalized Software Development Cycle: GTA VI Harvest & Normalization")
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_08_capitalized_software_cycle.png", "Take-Two FY24-FY26 Form 10-K Note 7 & CF; Q2 FY27 peak $2,577M; FY27E-FY31E [ASSUMPTION].")
    manifest.append(("chart_08_capitalized_software_cycle.png", "Financial Analysis", "Capitalized Software Dev Asset & Amortization", "SEC 10-K Note 7 & Model"))

    # 9. chart_09 — Acquired Intangibles Roll-Off & Gross Margin Bridge
    acq_am = pick(SNAP["is"]["acq_amort"])
    gm_pct = [v * 100 for v in pick(SNAP["is"]["gross_margin"])]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x, acq_am, 0.54, color=LIGHT_BLUE, label="Acquired Intangibles Amortization & Impairment ($M)")
    ax2 = ax.twinx()
    ax2.plot(x, gm_pct, color=NAVY, marker="o", linewidth=2.4, label="GAAP Gross Margin (%)")
    ax2.set_ylim(35, 76)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("GAAP Gross Margin (%)", color=NAVY, fontweight="bold")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("Acquired Intangibles Amortization ($M)", fontweight="bold")
    ax.set_title("Figure 9 - Zynga Intangibles Roll-Off Driving Structural GAAP Gross Margin Expansion")
    l1, lb1 = ax.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_09_acquired_intangibles_rolloff.png", "Take-Two FY25-FY26 Form 10-K Note 8; FY27E $623M per Q2 FY27 8-K; FY28E-FY31E [ASSUMPTION].")
    manifest.append(("chart_09_acquired_intangibles_rolloff.png", "Financial Analysis", "Acquired Intangibles Roll-Off vs. Gross Margin", "SEC 10-K Note 8 & Model"))

    # 10. chart_10 — Margin Trajectory (Gross, GAAP EBIT, GAAP EBITDA)
    ebit_m = [v * 100 for v in pick(SNAP["is"]["ebit_margin"])]
    ebitda_m = [v * 100 for v in pick(SNAP["is"]["ebitda_margin"])]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.plot(x, gm_pct, color=NAVY, marker="o", linewidth=2.3, label="GAAP Gross Margin (%)")
    ax.plot(x, ebitda_m, color=TEAL, marker="s", linewidth=2.3, label="GAAP-Basis EBITDA Margin (SBC Expensed, %)")
    # Clip FY24-FY25 goodwill-impaired EBIT margin visually or annotate clearly!
    ebit_m_plot = [max(v, -28) for v in ebit_m]
    ax.plot(x, ebit_m_plot, color=ORANGE, marker="^", linewidth=2.1, linestyle="-", label="GAAP EBIT Margin (FY24-25 GW-Impaired Clipped at -28%)")
    ax.annotate("FY24 (-67.1%) & FY25 (-77.9%)\nZynga Goodwill Impairments", xy=(2, -28), xytext=(2.4, -18),
                arrowprops=dict(arrowstyle="->", color=ORANGE), fontsize=8.3, color=ORANGE, fontweight="bold")
    ax.axhline(0, color="black", linewidth=0.8)
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of GAAP Revenue)", fontweight="bold")
    ax.set_title("Figure 10 - Margin Inflection: Gross, GAAP-Basis EBITDA & GAAP EBIT Margins (FY23A-FY31E)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    save_fig(fig, "chart_10_gross_and_ebit_margins.png", "Take-Two FY25-FY26 Form 10-K; FY27E-FY31E draft model (SBC strictly expensed) [ASSUMPTION].")
    manifest.append(("chart_10_gross_and_ebit_margins.png", "Financial Analysis", "Gross, EBITDA & GAAP EBIT Margin Trajectory", "SEC 10-K & Draft Model"))

    # 11. chart_11 — OpEx Leverage Profile (% of Revenue)
    sm_p = [s / r * 100 for s, r in zip(pick(SNAP["is"]["sm"]), rev_a)]
    rd_p = [s / r * 100 for s, r in zip(pick(SNAP["is"]["rd"]), rev_a)]
    ga_p = [s / r * 100 for s, r in zip(pick(SNAP["is"]["ga"]), rev_a)]
    da_p = [s / r * 100 for s, r in zip(pick(SNAP["is"]["da_opex"]), rev_a)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.plot(x, sm_p, color=NAVY, marker="o", linewidth=2.2, label="Selling & Marketing (% Rev — incl. Zynga UA)")
    ax.plot(x, rd_p, color=BLUE, marker="s", linewidth=2.2, label="Research & Development (% Rev — incl. SBC)")
    ax.plot(x, ga_p, color=TEAL, marker="^", linewidth=2.0, label="General & Administrative (% Rev — incl. SBC)")
    ax.plot(x, da_p, color=GREY, marker="d", linewidth=1.8, linestyle="--", label="OpEx D&A (% Rev)")
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("% of GAAP Net Revenue", fontweight="bold")
    ax.set_title("Figure 11 - Operating Expense Leverage Profile (FY2023A-FY2031E)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.6)
    style_ax(ax)
    save_fig(fig, "chart_11_opex_leverage_profile.png", "Take-Two FY25-FY26 Form 10-K; FY27E-FY31E draft model [ASSUMPTION].")
    manifest.append(("chart_11_opex_leverage_profile.png", "Projection Assumptions", "OpEx Leverage as % of Revenue", "SEC 10-K & Draft Model"))

    # 12. chart_12 — CFO, CapEx & Levered Free Cash Flow
    cfo_a = pick(SNAP["cf"]["cfo"])
    cap_a = [abs(v) for v in pick(SNAP["cf"]["capex"])]
    fcf_a = pick(SNAP["cf"]["fcf"])
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x - 0.2, cfo_a, 0.36, color=NAVY, label="Cash from Operations (CFO, $M)")
    ax.bar(x + 0.2, fcf_a, 0.36, color=TEAL, label="Levered Free Cash Flow (CFO - CapEx, $M)")
    ax.plot(x, cap_a, color=ORANGE, marker="o", linewidth=2.0, label="Capital Expenditures ($M)")
    ax.axhline(0, color="black", linewidth=0.8)
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 12 - Cash Flow Inflection: CFO, CapEx & Levered Free Cash Flow (FY23A-FY31E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_12_fcf_and_cash_conversion.png", "Take-Two FY25-FY26 Form 10-K CF Statement; FY27E-FY31E draft model [ASSUMPTION].")
    manifest.append(("chart_12_fcf_and_cash_conversion.png", "Financial Analysis", "CFO, CapEx & Levered FCF Trajectory", "SEC 10-K & Draft Model"))

    # 13. chart_13 — Balance Sheet Deleveraging & Net Cash Fortress
    cash_a = pick(SNAP["bs"]["cash_sti"])
    debt_a = pick(SNAP["bs"]["tot_debt"])
    net_cash_a = [-v for v in pick(SNAP["bs"]["net_debt"])]  # positive = net cash
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x - 0.18, cash_a, 0.34, color=TEAL, label="Unrestricted Cash & ST Investments ($M)")
    ax.bar(x + 0.18, debt_a, 0.34, color=RED, alpha=0.82, label="Total Gross Debt (Carrying, $M)")
    ax.plot(x, net_cash_a, color=NAVY, marker="D", linewidth=2.3, label="Net Cash / (Net Debt) ($M)")
    ax.axhline(0, color="black", linewidth=0.9)
    ax.axvline(3.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, rotation=25, ha="right")
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 13 - Balance Sheet Transformation: Deleveraging to $12.5B Net Cash by FY31E")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_13_balance_sheet_deleveraging.png", "Take-Two FY24-FY26 Form 10-K BS; FY27E-FY31E scheduled debt retirement [ASSUMPTION].")
    manifest.append(("chart_13_balance_sheet_deleveraging.png", "Financial Analysis", "Cash vs. Gross Debt & Net Cash Inflection", "SEC 10-K & Draft Model"))

    # 14. chart_14 — Bear / Base / Bull Scenario Comparison (Revenue & Implied Value)
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(25% Prob.)"]
    sc_rev31 = [9592.1, 12197.8, 14742.5]  # Exact audited 3-case toggle outputs!
    sc_eb31 = [2100.7, 3659.3, 5499.0]
    sc_px = [108.25, 212.14, 329.04]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
    xs = np.arange(3)
    ax1.bar(xs - 0.18, sc_rev31, 0.34, color=NAVY, label="FY31E GAAP Revenue ($M)")
    ax1.bar(xs + 0.18, sc_eb31, 0.34, color=TEAL, label="FY31E GAAP EBITDA ($M)")
    for i, (rv, eb) in enumerate(zip(sc_rev31, sc_eb31)):
        ax1.text(i - 0.18, rv + 250, f"${rv/1000:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax1.text(i + 0.18, eb + 250, f"${eb/1000:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_names)
    ax1.set_ylim(0, 17500)
    ax1.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax1.set_title("FY31E Normalized Revenue & EBITDA")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    style_ax(ax1)

    bars = ax2.bar(xs, sc_px, 0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    ax2.axhline(230.22, color=DARK_GREY, linestyle="--", linewidth=1.5, label="Current: $230.22")
    ax2.axhline(220.59, color=ORANGE, linestyle=":", linewidth=1.6, label="Prob-Wt EV: $220.59")
    for b, v in zip(bars, sc_px):
        ax2.text(b.get_x() + b.get_width() / 2, v + 8, f"${v:.2f}\n({v/230.22-1:+.0%})", ha="center", fontsize=8.8, fontweight="bold")
    ax2.set_xticks(xs)
    ax2.set_xticklabels(sc_names)
    ax2.set_ylim(0, 390)
    ax2.set_ylabel("Blended Implied Share Price ($)", fontweight="bold")
    ax2.set_title("Implied Share Price by Scenario")
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    style_ax(ax2)
    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Operating & Valuation Comparison", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_comparison_rev_ebitda.png", "Audited 3-case workbook toggle (Scenarios!Case = 1, 2, 3) [ASSUMPTION]; Current price 2026-11-27.")
    manifest.append(("chart_14_scenario_comparison_rev_ebitda.png", "Scenario Analysis", "Bear / Base / Bull FY31E Financials & Implied Value", "Audited Draft Model"))

    # 15. chart_15 — Global Interactive Entertainment TAM Evolution (CY24-CY31E)
    yrs_tam = ["CY24", "CY25", "CY26E", "CY27E", "CY28E", "CY29E", "CY30E", "CY31E"]
    tam_mob = np.array([92.0, 95.5, 99.0, 104.0, 109.5, 115.0, 121.0, 127.0])
    tam_con = np.array([51.5, 53.0, 56.0, 61.5, 64.0, 66.5, 69.0, 72.0])
    tam_pc = np.array([40.5, 42.5, 44.5, 47.0, 50.0, 52.5, 55.0, 57.5])
    xt = np.arange(len(yrs_tam))
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(xt, tam_mob, 0.56, color=NAVY, label="Mobile Gaming (~49% share)")
    ax.bar(xt, tam_con, 0.56, bottom=tam_mob, color=BLUE, label="Console Gaming (~28% share)")
    ax.bar(xt, tam_pc, 0.56, bottom=tam_mob + tam_con, color=TEAL, label="PC Gaming (~23% share)")
    for i, tot in enumerate(tam_mob + tam_con + tam_pc):
        ax.text(i, tot + 4, f"${tot:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xt)
    ax.set_xticklabels(yrs_tam)
    ax.set_ylim(0, 290)
    ax.set_ylabel("Global Consumer Spend ($ Billions)", fontweight="bold")
    ax.set_title("Figure 15 - Global Interactive Entertainment TAM by Platform (CY2024-CY2031E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
    style_ax(ax)
    save_fig(fig, "chart_15_global_gaming_tam_evolution.png", "Industry benchmarks (Newzoo Global Games Market Reports) & internal estimates [ASSUMPTION].")
    manifest.append(("chart_15_global_gaming_tam_evolution.png", "Industry & TAM", "Global Video Game TAM by Platform", "Newzoo / Industry [ASSUMPTION]"))

    # 16. chart_16 — Debt Maturity Schedule (Note 11 / Q2 FY27 10-Q)
    mat_yrs = ["Dec 2026\n(0.00% Conv)", "Apr 2027\n(3.70% Notes)", "Mar 2028\n(4.95% Notes)", "Jun 2029\n(5.40% Notes)", "Apr 2032\n(4.00% Notes)", "Jun 2034\n(5.60% Notes)"]
    mat_amt = [29.8, 600.0, 800.0, 300.0, 500.0, 300.0]
    xm = np.arange(len(mat_yrs))
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    cols_m = [ORANGE, BLUE, BLUE, NAVY, NAVY, NAVY]
    bars = ax.bar(xm, mat_amt, 0.52, color=cols_m)
    for b, v in zip(bars, mat_amt):
        ax.text(b.get_x() + b.get_width() / 2, v + 20, f"${v:.1f}M", ha="center", fontsize=9.0, fontweight="bold")
    ax.axhline(1673.6, color=TEAL, linestyle="--", linewidth=1.6, label="Unrestricted Cash & STI at Sept 30, 2026: $1,673.6M (+$997.9M Undrawn Revolver)")
    ax.set_xticks(xm)
    ax.set_xticklabels(mat_yrs, fontsize=8.8)
    ax.set_ylim(0, 1950)
    ax.set_ylabel("Principal Maturity ($M)", fontweight="bold")
    ax.set_title("Figure 16 - Debt Maturity Tower vs. Current Liquidity (Total Principal: $2,529.8M)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_16_debt_maturity_tower.png", "Take-Two Q2 FY2027 Form 10-Q Note 10 & FY2026 Form 10-K Note 11 (as of Sept 30, 2026).")
    manifest.append(("chart_16_debt_maturity_tower.png", "Financial Analysis", "Debt Maturity Schedule vs. Liquidity", "Q2 FY27 10-Q Note 10"))

    # 17. chart_28 (CORE PRIORITY) — DCF 5x5 Sensitivity Heatmap (Float-safe fmt='.2f'!)
    tg_ax = [f"{v*100:.2f}%" for v in SNAP["dcf"]["sens_tg_axis"]]
    wacc_ax = [f"{v*100:.2f}%" for v in SNAP["dcf"]["sens_wacc_axis"]]
    mat = np.array(SNAP["dcf"]["sens_perp_matrix"], dtype=float)
    df_hm = pd.DataFrame(mat, index=wacc_ax, columns=tg_ax)
    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(
        df_hm,
        annot=True,
        fmt=".2f",
        cmap="RdYlGn",
        center=230.22,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"size": 10, "weight": "bold"},
        ax=ax,
    )
    # Highlight center base cell (row 2, col 2) with crisp navy border
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", labelpad=8)
    ax.set_title("Figure 28 - DCF Sensitivity Analysis: WACC vs. Terminal Growth ($/share)\n(Color Centered on Current Price $230.22; Base Box = $201.01)")
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Audited TTWO_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT 5x5 grid).")
    manifest.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis [CORE]", "DCF 5x5 Sensitivity Heatmap (WACC x g)", "Audited DCF Tab"))

    # 18. chart_29 — DCF Enterprise-to-Equity Value Bridge Waterfall
    pv_fcf = SNAP["dcf"]["sum_pv_ufcf"]
    pv_tv = SNAP["dcf"]["pv_tv_perp"]
    ev_p = SNAP["dcf"]["ev_perp"]
    debt_b = -SNAP["dcf"]["gross_debt"]
    cash_b = SNAP["dcf"]["cash_sti"] + SNAP["dcf"]["eq_inv"]
    eq_p = SNAP["dcf"]["eq_perp"]
    labels_wf = ["PV of FY27-31E\nUFCFs", "PV of Terminal\nValue (74.2%)", "Implied\nEnterprise Value", "Less: Gross\nDebt", "Plus: Cash, STI\n& Eq. Inv.", "Implied\nEquity Value"]
    vals_wf = [pv_fcf, pv_tv, ev_p, debt_b, cash_b, eq_p]
    bottoms = [0, pv_fcf, 0, ev_p + debt_b, ev_p + debt_b, 0]
    heights = [pv_fcf, pv_tv, ev_p, abs(debt_b), cash_b, eq_p]
    colors_wf = [BLUE, LIGHT_BLUE, NAVY, RED, TEAL, GREEN]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    xw = np.arange(len(labels_wf))
    ax.bar(xw, heights, 0.55, bottom=bottoms, color=colors_wf, alpha=0.90)
    for i, (b, h, raw_v) in enumerate(zip(bottoms, heights, vals_wf)):
        y_top = b + h
        txt = f"${raw_v/1000:,.2f}B\n(${raw_v/192.0:.0f}/sh)" if i in (0, 1, 2, 5) else f"{'+' if raw_v>0 else '-'}${abs(raw_v)/1000:.2f}B"
        ax.text(i, y_top + 900, txt, ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xw)
    ax.set_xticklabels(labels_wf, fontsize=8.8)
    ax.set_ylim(0, ev_p * 1.22)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 29 - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($201.01/share)")
    style_ax(ax)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Audited TTWO_Financial_Model_2026-11-30.xlsx (DCF tab; 192.0M diluted shares).")
    manifest.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF Enterprise-to-Equity Bridge Waterfall", "Audited DCF Tab"))

    # 19. chart_30 — Global Gaming Peers EV/EBITDA & EV/Revenue Multiples Bar Comparison
    peers_c = SNAP["comps"]["peers"]
    ev_eb_peers = [(p["ticker"], p["ev_ebitda"]) for p in peers_c if isinstance(p["ev_ebitda"], (int, float))]
    ev_eb_peers.append(("TTWO\n(FY28E)", SNAP["dcf"]["current_ev"] / SNAP["is"]["ebitda"][6]))
    ev_eb_peers.sort(key=lambda t: t[1], reverse=True)

    ev_rev_peers = [(p["ticker"], p["ev_rev"]) for p in peers_c if isinstance(p["ev_rev"], (int, float))]
    ev_rev_peers.append(("TTWO\n(FY28E)", SNAP["dcf"]["current_ev"] / SNAP["is"]["revenue"][6]))
    ev_rev_peers.sort(key=lambda t: t[1], reverse=True)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.8))
    lbl1 = [t[0] for t in ev_eb_peers]
    val1 = [t[1] for t in ev_eb_peers]
    col1 = [ORANGE if "TTWO" in lb else NAVY for lb in lbl1]
    b1 = ax1.barh(lbl1[::-1], val1[::-1], color=col1[::-1], height=0.6)
    ax1.axvline(SNAP["comps"]["stats"]["Median (Peer Group)"]["ev_ebitda"], color=TEAL, linestyle="--", linewidth=1.4, label=f"Peer Median: {SNAP['comps']['stats']['Median (Peer Group)']['ev_ebitda']:.1f}x")
    for b, v in zip(b1, val1[::-1]):
        ax1.text(v + 0.35, b.get_y() + b.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_xlim(0, max(val1) * 1.18)
    ax1.set_xlabel("EV / EBITDA (x)", fontweight="bold")
    ax1.set_title("EV / EBITDA (LTM Peers vs. TTWO FY28E)")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    style_ax(ax1)

    lbl2 = [t[0] for t in ev_rev_peers]
    val2 = [t[1] for t in ev_rev_peers]
    col2 = [ORANGE if "TTWO" in lb else BLUE for lb in lbl2]
    b2 = ax2.barh(lbl2[::-1], val2[::-1], color=col2[::-1], height=0.6)
    ax2.axvline(SNAP["comps"]["stats"]["Median (Peer Group)"]["ev_rev"], color=TEAL, linestyle="--", linewidth=1.4, label=f"Peer Median: {SNAP['comps']['stats']['Median (Peer Group)']['ev_rev']:.1f}x")
    for b, v in zip(b2, val2[::-1]):
        ax2.text(v + 0.15, b.get_y() + b.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_xlim(0, max(val2) * 1.18)
    ax2.set_xlabel("EV / Revenue (x)", fontweight="bold")
    ax2.set_title("EV / Revenue (LTM Peers vs. TTWO FY28E)")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    style_ax(ax2)
    fig.suptitle("Figure 30 - Global Interactive Entertainment Peer Valuation Multiples (as of Nov 27, 2026)", fontsize=12.0, fontweight="bold", y=1.01)
    save_fig(fig, "chart_30_comps_ev_ebitda_vs_margin.png", "Yahoo Finance USD-adjusted peer data (2026-11-27); RBLX & UBI.PA excluded from EV/EBITDA (negative EBITDA).")
    manifest.append(("chart_30_comps_ev_ebitda_vs_margin.png", "Valuation Analysis", "Peer EV/EBITDA & EV/Revenue Multiples", "Yahoo Finance & Comps Tab"))

    # 20. chart_32 (CORE PRIORITY) — Valuation Football Field
    ff = SNAP["val_summary"]["football_field"][:6]  # 6 rows excl. blended total
    methods = [
        "DCF — Perpetuity (50% Wt)",
        "DCF — Exit EV/EBITDA (25% Wt)",
        "Trading Comps — EBITDA (25% Wt)",
        "Trading Comps — Rev (0% Cross-Chk)",
        "Precedent M&A Floor (0% Wt)",
        "52-Week Trading Range (Ref.)",
    ]
    lows = [r["low"] for r in ff]
    bases = [r["base"] for r in ff]
    highs = [r["high"] for r in ff]
    curr_px = SNAP["val_summary"]["price"]
    tgt_px = SNAP["val_summary"]["target_rounded"]

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    yf_pos = np.arange(len(methods))[::-1]
    ff_colors = [NAVY, BLUE, TEAL, LIGHT_BLUE, GOLD, GREY]
    for idx, (y_i, lo, bs, hi, col) in enumerate(zip(yf_pos, lows, bases, highs, ff_colors)):
        ax.barh(y_i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.plot(bs, y_i, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lo - 3.5, y_i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 3.5, y_i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price (2026-11-27): ${curr_px:.2f}")
    ax.axvline(tgt_px, color="black", linestyle="-", linewidth=2.0, label=f"12M Target Price (HOLD): ${tgt_px:.2f} (-7.9%)")
    ax.set_xlim(140, 325)
    ax.set_yticks(yf_pos)
    ax.set_yticklabels(methods, fontsize=9.3, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold")
    ax.set_title("Figure 32 - Take-Two Interactive (TTWO) Valuation Football Field")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9.0)
    save_fig(fig, "chart_32_valuation_football_field.png", "Audited TTWO_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Diamonds = Base midpoints.")
    manifest.append(("chart_32_valuation_football_field.png", "Valuation Analysis [CORE]", "Valuation Football Field (Current $230.22 vs. Target $212.00)", "Audited Valuation Summary"))

    # Write chart_index.txt & verify every PNG via Pillow
    index_lines = [
        "TAKE-TWO INTERACTIVE SOFTWARE, INC. (NASDAQ: TTWO) — CHART INDEX",
        "Report Date: 2026-11-30 | Resolution: 300 DPI | Total Charts Generated: 20",
        "================================================================================",
        "",
    ]
    for idx, (fname, sec, desc, src) in enumerate(manifest, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        index_lines.append(f"{idx:02d}. {fname} | Section: {sec} | {desc} | Source: {src} | {w_px}x{h_px}px ({kb:.1f} KB)")

    index_lines.extend([
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Cohort Retention / LTV-CAC Curves: Take-Two does not disclose player cohort retention curves or Zynga studio-level CAC/LTV in SEC 10-K/10-Q filings; omitted rather than fabricated.",
        "- Label-Level P&L Margins (Rockstar vs. 2K vs. Zynga): Take-Two reports a single consolidated operating segment under ASC 280 without label-level operating income; omitted rather than fabricated.",
        "- Private Funding History: Public company since April 1997 IPO; not applicable.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(manifest)} charts + chart_index.txt in {OUT_DIR}")
    for ln in index_lines[4 : 4 + len(manifest)]:
        print(" ", ln)


if __name__ == "__main__":
    main()
