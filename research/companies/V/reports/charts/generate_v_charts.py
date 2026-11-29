#!/usr/bin/env python3
"""
Task 4 — Publication-Grade Chart Generator for Visa Inc. (NYSE: V)
Reads cached formula values directly from recalculated V_Financial_Model_2026-11-28.xlsx
and verified market history from stock_history_2y.csv. Generates 20 300-DPI PNGs + chart_index.txt.
"""

from __future__ import annotations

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
MODEL_PATH = REPO_ROOT / "research/companies/V/models/V_Financial_Model_2026-11-28.xlsx"
STOCK_CSV = REPO_ROOT / "research/companies/V/data/stock_history_2y.csv"
OUT_DIR = REPO_ROOT / "research/companies/V/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LT_GREY = "#D9E1F2"
GOLD = "#BF9000"


def _save(fig, fname: str) -> Path:
    p = OUT_DIR / fname
    fig.savefig(p, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


def _source(fig, text: str) -> None:
    fig.text(0.01, -0.02, f"Source: {text}", fontsize=8.5, style="italic", color="#595959")


def _clean_ax(ax) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--")
    ax.grid(axis="x", alpha=0.15)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    sc = wb["Scenarios"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    years = [inc.cell(5, c).value for c in range(2, 12)]  # FY2022A..FY2031E
    x = np.arange(len(years))

    def row_vals(ws, row, c1=2, c2=11):
        return [float(ws.cell(row, c).value) if isinstance(ws.cell(row, c).value, (int, float)) else np.nan for c in range(c1, c2 + 1)]

    net_rev = np.array(row_vals(inc, 7)) / 1000.0
    rev_g = np.array([np.nan if i == 0 else float(inc.cell(8, 2 + i).value) * 100 for i in range(10)])
    svc_rev = np.array(row_vals(rm, 7)) / 1000.0
    dp_rev = np.array(row_vals(rm, 9)) / 1000.0
    intl_rev = np.array(row_vals(rm, 11)) / 1000.0
    oth_rev = np.array(row_vals(rm, 13)) / 1000.0
    gross_rev = np.array(row_vals(rm, 15)) / 1000.0
    ci_abs = np.abs(np.array(row_vals(rm, 17))) / 1000.0
    ci_pct = np.array(row_vals(rm, 18)) * 100.0
    us_rev = np.array(row_vals(rm, 25)) / 1000.0
    intl_geo = np.array(row_vals(rm, 27)) / 1000.0
    vas_rev = np.array(row_vals(rm, 35)) / 1000.0
    vas_pct = np.array(row_vals(rm, 36)) * 100.0
    pv_tril = np.array(row_vals(rm, 37)) / 1000.0
    txns_b = np.array(row_vals(rm, 38)) / 1000.0

    ebit_m = np.array(row_vals(inc, 22)) * 100.0
    ebitda_m = np.array(row_vals(inc, 24)) * 100.0
    ni_m = np.array(row_vals(inc, 38)) * 100.0
    gaap_eps = np.array(row_vals(inc, 45))
    ng_eps = np.array(row_vals(inc, 47))
    dps = np.array(row_vals(inc, 48))

    lev_fcf = np.array(row_vals(cf, 23)) / 1000.0
    buybacks = np.abs(np.array(row_vals(cf, 28))) / 1000.0
    divs_paid = np.abs(np.array(row_vals(cf, 29))) / 1000.0

    cur_px = float(dcf["C8"].value)
    tgt_px = float(vs["B17"].value)

    index_entries = []

    # ------------------------------------------------------------------
    # Chart 01: Stock Price Performance (2Y Daily vs. MA and S&P 500)
    # ------------------------------------------------------------------
    df_st = pd.read_csv(STOCK_CSV, index_col=0, parse_dates=True).dropna()
    v_norm = df_st["V"] / df_st["V"].iloc[0] * 100
    ma_norm = df_st["MA"] / df_st["MA"].iloc[0] * 100
    sp_norm = df_st["^GSPC"] / df_st["^GSPC"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [1.35, 1]}, sharex=True)
    ax1.plot(df_st.index, df_st["V"], color=NAVY, lw=2.0, label=f"Visa (V): ${df_st['V'].iloc[-1]:.2f}")
    ax1.axhline(tgt_px, color=RED, ls="--", lw=1.4, label=f"12M Target: ${tgt_px:.2f} (HOLD)")
    ax1.fill_between(df_st.index, df_st["V"].min() * 0.96, df_st["V"], color=LT_BLUE, alpha=0.14)
    ax1.set_ylabel("Share Price ($)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 - Visa Inc. (V) 2-Year Stock Price & Relative Performance (Nov 2024 – Nov 2026)", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=False, fontsize=9)
    _clean_ax(ax1)

    ax2.plot(df_st.index, v_norm, color=NAVY, lw=1.8, label=f"Visa ({v_norm.iloc[-1]-100:+.1f}%)")
    ax2.plot(df_st.index, ma_norm, color=ORANGE, lw=1.5, label=f"Mastercard ({ma_norm.iloc[-1]-100:+.1f}%)")
    ax2.plot(df_st.index, sp_norm, color=GREY, lw=1.4, ls="--", label=f"S&P 500 ({sp_norm.iloc[-1]-100:+.1f}%)")
    ax2.set_ylabel("Indexed (Base=100)", fontweight="bold", fontsize=10)
    ax2.legend(loc="upper left", frameon=False, fontsize=9, ncol=3)
    _clean_ax(ax2)
    _source(fig, "Yahoo Finance daily adjusted closing prices (2024-11-29 to 2026-11-27); internal draft model target.")
    plt.tight_layout()
    _save(fig, "chart_01_stock_price_performance.png")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Figure 1 - Visa 2-Year Stock Price & Relative Performance", "Yahoo Finance (2026-11-27)"))

    # ------------------------------------------------------------------
    # Chart 02: Net Revenue & YoY Growth %
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    colors_bar = [NAVY] * 5 + [LT_BLUE] * 5
    bars = ax1.bar(x, net_rev, width=0.58, color=colors_bar, alpha=0.92, label="GAAP Net Revenue ($B)")
    for b, v in zip(bars, net_rev):
        ax1.text(b.get_x() + b.get_width() / 2, v + 1.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax1.text(4.65, max(net_rev) * 0.96, "Projected [ASSUMPTION] ->", fontsize=9, color="#595959")
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=25, ha="right")
    ax1.set_ylabel("GAAP Net Revenue ($B)", fontweight="bold", fontsize=10.5)
    ax1.set_ylim(0, max(net_rev) * 1.18)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, markersize=6, label="YoY Growth (%)")
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv + 0.7, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", fontsize=10.5, color=ORANGE)
    ax2.set_ylim(0, 22)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 2 - Visa GAAP Net Revenue & YoY Growth Trajectory (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    _source(fig, "Visa FY2024 & FY2026 Form 10-K (filed 2026-11-05); Base Case projections [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_02_revenue_and_growth.png")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Figure 2 - GAAP Net Revenue & YoY Growth", "FY2026 10-K & Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 03 (CORE PRIORITY): Revenue by Product/Category Stacked Area
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.2))
    ax.stackplot(
        x,
        svc_rev, dp_rev, intl_rev, oth_rev,
        labels=["Service Revenue", "Data Processing Revenue", "International Transaction Revenue", "Other Revenue (Advisory/VAS)"],
        colors=[NAVY, BLUE, GREEN, ORANGE],
        alpha=0.88,
    )
    ax.axvline(4.0, color="#333333", ls="--", lw=1.2)
    ax.text(4.15, max(gross_rev) * 0.94, "Projected [ASSUMPTION] ->", fontsize=9, color="#333333")
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylabel("Gross Revenue ($B)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 3 - Visa Gross Revenue by Disaggregated Category (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    _clean_ax(ax)
    _source(fig, "Visa FY2024 & FY2026 Form 10-K Note 3 (gross revenue before client incentives); Base Case [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Core)", "Figure 3 - Gross Revenue by Category (Stacked Area)", "FY2026 10-K Note 3 & Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 04 (CORE PRIORITY): Revenue by Geography Stacked Bar
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.2))
    ax.bar(x, us_rev, width=0.60, color=NAVY, label="United States")
    ax.bar(x, intl_geo, width=0.60, bottom=us_rev, color=LT_BLUE, label="International")
    for i in range(len(years)):
        us_p = us_rev[i] / net_rev[i] * 100
        intl_p = intl_geo[i] / net_rev[i] * 100
        ax.text(x[i], us_rev[i] / 2, f"{us_p:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.text(x[i], us_rev[i] + intl_geo[i] / 2, f"{intl_p:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
        ax.text(x[i], net_rev[i] + 0.9, f"${net_rev[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylabel("GAAP Net Revenue ($B)", fontweight="bold", fontsize=10.5)
    ax.set_ylim(0, max(net_rev) * 1.15)
    ax.set_title("Figure 4 - Visa Net Revenue by Geography: U.S. vs. International (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    _clean_ax(ax)
    _source(fig, "Visa FY2024 & FY2026 Form 10-K Note 3 & Note 14; Base Case projections [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (Core)", "Figure 4 - Net Revenue by Geography (Stacked Bar)", "FY2026 10-K Note 3 & Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 05: Client Incentives ($B & % of Gross Revenue)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x, ci_abs, width=0.58, color=[RED] * 5 + ["#E06666"] * 5, alpha=0.85, label="Client Incentives ($B)")
    ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=25, ha="right")
    ax1.set_ylabel("Client Incentives ($B)", fontweight="bold", fontsize=10.5)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, ci_pct, color=NAVY, marker="s", lw=2.2, label="% of Gross Revenue")
    for xi, pv in zip(x, ci_pct):
        ax2.text(xi, pv + 0.35, f"{pv:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("% of Gross Revenue", fontweight="bold", fontsize=10.5, color=NAVY)
    ax2.set_ylim(22, 33)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 5 - Client Incentives Scale & % of Gross Revenue (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    _source(fig, "Visa FY2024 & FY2026 Form 10-K Note 3; FY27E reflects ~25% volume renewal cycle [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_05_client_incentives_trend.png")
    index_entries.append(("chart_05_client_incentives_trend.png", "Financial Performance", "Figure 5 - Client Incentives Trend", "FY2026 10-K Note 3 & Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 06: Value-Added Services (VAS) Trajectory (FY23A–FY31E)
    # ------------------------------------------------------------------
    vas_x = np.arange(len(years) - 1)
    vas_yrs = years[1:]
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bars = ax1.bar(vas_x, vas_rev[1:], width=0.58, color=[GREEN] * 4 + ["#8FAADC"] * 5, alpha=0.9, label="VAS Revenue ($B)")
    for b, v in zip(bars, vas_rev[1:]):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=GREEN)
    ax1.axvline(3.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(vas_x)
    ax1.set_xticklabels(vas_yrs, rotation=25, ha="right")
    ax1.set_ylabel("Value-Added Services Revenue ($B)", fontweight="bold", fontsize=10.5)
    ax1.set_ylim(0, max(vas_rev[1:]) * 1.18)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(vas_x, vas_pct[1:], color=NAVY, marker="o", lw=2.2, label="VAS % of Net Revenue")
    for xi, vp in zip(vas_x, vas_pct[1:]):
        ax2.text(xi, vp + 0.8, f"{vp:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("% of Total Net Revenue", fontweight="bold", fontsize=10.5, color=NAVY)
    ax2.set_ylim(15, 55)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 6 - Value-Added Services (VAS) Growth Engine & Revenue Share (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    _source(fig, "Visa FY2026 Form 10-K Note 3 ($8.8B FY24, $10.9B FY25, $14.2B FY26); Q4 FY26 Call; Base Case [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_06_vas_revenue_trajectory.png")
    index_entries.append(("chart_06_vas_revenue_trajectory.png", "Company 101 / Products", "Figure 6 - Value-Added Services Growth Engine", "FY2026 10-K Note 3 & Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 07: Payments Volume ($T) & Processed Transactions (Billions)
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x - 0.18, pv_tril, width=0.36, color=NAVY, label="Payments Volume ($T)")
    ax1.set_ylabel("Nominal Payments Volume ($ Trillions)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=25, ha="right")
    ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.bar(x + 0.18, txns_b, width=0.36, color=ORANGE, alpha=0.85, label="Processed Transactions (B)")
    ax2.set_ylabel("Processed Transactions (Billions)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 7 - Global Network Scale: Payments Volume ($T) & Processed Transactions (B)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    _source(fig, "Visa FY2023–FY2026 Form 10-K Item 7; Base Case projections [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_07_payments_volume_and_txns.png")
    index_entries.append(("chart_07_payments_volume_and_txns.png", "Company 101 / Scale", "Figure 7 - Payments Volume & Processed Transactions", "FY2026 10-K Item 7 & Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 08: Corporate Milestones & Strategic M&A Timeline
    # ------------------------------------------------------------------
    milestones = [
        (1958, "BankAmericard\nLaunched"),
        (1976, "Rebranded\nto Visa"),
        (2008, "$17.9B NYSE\nIPO (V)"),
        (2016, "Visa Europe\n€18.3B Deal"),
        (2022, "Tink (€1.8B)\nOpen Banking"),
        (2024, "Pismo ($1.0B)\n& DOJ Suit"),
        (2025, "Featurespace\n($946M AI)"),
        (2026, "Prisma ($1.5B),\nBioCatch ($2.4B)\n&$25B Stablecoins"),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 4.2))
    pos = np.arange(len(milestones))
    ax.plot(pos, np.zeros_like(pos), color=NAVY, lw=3.0, zorder=1)
    for i, (yr, desc) in enumerate(milestones):
        y_off = 0.55 if i % 2 == 0 else -0.62
        ax.scatter(i, 0, s=130, color=ORANGE if yr >= 2024 else NAVY, zorder=3, edgecolors="white", lw=1.5)
        ax.plot([i, i], [0, y_off * 0.72], color="#888888", lw=1.0, ls=":")
        ax.text(i, y_off, f"{yr}\n{desc}", ha="center", va="center", fontsize=8.5, fontweight="bold" if yr == 2026 else "normal",
                bbox=dict(boxstyle="round,pad=0.35", facecolor=LT_GREY if yr < 2026 else "#FCE4D6", edgecolor=NAVY if yr < 2026 else ORANGE, lw=0.9))
    ax.set_ylim(-1.15, 1.15)
    ax.set_xlim(-0.6, len(milestones) - 0.4)
    ax.axis("off")
    ax.set_title("Figure 8 - Visa Inc. Strategic Evolution & M&A Milestones (1958–2026)", fontsize=12.5, fontweight="bold", pad=10)
    _source(fig, "Visa FY2026 Form 10-K (Note 2 & Item 1), historical SEC filings, Q4 FY2026 Earnings Call.")
    plt.tight_layout()
    _save(fig, "chart_08_milestones_timeline.png")
    index_entries.append(("chart_08_milestones_timeline.png", "Company 101 / History", "Figure 8 - Corporate Milestones & M&A Timeline", "Visa SEC Filings (1958–2026)"))

    # ------------------------------------------------------------------
    # Chart 09: Operating Expense Structure (% of Net Revenue)
    # ------------------------------------------------------------------
    pers_p = np.array(row_vals(inc, 11)) / (net_rev * 1000) * 100
    mktg_p = np.array(row_vals(inc, 12)) / (net_rev * 1000) * 100
    net_p = np.array(row_vals(inc, 13)) / (net_rev * 1000) * 100
    prof_p = np.array(row_vals(inc, 14)) / (net_rev * 1000) * 100
    da_p = np.array(row_vals(inc, 15)) / (net_rev * 1000) * 100
    ga_p = np.array(row_vals(inc, 16)) / (net_rev * 1000) * 100
    lit_p = np.array(row_vals(inc, 17)) / (net_rev * 1000) * 100

    fig, ax = plt.subplots(figsize=(9, 5.0))
    b = np.zeros(len(years))
    for series, lbl, col in [
        (pers_p, "Personnel", NAVY),
        (mktg_p, "Marketing", BLUE),
        (ga_p, "G&A", LT_BLUE),
        (da_p, "D&A", GREEN),
        (net_p + prof_p, "Network & Prof Fees", GOLD),
        (lit_p, "Litigation Provision", RED),
    ]:
        ax.bar(x, series, width=0.60, bottom=b, label=lbl, color=col, alpha=0.88)
        b += series
    for xi, tot in zip(x, b):
        ax.text(xi, tot + 0.6, f"{tot:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylabel("% of GAAP Net Revenue", fontweight="bold", fontsize=10.5)
    ax.set_ylim(0, 48)
    ax.set_title("Figure 9 - Operating Expense Structure as % of Net Revenue (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=8.5, ncol=3)
    _clean_ax(ax)
    _source(fig, "Visa FY2024 & FY2026 Form 10-K; Base Case operating leverage projections [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_09_opex_structure_breakdown.png")
    index_entries.append(("chart_09_opex_structure_breakdown.png", "Financial Performance", "Figure 9 - Operating Expense Structure", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 10: Profitability Margins (GAAP EBITDA, EBIT, Net Margin)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.3, label="GAAP EBITDA Margin")
    ax.plot(x, ebit_m, color=BLUE, marker="s", lw=2.2, label="GAAP Operating (EBIT) Margin")
    ax.plot(x, ni_m, color=GREEN, marker="^", lw=2.0, label="GAAP Net Margin")
    for xi in [0, 4, 5, 9]:
        ax.text(xi, ebitda_m[xi] + 0.9, f"{ebitda_m[xi]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(xi, ebit_m[xi] - 2.1, f"{ebit_m[xi]:.1f}%", ha="center", fontsize=8.5, color=BLUE)
        ax.text(xi, ni_m[xi] - 2.1, f"{ni_m[xi]:.1f}%", ha="center", fontsize=8.5, color=GREEN)
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Net Revenue)", fontweight="bold", fontsize=10.5)
    ax.set_ylim(44, 75)
    ax.set_title("Figure 10 - Visa GAAP Profitability Margin Profile (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=False, fontsize=9.5)
    _clean_ax(ax)
    _source(fig, "Visa FY2024 & FY2026 Form 10-K (SBC retained as operating expense); Base Case [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_10_profitability_margins.png")
    index_entries.append(("chart_10_profitability_margins.png", "Financial Performance", "Figure 10 - GAAP Profitability Margin Profile", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 11: GAAP vs. Non-GAAP Diluted EPS & DPS
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x - 0.18, gaap_eps, width=0.36, color=NAVY, label="GAAP Diluted EPS ($)")
    ax1.bar(x + 0.18, ng_eps, width=0.36, color=LT_BLUE, label="Non-GAAP Diluted EPS ($)")
    for xi, gv in zip(x, gaap_eps):
        ax1.text(xi - 0.18, gv + 0.35, f"${gv:.2f}", ha="center", va="bottom", fontsize=7.5, color=NAVY, fontweight="bold")
    ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(years, rotation=25, ha="right")
    ax1.set_ylabel("Diluted EPS ($)", fontweight="bold", fontsize=10.5)
    ax1.set_ylim(0, max(ng_eps) * 1.18)
    _clean_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, dps, color=ORANGE, marker="D", lw=2.1, label="Annual Dividend / Share ($)")
    ax2.set_ylabel("Annual Dividend Per Share ($)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(0, max(dps) * 1.35)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Figure 11 - Diluted EPS (GAAP vs. Non-GAAP) & Cash Dividends Per Share", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    _source(fig, "Visa FY2024–FY2026 Form 10-K, Form 8-K (2026-10-27 $0.78/qtr dividend), Base Case [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_11_eps_and_dividend_growth.png")
    index_entries.append(("chart_11_eps_and_dividend_growth.png", "Financial Performance", "Figure 11 - Diluted EPS & Dividend Growth", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 12: Levered Free Cash Flow & Capital Return (Buybacks + Divs)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.bar(x - 0.18, lev_fcf, width=0.35, color=NAVY, label="Levered FCF ($B)")
    ax.bar(x + 0.18, buybacks, width=0.35, color=GREEN, label="Share Repurchases ($B)")
    ax.bar(x + 0.18, divs_paid, width=0.35, bottom=buybacks, color=ORANGE, label="Dividends Paid ($B)")
    ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(years, rotation=25, ha="right")
    ax.set_ylabel("USD Billions ($B)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 12 - Levered Free Cash Flow vs. Total Shareholder Capital Return (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    _clean_ax(ax)
    _source(fig, "Visa FY2024 & FY2026 Form 10-K CF Statement; Base Case projections [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_12_fcf_and_capital_return.png")
    index_entries.append(("chart_12_fcf_and_capital_return.png", "Financial Performance", "Figure 12 - FCF vs. Shareholder Capital Return", "Cash Flow Statement tab"))

    # ------------------------------------------------------------------
    # Chart 13: Senior Notes Debt Maturity Schedule (FY2026 10-K Note 10)
    # ------------------------------------------------------------------
    mat_yrs = ["FY27", "FY28", "FY29", "FY30", "FY31", "FY33", "FY34", "FY36", "FY37", "FY40+", "FY45–50"]
    # Exact Note 10 principal maturities ($M):
    # FY27: 1500+500+750=2750; FY28: 1416 (EUR); FY29: 900+1133=2033; FY30: 1500; FY31: 750+1000=1750;
    # FY33: 700+1133=1833; FY34: 737; FY36: 1500(Dec35)+650(Feb36)=2150; FY37: 737; FY40-44: 1000+680=1680; FY45-50: 3500+750+1750=6000
    usd_mat = [2750, 0, 900, 1500, 1750, 700, 0, 2150, 0, 1000, 6000]
    eur_mat = [0, 1416, 1133, 0, 0, 1133, 737, 0, 737, 680, 0]
    mx = np.arange(len(mat_yrs))
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.bar(mx, np.array(usd_mat) / 1000.0, width=0.58, color=NAVY, label="USD Senior Notes ($16.75B)")
    ax.bar(mx, np.array(eur_mat) / 1000.0, width=0.58, bottom=np.array(usd_mat) / 1000.0, color=LT_BLUE, label="EUR Senior Notes ($5.84B USD eq.)")
    for xi, tot in zip(mx, (np.array(usd_mat) + np.array(eur_mat)) / 1000.0):
        ax.text(xi, tot + 0.12, f"${tot:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(mx)
    ax.set_xticklabels(mat_yrs)
    ax.set_ylabel("Principal Maturing ($B)", fontweight="bold", fontsize=10.5)
    ax.set_ylim(0, 7.2)
    ax.set_title("Figure 13 - Senior Notes Principal Maturity Profile ($22.59B Face Value, as of Sep 30, 2026)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    _clean_ax(ax)
    _source(fig, "Visa FY2026 Form 10-K Note 10 (Debt), filed 2026-11-05.")
    plt.tight_layout()
    _save(fig, "chart_13_balance_sheet_debt_maturity.png")
    index_entries.append(("chart_13_balance_sheet_debt_maturity.png", "Balance Sheet & Liquidity", "Figure 13 - Senior Notes Debt Maturity Schedule", "FY2026 10-K Note 10"))

    # ------------------------------------------------------------------
    # Chart 14: Bear / Base / Bull Scenario FY2031E Comparison
    # ------------------------------------------------------------------
    scen_labels = ["Bear Case\n(Case = 1)", "Base Case\n(Case = 2)", "Bull Case\n(Case = 3)"]
    s_rev = [float(sc.cell(83, c).value) / 1000.0 for c in [3, 4, 5]]
    s_eb = [float(sc.cell(87, c).value) / 1000.0 for c in [3, 4, 5]]
    s_px = [float(vs.cell(r, 6).value) for r in [24, 25, 26]]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    sx = np.arange(3)
    ax1.bar(sx - 0.18, s_rev, width=0.35, color=NAVY, label="FY2031E Net Revenue ($B)")
    ax1.bar(sx + 0.18, s_eb, width=0.35, color=LT_BLUE, label="FY2031E GAAP EBITDA ($B)")
    for i in range(3):
        ax1.text(sx[i] - 0.18, s_rev[i] + 1.2, f"${s_rev[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax1.text(sx[i] + 0.18, s_eb[i] + 1.2, f"${s_eb[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax1.set_xticks(sx)
    ax1.set_xticklabels(scen_labels)
    ax1.set_ylabel("USD Billions ($B)", fontweight="bold")
    ax1.set_ylim(0, max(s_rev) * 1.18)
    ax1.set_title("FY2031E Revenue & EBITDA by Case", fontweight="bold", fontsize=11)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    _clean_ax(ax1)

    bar_cols = [RED, NAVY, GREEN]
    b2 = ax2.bar(sx, s_px, width=0.52, color=bar_cols, alpha=0.88)
    ax2.axhline(cur_px, color="#333333", ls="--", lw=1.5, label=f"Current: ${cur_px:.2f}")
    for b, p in zip(b2, s_px):
        ax2.text(b.get_x() + b.get_width() / 2, p + 10, f"${p:.0f}\n({p/cur_px-1:+.1%})", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax2.set_xticks(sx)
    ax2.set_xticklabels(scen_labels)
    ax2.set_ylabel("Implied Share Price ($)", fontweight="bold")
    ax2.set_ylim(0, max(s_px) * 1.22)
    ax2.set_title("Implied Share Price by Scenario", fontweight="bold", fontsize=11)
    ax2.legend(loc="upper left", frameon=False, fontsize=9)
    _clean_ax(ax2)

    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Financial & Valuation Comparison", fontsize=12.5, fontweight="bold", y=1.02)
    _source(fig, "Internal draft model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")
    plt.tight_layout()
    _save(fig, "chart_14_scenario_revenue_ebitda.png")
    index_entries.append(("chart_14_scenario_revenue_ebitda.png", "Scenario Analysis", "Figure 14 - Bear/Base/Bull Financial & Valuation Comparison", "Scenarios & Valuation Summary tabs"))

    # ------------------------------------------------------------------
    # Chart 16: Competitive Positioning Matrix (Revenue Scale vs. EBITDA Margin)
    # ------------------------------------------------------------------
    comp_rows = []
    for r in range(6, 14):
        name = cc.cell(r, 2).value
        rev = cc.cell(r, 8).value
        eb_m = cc.cell(r, 10).value
        mc = cc.cell(r, 4).value
        ev_eb = cc.cell(r, 13).value
        fwd_pe = cc.cell(r, 14).value
        rev_g_p = cc.cell(r, 11).value
        if isinstance(eb_m, (int, float)) and isinstance(rev, (int, float)):
            comp_rows.append((name, rev / 1000.0, eb_m * 100, mc / 1000.0, ev_eb if isinstance(ev_eb, (int, float)) else np.nan, fwd_pe if isinstance(fwd_pe, (int, float)) else np.nan, rev_g_p * 100))

    fig, ax = plt.subplots(figsize=(9, 5.2))
    for tkr, rev_b, ebm, mcb, eveb, fpe, rg in comp_rows:
        is_v = (tkr == "V")
        sz = max(90, min(1400, mcb * 1.6))
        ax.scatter(rev_b, ebm, s=sz, color=NAVY if is_v else (ORANGE if tkr == "MA" else LT_BLUE), alpha=0.85, edgecolors="#222222", lw=1.4 if is_v else 0.9)
        dx = 1.4 if tkr not in ("V", "PYPL") else -1.6
        ha = "left" if dx > 0 else "right"
        ax.annotate(f"{tkr}\n(${mcb:.0f}B)", (rev_b, ebm), xytext=(rev_b + dx, ebm + (2.5 if tkr != "FOUR" else -4.0)),
                    fontsize=9, fontweight="bold" if is_v or tkr == "MA" else "normal", ha=ha)
    ax.set_xlabel("LTM Revenue ($ Billions)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10.5)
    ax.set_xlim(-2, 54)
    ax.set_ylim(0, 76)
    ax.set_title("Figure 15 - Competitive Positioning: Scale vs. Profitability (Bubble Size = Market Cap)", fontsize=12.5, fontweight="bold", pad=12)
    _clean_ax(ax)
    _source(fig, "Yahoo Finance (2026-11-27), Visa FY2026 10-K. AXP excluded (bank-model EBITDA NM).")
    plt.tight_layout()
    _save(fig, "chart_16_competitive_positioning_matrix.png")
    index_entries.append(("chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Figure 15 - Competitive Positioning Matrix", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # Chart 28 (CORE PRIORITY): DCF Sensitivity 5x5 Heatmap (Float fmt='.2f'!)
    # ------------------------------------------------------------------
    wacc_axis = [float(dcf.cell(r, 2).value) * 100.0 for r in range(86, 91)]
    tg_axis = [float(dcf.cell(85, c).value) * 100.0 for c in range(3, 8)]
    mat = np.array([[float(dcf.cell(r, c).value) for c in range(3, 8)] for r in range(86, 91)], dtype=float)

    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_axis], columns=[f"{g:.2f}%" for g in tg_axis])
    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
        annot_kws={"size": 10, "fontweight": "bold"},
    )
    # Highlight center cell (Base WACC 8.19% x Base g 3.25% = $392.32)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=11)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=11)
    ax.set_title("Figure 16 - DCF Perpetuity Sensitivity Matrix: WACC vs. Terminal Growth ($/Share)", fontsize=12.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    _source(fig, "Internal draft DCF model (`DCF!B85:G90`); center cell boxed ($392.32 Base; color centered at $429.56 current price).")
    plt.tight_layout()
    _save(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core)", "Figure 16 - DCF Sensitivity 5x5 Heatmap", "DCF tab (live SUMPRODUCT grid)"))

    # ------------------------------------------------------------------
    # Chart 29: DCF Value Bridge Waterfall ($B)
    # ------------------------------------------------------------------
    pv_fcf_b = float(dcf["C58"].value) / 1000.0
    pv_tv_b = float(dcf["C59"].value) / 1000.0
    ev_b = float(dcf["C60"].value) / 1000.0
    debt_b = -float(dcf["C15"].value) / 1000.0
    cash_b = float(dcf["C18"].value) / 1000.0
    eq_b = float(dcf["C66"].value) / 1000.0

    wf_labels = ["PV of 5Y\nUFCFs", "PV of\nTerminal Value", "Implied\nEV", "Less:\nGross Debt", "Plus:\nCash & Inv.", "Implied\nEquity Value"]
    wf_vals = [pv_fcf_b, pv_tv_b, ev_b, debt_b, cash_b, eq_b]
    wf_bottoms = [0, pv_fcf_b, 0, ev_b + debt_b, ev_b + debt_b, 0]
    wf_heights = [pv_fcf_b, pv_tv_b, ev_b, abs(debt_b), cash_b, eq_b]
    wf_cols = [BLUE, LT_BLUE, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9, 4.8))
    wx = np.arange(len(wf_labels))
    ax.bar(wx, wf_heights, bottom=wf_bottoms, width=0.55, color=wf_cols, alpha=0.9)
    for i, (val, bot, h) in enumerate(zip(wf_vals, wf_bottoms, wf_heights)):
        y_txt = bot + h + 12
        sign = "" if i in (0, 2, 5) else ("+" if val > 0 else "")
        ax.text(i, y_txt, f"{sign}${val:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_xticks(wx)
    ax.set_xticklabels(wf_labels, fontsize=9.5)
    ax.set_ylabel("USD Billions ($B)", fontweight="bold", fontsize=10.5)
    ax.set_ylim(0, ev_b * 1.18)
    ax.set_title("Figure 17 - DCF Perpetuity Enterprise-to-Equity Value Bridge ($735.4B = $392.32/sh)", fontsize=12.5, fontweight="bold", pad=12)
    _clean_ax(ax)
    _source(fig, "Internal draft DCF model (`DCF` tab, Base Case: WACC 8.19%, g 3.25%, 1,874.4M diluted shares).")
    plt.tight_layout()
    _save(fig, "chart_29_dcf_value_bridge_waterfall.png")
    index_entries.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "Figure 17 - DCF Enterprise-to-Equity Value Bridge", "DCF tab"))

    # ------------------------------------------------------------------
    # Chart 30: Comps Scatter — EBITDA Margin vs. EV/LTM EBITDA
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for tkr, rev_b, ebm, mcb, eveb, fpe, rg in comp_rows:
        if np.isnan(eveb):
            continue
        is_v = (tkr == "V")
        ax.scatter(ebm, eveb, s=220 if is_v else 140, color=NAVY if is_v else (ORANGE if tkr == "MA" else LT_BLUE), edgecolors="#222222", lw=1.3)
        ax.annotate(f"{tkr} ({eveb:.1f}x)", (ebm, eveb), xytext=(ebm + 1.5, eveb + (0.9 if tkr != "V" else -1.8)),
                    fontsize=9, fontweight="bold" if is_v or tkr == "MA" else "normal")
    med_eveb = float(cc.cell(18, 13).value)
    ax.axhline(med_eveb, color=GREY, ls="--", lw=1.3, label=f"Peer Median EV/EBITDA: {med_eveb:.1f}x")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=10.5)
    ax.set_xlim(0, 76)
    ax.set_ylim(0, 34)
    ax.set_title("Figure 18 - Payment Peer Valuation: EBITDA Margin vs. EV / LTM EBITDA", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    _clean_ax(ax)
    _source(fig, "Yahoo Finance (2026-11-27), Visa FY2026 Form 10-K (`Comparable Companies` tab).")
    plt.tight_layout()
    _save(fig, "chart_30_comps_growth_vs_multiple.png")
    index_entries.append(("chart_30_comps_growth_vs_multiple.png", "Valuation Analysis", "Figure 18 - Comps Margin vs. EV/EBITDA Scatter", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # Chart 31: Peer Multiples Comparison Bar (EV/EBITDA & Fwd P/E)
    # ------------------------------------------------------------------
    p_tkrs = [cc.cell(r, 2).value for r in range(6, 14)]
    p_eveb = [float(cc.cell(r, 13).value) if isinstance(cc.cell(r, 13).value, (int, float)) else 0.0 for r in range(6, 14)]
    p_fpe = [float(cc.cell(r, 14).value) if isinstance(cc.cell(r, 14).value, (int, float)) else 0.0 for r in range(6, 14)]
    med_pe = float(cc.cell(18, 14).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    px_i = np.arange(len(p_tkrs))
    c1 = [NAVY if t == "V" else (ORANGE if t == "MA" else LT_BLUE) for t in p_tkrs]
    ax1.bar(px_i, p_eveb, color=c1, width=0.6)
    ax1.axhline(med_eveb, color=RED, ls="--", lw=1.3, label=f"Peer Median: {med_eveb:.1f}x")
    for i, val in enumerate(p_eveb):
        ax1.text(i, val + 0.6, f"{val:.1f}x" if val > 0 else "NM", ha="center", fontsize=8, fontweight="bold")
    ax1.set_xticks(px_i)
    ax1.set_xticklabels(p_tkrs, rotation=30, ha="right", fontsize=8.5)
    ax1.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold")
    ax1.set_ylim(0, 34)
    ax1.set_title("EV / LTM EBITDA", fontweight="bold", fontsize=11)
    ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
    _clean_ax(ax1)

    ax2.bar(px_i, p_fpe, color=c1, width=0.6)
    ax2.axhline(med_pe, color=RED, ls="--", lw=1.3, label=f"Peer Median: {med_pe:.1f}x")
    for i, val in enumerate(p_fpe):
        ax2.text(i, val + 0.6, f"{val:.1f}x", ha="center", fontsize=8, fontweight="bold")
    ax2.set_xticks(px_i)
    ax2.set_xticklabels(p_tkrs, rotation=30, ha="right", fontsize=8.5)
    ax2.set_ylabel("Forward P/E (NTM, x)", fontweight="bold")
    ax2.set_ylim(0, 34)
    ax2.set_title("Forward P/E (NTM)", fontweight="bold", fontsize=11)
    ax2.legend(loc="upper right", frameon=False, fontsize=8.5)
    _clean_ax(ax2)

    fig.suptitle("Figure 19 - Global Payments Peer Trading Multiples Comparison (as of 2026-11-27)", fontsize=12.5, fontweight="bold", y=1.02)
    _source(fig, "Yahoo Finance (2026-11-27) & Visa model (`Comparable Companies` tab). Visa Fwd P/E on FY27E Non-GAAP EPS $14.63.")
    plt.tight_layout()
    _save(fig, "chart_31_peer_multiples_comparison.png")
    index_entries.append(("chart_31_peer_multiples_comparison.png", "Valuation Analysis", "Figure 19 - Peer Valuation Multiples Bar Chart", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # Chart 32 (CORE PRIORITY): Valuation Football Field
    # ------------------------------------------------------------------
    ff_methods = [
        "DCF — Perpetuity Growth\n(WACC 7.7–8.7%, g 2.75–3.75%)",
        "DCF — Exit EV/EBITDA\n(19.5x–22.5x FY31E EBITDA)",
        "Trading Comps — EV/EBITDA\n(20.5x–24.5x FY27E EBITDA)",
        "Trading Comps — NTM P/E\n(24.0x–29.5x FY27E Non-GAAP)",
        "52-Week Trading Range\n(Ref Only, 0% Weight)",
    ]
    ff_lows = [float(vs.cell(r, 2).value) for r in range(6, 11)]
    ff_bases = [float(vs.cell(r, 3).value) for r in range(6, 11)]
    ff_highs = [float(vs.cell(r, 4).value) for r in range(6, 11)]
    ff_cols = [NAVY, BLUE, GREEN, ORANGE, GREY]

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    y_pos = np.arange(len(ff_methods))[::-1]
    for i, (m, lo, mid, hi, col) in enumerate(zip(ff_methods, ff_lows, ff_bases, ff_highs, ff_cols)):
        yp = y_pos[i]
        ax.barh(yp, hi - lo, left=lo, height=0.52, color=col, alpha=0.82)
        ax.scatter(mid, yp, color="white", edgecolors="#222222", s=55, zorder=5)
        ax.text(lo - 5, yp, f"${lo:.0f}", va="center", ha="right", fontsize=9.5, fontweight="bold")
        ax.text(hi + 5, yp, f"${hi:.0f}", va="center", ha="left", fontsize=9.5, fontweight="bold")
        ax.text(mid, yp + 0.31, f"Base: ${mid:.0f}", va="bottom", ha="center", fontsize=8.2, color="#222222", fontweight="bold")

    ax.axvline(cur_px, color=RED, ls="--", lw=1.9, label=f"Current Price (11/27/26): ${cur_px:.2f}")
    ax.axvline(tgt_px, color="#000000", ls="-", lw=2.0, label=f"12M Blended Target: ${tgt_px:.2f} (HOLD)")

    ax.set_xlim(255, 545)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_methods, fontsize=9.5)
    ax.set_xlabel("Implied Share Price ($)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 20 - Visa Inc. (V) Valuation Football Field ($ / Share)", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=9)
    _source(fig, "Internal draft valuation model (`Valuation Summary` tab); Yahoo Finance price as of 2026-11-27.")
    plt.tight_layout()
    _save(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core)", "Figure 20 - Valuation Football Field", "Valuation Summary tab"))

    # Verify all generated PNGs & write chart_index.txt
    lines = [
        "VISA INC. (NYSE: V) — CHART INDEX (300 DPI PNGs)",
        "Generated: 2026-11-28 | Source Model: research/companies/V/models/V_Financial_Model_2026-11-28.xlsx",
        "=" * 96,
        f"Total Charts Generated: {len(index_entries)}",
        "",
    ]
    for idx, (fname, sec, title, src) in enumerate(index_entries, start=1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname} | {w}x{h}px ({kb:.0f} KB) | Section: {sec} | {title} | Source: {src}")

    lines += [
        "",
        "=" * 96,
        "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Customer Cohort / LTV-CAC Retention Charts (chart_19/20): Visa is a four-party network serving >14,000 FIs and does not disclose SaaS-style customer cohort retention or CAC in SEC filings.",
        "- Precedent M&A Football Field Bar: Omitted (0% weight) because Visa's ~$805B equity market capitalization precludes control-premium M&A buyouts.",
        "- Detailed Sub-Regional International Breakdown (EMEA/APAC/LAC net revenue): Visa reports net revenue strictly as U.S. vs. International in Form 10-K Note 3 & Note 14 (no single non-U.S. country >= 10%).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"Successfully generated & verified {len(index_entries)} 300-DPI PNG charts + chart_index.txt!")
    for l in lines[4 : 4 + len(index_entries)]:
        print(" ", l)


if __name__ == "__main__":
    main()
