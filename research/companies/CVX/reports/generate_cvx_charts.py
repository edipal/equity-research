#!/usr/bin/env python3
"""
Chevron Corporation (NYSE: CVX) — Institutional Chart Suite Generator (Task 4)
Generates 20 institutional-grade 300 DPI PNG charts + chart_index.txt directly
from audited Excel model (CVX_Financial_Model_2026-11-30.xlsx), SEC filings,
and yfinance market data (as of 2026-11-27 close).
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
CVX_DIR = REPO_ROOT / "research/companies/CVX"
DATA_DIR = CVX_DIR / "data"
CHART_DIR = CVX_DIR / "reports/charts"
XLSX_PATH = CVX_DIR / "models/CVX_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (Navy, Steel Blue, Slate, Teal, Amber, Crimson)
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#9DC3E6"
SLATE = "#595959"
TEAL = "#2A9D8F"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
GREEN = "#15803D"
BG_GREY = "#F7F9FC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "axes.facecolor": "white",
    "figure.facecolor": "white",
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.5,
})


def finish_fig(fig, path: Path, source_note: str) -> None:
    fig.text(0.01, 0.01, f"Source: {source_note} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#555555", style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.97])
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def main() -> None:
    CHART_DIR.mkdir(parents=True, exist_ok=True)
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    peers = json.loads((DATA_DIR / "peer_comps_clean.json").read_text())
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]

    yrs = [r["year"].replace("FY", "") for r in snap["annual"]]  # 2021A..2030E
    x = np.arange(len(yrs))

    index_entries: list[tuple[str, str, str]] = []

    def reg(fname: str, title: str, src: str):
        index_entries.append((fname, title, src))

    # -------------------------------------------------------------------------
    # 1. chart_01_stock_performance.png — 3Y Relative Price Performance (CVX vs XLE vs S&P 500)
    # -------------------------------------------------------------------------
    df_cvx = pd.read_csv(DATA_DIR / "cvx_history.csv", index_col=0, parse_dates=True)
    df_xle = pd.read_csv(DATA_DIR / "xle_history.csv", index_col=0, parse_dates=True)
    df_spx = pd.read_csv(DATA_DIR / "gspc_history.csv", index_col=0, parse_dates=True)
    df_m = pd.DataFrame({
        "CVX": df_cvx["Close"], "XLE": df_xle["Close"], "SP500": df_spx["Close"]
    }).dropna()
    df_m = df_m.loc[df_m.index >= df_m.index.max() - pd.DateOffset(years=3)]
    df_idx = df_m / df_m.iloc[0] * 100.0

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(df_idx.index, df_idx["CVX"], color=NAVY, lw=2.2, label=f"Chevron (CVX): {df_idx['CVX'].iloc[-1]-100:+.1f}%")
    ax.plot(df_idx.index, df_idx["XLE"], color=TEAL, lw=1.7, label=f"Energy Select SPDR (XLE): {df_idx['XLE'].iloc[-1]-100:+.1f}%")
    ax.plot(df_idx.index, df_idx["SP500"], color=SLATE, lw=1.5, ls="--", label=f"S&P 500 (^GSPC): {df_idx['SP500'].iloc[-1]-100:+.1f}%")
    ax.axhline(100, color="#888888", lw=0.8, ls=":")
    ax.set_title("Chevron (CVX) 3-Year Indexed Price Performance vs. XLE & S&P 500 (Rebased = 100)")
    ax.set_ylabel("Indexed Price (Start = 100)")
    ax.legend(loc="upper left", frameon=True, facecolor="white")
    ax.annotate(f"Close 2026-11-27:\n$212.45 (52W: $146.49–$236.48)",
                xy=(df_idx.index[-1], df_idx["CVX"].iloc[-1]),
                xytext=(-130, -35), textcoords="offset points",
                fontsize=8.5, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.3", fc="#E8F1FA", ec=NAVY, lw=0.8),
                arrowprops=dict(arrowstyle="->", color=NAVY))
    finish_fig(fig, CHART_DIR / "chart_01_stock_performance.png", "yfinance daily closing prices through 2026-11-27")
    reg("chart_01_stock_performance.png", "3-Year Indexed Price Performance: CVX vs. XLE & S&P 500", "yfinance (2026-11-27)")

    # -------------------------------------------------------------------------
    # 2. chart_02_brent_realizations.png — Brent Crude & CVX Liquids Realizations
    # -------------------------------------------------------------------------
    brent = [ws_rev.cell(6, c).value for c in range(3, 13)]
    us_liq = [ws_rev.cell(7, c).value for c in range(3, 13)]
    intl_liq = [ws_rev.cell(8, c).value for c in range(3, 13)]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(x, brent, marker="o", color=NAVY, lw=2.3, label="Dated Brent Benchmark ($/bbl)")
    ax.plot(x, intl_liq, marker="s", color=BLUE, lw=1.9, label="CVX Int'l Liquids Realization ($/bbl)")
    ax.plot(x, us_liq, marker="^", color=TEAL, lw=1.9, label="CVX U.S. Liquids Realization ($/bbl)")
    ax.axvspan(4.5, 9.5, color="#EEF4FA", alpha=0.6, label="Forecast Period (Base Case)")
    for xi, bv in zip(x, brent):
        ax.text(xi, bv + 2.3, f"${bv:.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(yrs)
    ax.set_ylim(35, 118)
    ax.set_ylabel("USD per Barrel ($/bbl)")
    ax.set_title("Dated Brent Crude Oil & Chevron Liquids Realizations (FY2021A–FY2030E Base Case)")
    ax.legend(loc="lower left", ncol=2, frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_02_brent_realizations.png", "CVX Form 10-K (FY21-FY25), Q3'26 8-K, Coverage Model Base Case")
    reg("chart_02_brent_realizations.png", "Benchmark Dated Brent & CVX Liquids Realizations (FY2021A–FY2030E)", "CVX 10-K/10-Q & Model")

    # -------------------------------------------------------------------------
    # 3. chart_03_revenue_by_segment.png (CORE PRIORITY) — Stacked Area Revenue by Segment
    # -------------------------------------------------------------------------
    up_rev = np.array([(ws_rev.cell(19, c).value + ws_rev.cell(20, c).value) / 1000.0 for c in range(3, 13)])
    dn_rev = np.array([(ws_rev.cell(21, c).value + ws_rev.cell(22, c).value) / 1000.0 for c in range(3, 13)])
    eq_oth = np.array([(ws_rev.cell(23, c).value + ws_rev.cell(25, c).value + ws_rev.cell(26, c).value) / 1000.0 for c in range(3, 13)])
    tot_rev = up_rev + dn_rev + eq_oth

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.stackplot(x, dn_rev, up_rev, np.maximum(eq_oth, 0),
                 labels=["Downstream External Sales", "Upstream External Sales", "Equity Affiliates & Other Income"],
                 colors=[BLUE, NAVY, TEAL], alpha=0.90)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.2)
    ax.text(4.6, max(tot_rev) * 0.98, "Forecast →", fontsize=8.5, fontweight="bold", color=CRIMSON)
    for xi, tv in zip(x, tot_rev):
        ax.text(xi, tv + 4.5, f"${tv:.0f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222222")
    ax.set_xticks(x); ax.set_xticklabels(yrs)
    ax.set_ylim(0, max(tot_rev) * 1.15)
    ax.set_ylabel("USD Billions ($B)")
    ax.set_title("Chevron Total Revenues & Other Income by Segment (FY2021A–FY2030E Base Case)")
    ax.legend(loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_03_revenue_by_segment.png", "CVX Form 10-K Note 14 (FY21-FY25) & Coverage Model")
    reg("chart_03_revenue_by_segment.png", "Total Revenues & Other Income by Segment (Core Priority Chart)", "CVX 10-K Note 14 & Model")

    # -------------------------------------------------------------------------
    # 4. chart_04_revenue_by_geography.png (CORE PRIORITY) — Stacked Bar External Sales U.S. vs Int'l
    # -------------------------------------------------------------------------
    us_rev = np.array([ws_rev.cell(32, c).value / 1000.0 for c in range(3, 13)])
    intl_rev = np.array([ws_rev.cell(33, c).value / 1000.0 for c in range(3, 13)])

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.bar(x, us_rev, width=0.58, color=NAVY, label="United States External Sales ($B)")
    ax.bar(x, intl_rev, width=0.58, bottom=us_rev, color=LT_BLUE, edgecolor=NAVY, lw=0.6, label="International External Sales ($B)")
    for xi, u, it in zip(x, us_rev, intl_rev):
        tot = u + it
        pct = u / tot * 100
        ax.text(xi, u / 2, f"{pct:.0f}%", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
        ax.text(xi, tot + 3.5, f"${tot:.0f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222222")
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs)
    ax.set_ylim(0, max(us_rev + intl_rev) * 1.15)
    ax.set_ylabel("Sales & Other Operating Revenues ($B)")
    ax.set_title("Chevron External Sales by Geography: U.S. vs. International (FY2021A–FY2030E)")
    ax.legend(loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_04_revenue_by_geography.png", "CVX Form 10-K Note 14 (FY21-FY25) & Coverage Model")
    reg("chart_04_revenue_by_geography.png", "External Operating Revenues by Geography: U.S. vs. International (Core Priority Chart)", "CVX 10-K Note 14 & Model")

    # -------------------------------------------------------------------------
    # 5. chart_05_production_ramp.png — Worldwide Net Oil-Equivalent Production by Region
    # -------------------------------------------------------------------------
    p_us = np.array([r["prod_us"] for r in snap["annual"]])
    p_ic = np.array([r["prod_intl_cons"] for r in snap["annual"]])
    p_af = np.array([r["prod_affil"] for r in snap["annual"]])
    p_tot = p_us + p_ic + p_af

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.bar(x, p_us, width=0.58, color=NAVY, label="U.S. Upstream (Permian, DJ, Bakken, GoM)")
    ax.bar(x, p_ic, width=0.58, bottom=p_us, color=BLUE, label="Int'l Consolidated (Guyana 30%, Australia LNG, East Med)")
    ax.bar(x, p_af, width=0.58, bottom=p_us + p_ic, color=TEAL, label="Equity Affiliates (TCO Kazakhstan & Venezuela)")
    for xi, pt in zip(x, p_tot):
        ax.text(xi, pt + 65, f"{pt:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs)
    ax.set_ylim(0, 5200)
    ax.set_ylabel("Net Oil-Equivalent Production (kboe/d)")
    ax.set_title("Worldwide Net Production Ramp: Hess/Guyana & TCO FGP Inflection (FY2021A–FY2030E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_05_production_ramp.png", "CVX FY2025 10-K Item 1, Q3'26 8-K, Coverage Model Base Case")
    reg("chart_05_production_ramp.png", "Worldwide Net Oil-Equivalent Production Ramp by Source (kboe/d)", "CVX 10-K & Model")

    # -------------------------------------------------------------------------
    # 6. chart_06_proved_reserves.png — Proved Reserves Composition & Hess Addition (YE2023-YE2025)
    # -------------------------------------------------------------------------
    res_yrs = ["YE2023", "YE2024", "YE2025\n(Post-Hess)"]
    crude = np.array([4.777, 3.916, 4.369])
    ngl = np.array([1.229, 1.159, 1.348])
    gas_boe = np.array([30.381/6.0, 28.375/6.0, 29.245/6.0])
    rx = np.arange(3)
    fig, ax = plt.subplots(figsize=(7.6, 4.3))
    ax.bar(rx, crude, width=0.45, color=NAVY, label="Crude Oil, Condensate & Synthetic (B bbl)")
    ax.bar(rx, ngl, width=0.45, bottom=crude, color=BLUE, label="Natural Gas Liquids (B bbl)")
    ax.bar(rx, gas_boe, width=0.45, bottom=crude + ngl, color=TEAL, label="Natural Gas (B boe @ 6 Mcf/boe)")
    for xi, tot in zip(rx, crude + ngl + gas_boe):
        ax.text(xi, tot + 0.18, f"{tot:.2f}B BOE", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xticks(rx); ax.set_xticklabels(res_yrs)
    ax.set_ylim(0, 12.6)
    ax.set_ylabel("Net Proved Reserves (Billion BOE)")
    ax.set_title("Chevron Net Proved Reserves: Hess Acquisition Adds 865M bbl Liquids (YE2023–YE2025)")
    ax.legend(loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_06_proved_reserves.png", "CVX FY2025 Form 10-K Item 1 & Supplemental Table V (filed 2026-02-24)")
    reg("chart_06_proved_reserves.png", "Net Proved Reserves Composition & Hess Addition (Billion BOE)", "CVX FY2025 10-K Table V")

    # -------------------------------------------------------------------------
    # 7. chart_07_ebitda_margin.png — GAAP EBITDA ($B) & EBITDA Margin (%)
    # -------------------------------------------------------------------------
    ebitda = np.array([r["ebitda"] / 1000.0 for r in snap["annual"]])
    eb_m = np.array([r["ebitda_margin"] for r in snap["annual"]])

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    bars = ax1.bar(x, ebitda, width=0.56, color=[NAVY if i < 5 else BLUE for i in range(10)], alpha=0.92, label="GAAP EBITDA ($B, SBC Expensed)")
    for xi, ev in zip(x, ebitda):
        ax1.text(xi, ev + 1.2, f"${ev:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs)
    ax1.set_ylim(0, 82)
    ax1.set_ylabel("GAAP EBITDA ($ Billions)")
    ax2 = ax1.twinx()
    ax2.plot(x, eb_m, color=AMBER, marker="o", lw=2.2, label="EBITDA Margin (%)")
    ax2.set_ylim(10, 36)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("EBITDA Margin (%)", color=AMBER)
    ax2.grid(False)
    ax1.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax1.set_title("GAAP EBITDA & EBITDA Margin Trajectory (FY2021A–FY2030E Base Case)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_07_ebitda_margin.png", "CVX SEC Form 10-K (FY21-FY25) & Coverage Model Base Case")
    reg("chart_07_ebitda_margin.png", "GAAP EBITDA ($B) and EBITDA Margin (%) Trajectory", "CVX 10-K & Model")

    # -------------------------------------------------------------------------
    # 8. chart_08_earnings_eps.png — Net Income ($B) & Diluted EPS ($/sh)
    # -------------------------------------------------------------------------
    ni = np.array([r["ni_cvx"] / 1000.0 for r in snap["annual"]])
    eps = np.array([r["eps"] for r in snap["annual"]])

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    ax1.bar(x, ni, width=0.55, color=[NAVY if i < 5 else TEAL for i in range(10)], alpha=0.90, label="Net Income Attributable to CVX ($B)")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs)
    ax1.set_ylim(0, 44)
    ax1.set_ylabel("Net Income ($ Billions)")
    ax2 = ax1.twinx()
    ax2.plot(x, eps, color=CRIMSON, marker="D", lw=2.1, label="Diluted EPS ($/sh)")
    for xi, ev in zip(x, eps):
        ax2.text(xi, ev + 0.7, f"${ev:.2f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=CRIMSON)
    ax2.set_ylim(0, 23)
    ax2.set_ylabel("Diluted EPS ($/sh)", color=CRIMSON)
    ax2.grid(False)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax1.set_title("Net Income & Diluted EPS Cycle: 2026 Peak vs. Mid-Cycle Normalization (FY2021A–FY2030E)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_08_earnings_eps.png", "CVX SEC Form 10-K (FY21-FY25) & Coverage Model Base Case")
    reg("chart_08_earnings_eps.png", "Net Income ($B) and Diluted EPS ($/sh) Through the Cycle", "CVX 10-K & Model")

    # -------------------------------------------------------------------------
    # 9. chart_09_fcf_capex.png — CFFO, CapEx & Free Cash Flow ($B)
    # -------------------------------------------------------------------------
    cffo = np.array([r["cffo"] / 1000.0 for r in snap["annual"]])
    capex = np.array([r["capex"] / 1000.0 for r in snap["annual"]])
    fcf = np.array([r["fcf"] / 1000.0 for r in snap["annual"]])

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    w = 0.28
    ax.bar(x - w, cffo, width=w, color=NAVY, label="Operating Cash Flow (CFFO)")
    ax.bar(x, capex, width=w, color=AMBER, label="Capital Expenditures (CapEx)")
    ax.bar(x + w, fcf, width=w, color=TEAL, label="Free Cash Flow (CFFO - CapEx)")
    for xi, fv in zip(x, fcf):
        ax.text(xi + w, fv + 1.0, f"${fv:.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=TEAL)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs)
    ax.set_ylim(0, 65)
    ax.set_ylabel("USD Billions ($B)")
    ax.set_title("Cash Flow Generation & Capital Discipline: $27B–$30B Mid-Cycle FCF (FY2021A–FY2030E)")
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_09_fcf_capex.png", "CVX Form 10-K (FY21-FY25) & Coverage Model Base Case")
    reg("chart_09_fcf_capex.png", "Operating Cash Flow, Capital Expenditures, and Free Cash Flow ($B)", "CVX 10-K & Model")

    # -------------------------------------------------------------------------
    # 10. chart_10_capital_returns.png — Dividends & Share Repurchases vs. FCF
    # -------------------------------------------------------------------------
    divs = np.array([r["dividends_paid"] / 1000.0 for r in snap["annual"]])
    buyb = np.array([r["buybacks"] / 1000.0 for r in snap["annual"]])

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.bar(x, divs, width=0.52, color=NAVY, label="Common Dividends Paid ($B)")
    ax.bar(x, buyb, width=0.52, bottom=divs, color=LT_BLUE, edgecolor=NAVY, lw=0.6, label="Share Repurchases ($B)")
    ax.plot(x, fcf, color=TEAL, marker="o", lw=2.3, label="Free Cash Flow ($B)")
    for xi, ret in zip(x, divs + buyb):
        ax.text(xi, ret + 0.9, f"${ret:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs)
    ax.set_ylim(0, 45)
    ax.set_ylabel("USD Billions ($B)")
    ax.set_title("Shareholder Capital Returns (Dividends + Buybacks) vs. Free Cash Flow (FY2021A–FY2030E)")
    ax.legend(loc="upper left", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_10_capital_returns.png", "CVX Form 10-K (FY21-FY25), Q3'26 10-Q, Coverage Model Base Case")
    reg("chart_10_capital_returns.png", "Shareholder Capital Returns (Dividends & Buybacks) vs. Free Cash Flow", "CVX 10-K/10-Q & Model")

    # -------------------------------------------------------------------------
    # 11. chart_11_balance_sheet_leverage.png — Gross Debt, Unrestricted Cash, Net Debt & Net Debt Ratio
    # -------------------------------------------------------------------------
    bs_cols_idx = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13]
    bs_lbls = ["21A", "22A", "23A", "24A", "25A", "Q3'26A", "26E", "27E", "28E", "29E", "30E"]
    g_debt = np.array([ws_bs.cell(37, c).value / 1000.0 for c in bs_cols_idx])
    u_cash = np.array([ws_bs.cell(38, c).value / 1000.0 for c in bs_cols_idx])
    n_debt = np.array([ws_bs.cell(39, c).value / 1000.0 for c in bs_cols_idx])
    nd_rat = np.array([ws_bs.cell(40, c).value * 100.0 for c in bs_cols_idx])
    bx = np.arange(len(bs_lbls))

    fig, ax1 = plt.subplots(figsize=(8.4, 4.4))
    w = 0.28
    ax1.bar(bx - w, g_debt, width=w, color=NAVY, label="Total Gross Debt ($B)")
    ax1.bar(bx, u_cash, width=w, color=TEAL, label="Unrestricted Cash & ST Inv. ($B)")
    ax1.bar(bx + w, n_debt, width=w, color=SLATE, label="Net Debt ($B)")
    ax1.set_xticks(bx); ax1.set_xticklabels(bs_lbls)
    ax1.set_ylim(0, 48)
    ax1.set_ylabel("USD Billions ($B)")
    ax2 = ax1.twinx()
    ax2.plot(bx, nd_rat, color=CRIMSON, marker="o", lw=2.1, label="Net Debt Ratio (%)")
    for xi, rval in zip(bx, nd_rat):
        ax2.text(xi, rval + 0.8, f"{rval:.1f}%", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=CRIMSON)
    ax2.set_ylim(0, 24)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Net Debt Ratio (%)", color=CRIMSON)
    ax2.grid(False)
    ax1.axvline(5.5, color=AMBER, ls="--", lw=1.1)
    ax1.set_title("AA- Fortress Balance Sheet: Post-Hess Deleveraging & Net Debt Ratio (FY2021A–FY2030E)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", ncol=2, frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_11_balance_sheet_leverage.png", "CVX Form 10-K/Q3'26 10-Q & Coverage Model Base Case")
    reg("chart_11_balance_sheet_leverage.png", "Gross Debt, Unrestricted Cash, Net Debt & Net Debt Ratio", "CVX 10-K/10-Q & Model")

    # -------------------------------------------------------------------------
    # 12. chart_12_equity_affiliates_tco.png — Equity Affiliate Earnings & TCO Excess Cash Distributions
    # -------------------------------------------------------------------------
    eq_inc = np.array([ws_is.cell(7, c).value / 1000.0 for c in range(3, 13)])
    eq_dist = np.array([ws_cf.cell(9, c).value / 1000.0 for c in range(3, 13)])

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.bar(x - 0.18, eq_inc, width=0.36, color=NAVY, label="Income from Equity Affiliates ($B)")
    ax.bar(x + 0.18, eq_dist, width=0.36, color=[CRIMSON if v < 0 else TEAL for v in eq_dist], label="Cash Distributions Above/(Below) Earnings ($B)")
    ax.axhline(0, color="#333333", lw=0.9)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for xi, dv in zip(x, eq_dist):
        ax.text(xi + 0.18, dv + (0.25 if dv >= 0 else -0.55), f"{dv:+.1f}B", ha="center", fontsize=7.5, fontweight="bold",
                color=TEAL if dv >= 0 else CRIMSON)
    ax.set_xticks(x); ax.set_xticklabels(yrs)
    ax.set_ylim(-2.8, 10.2)
    ax.set_ylabel("USD Billions ($B)")
    ax.set_title("Equity Affiliates (TCO, CPChem, GS Caltex): Post-FGP Cash Distribution Inflection")
    ax.legend(loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_12_equity_affiliates_tco.png", "CVX Form 10-K Note 15, Q3'26 10-Q & Coverage Model")
    reg("chart_12_equity_affiliates_tco.png", "Equity Affiliate Income & Post-FGP Cash Distribution Inflection (TCO Harvest)", "CVX 10-K Note 15 & Model")

    # -------------------------------------------------------------------------
    # 13. chart_13_segment_earnings_mix.png — Upstream vs. Downstream Quarterly/Annual Earnings Surge
    # -------------------------------------------------------------------------
    seg_p = ["FY2023A", "FY2024A", "FY2025A", "9M 2025A", "9M 2026A"]
    up_e = np.array([17.438, 18.602, 12.822, 9.787, 17.789])
    dn_e = np.array([6.137, 1.727, 3.022, 2.199, 8.982])
    sx = np.arange(len(seg_p))

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    w = 0.34
    ax.bar(sx - w/2, up_e, width=w, color=NAVY, label="Worldwide Upstream Earnings ($B)")
    ax.bar(sx + w/2, dn_e, width=w, color=AMBER, label="Worldwide Downstream Earnings ($B)")
    for xi, u, d in zip(sx, up_e, dn_e):
        ax.text(xi - w/2, u + 0.35, f"${u:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(xi + w/2, d + 0.35, f"${d:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=AMBER)
    ax.set_xticks(sx); ax.set_xticklabels(seg_p)
    ax.set_ylim(0, 22.5)
    ax.set_ylabel("After-Tax Segment Earnings ($B)")
    ax.set_title("Segment Earnings Mix: 9M 2026 Downstream Boom (+308% YoY) & Upstream Surge")
    ax.legend(loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_13_segment_earnings_mix.png", "CVX FY2025 Form 10-K Note 14 & Q3 2026 Earnings Release")
    reg("chart_13_segment_earnings_mix.png", "Segment After-Tax Earnings: Upstream vs. Downstream (FY23–9M 2026A)", "CVX 10-K & Q3'26 8-K")

    # -------------------------------------------------------------------------
    # 14. chart_14_refining_capacity.png — Chevron Major Refinery Operable Capacity (kb/d)
    # -------------------------------------------------------------------------
    refs = ["Yeosu (50% GS Caltex)", "Pascagoula, MS", "El Segundo, CA", "Richmond, CA", "Map Ta Phut, TH", "Pasadena, TX", "Salt Lake City, UT"]
    caps = [400, 369, 290, 257, 175, 125, 58]
    cols_r = [TEAL, NAVY, CRIMSON, CRIMSON, BLUE, NAVY, NAVY]
    ry = np.arange(len(refs))

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    ax.barh(ry, caps, height=0.58, color=cols_r)
    for yi, cv in zip(ry, caps):
        lbl_extra = " (CA Regulatory Exposure)" if yi in (2, 3) else ""
        ax.text(cv + 6, yi, f"{cv} kb/d{lbl_extra}", va="center", fontsize=8.5, fontweight="bold", color="#222222")
    ax.set_yticks(ry); ax.set_yticklabels(refs)
    ax.invert_yaxis()
    ax.set_xlim(0, 560)
    ax.set_xlabel("Operable Crude Unit Capacity (Thousand Barrels per Day)")
    ax.set_title("Chevron Global Refining Capacity Footprint (YE2025 | Record 98% U.S. Utilization in Q3'26)")
    finish_fig(fig, CHART_DIR / "chart_14_refining_capacity.png", "CVX FY2025 Form 10-K Item 1 (filed 2026-02-24)")
    reg("chart_14_refining_capacity.png", "Global Refining Operable Capacity Footprint & California Exposure", "CVX FY2025 10-K Item 1")

    # -------------------------------------------------------------------------
    # 15. chart_15_cost_reduction_trajectory.png — Unit Cash Operating Cost ($/boe) Compression
    # -------------------------------------------------------------------------
    opex_sga = np.array([(ws_is.cell(12, c).value + ws_is.cell(13, c).value) for c in range(3, 13)])
    tot_boe_m = np.array([r["prod_total"] * 0.365 for r in snap["annual"]])
    unit_cost = opex_sga / tot_boe_m

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    ax1.bar(x, opex_sga / 1000.0, width=0.52, color=LT_BLUE, edgecolor=NAVY, lw=0.7, label="Consolidated Cash OpEx + SG&A ($B)")
    ax1.set_xticks(x); ax1.set_xticklabels(yrs)
    ax1.set_ylim(0, 44)
    ax1.set_ylabel("Consolidated OpEx + SG&A ($B)")
    ax2 = ax1.twinx()
    ax2.plot(x, unit_cost, color=NAVY, marker="o", lw=2.3, label="Unit OpEx + SG&A per Worldwide BOE ($/boe)")
    for xi, uc in zip(x, unit_cost):
        ax2.text(xi, uc + 0.55, f"${uc:.1f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_ylim(14, 32)
    ax2.set_ylabel("Unit Cash OpEx + SG&A ($/boe)", color=NAVY)
    ax2.grid(False)
    ax1.axvline(4.5, color=CRIMSON, ls="--", lw=1.1)
    ax1.set_title("Structural Cost Transformation ($3B–$4B Cuts + Hess Synergies + Bakken Midstream Reset)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_15_cost_reduction_trajectory.png", "CVX Form 10-K/10-Q & Coverage Model Base Case")
    reg("chart_15_cost_reduction_trajectory.png", "Structural Cost Transformation: Consolidated OpEx & Unit Cost per BOE", "CVX 10-K & Model")

    # -------------------------------------------------------------------------
    # 16. chart_16_peer_ev_ebitda_scatter.png — Peer Valuation: LTM EV/EBITDA vs. EBITDA Margin
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.5))
    for p in peers:
        ev_eb = p["calc_ev_m"] / p["ebitda_ltm_m"]
        eb_mg = p["ebitda_ltm_m"] / p["rev_ltm_m"] * 100.0
        is_c = p["ticker"] == "CVX"
        ax.scatter(eb_mg, ev_eb, s=220 if is_c else 115,
                   color=CRIMSON if is_c else (NAVY if p["ticker"] in ("XOM", "COP", "EOG", "OXY") else TEAL),
                   edgecolors="black", lw=1.0 if is_c else 0.7, zorder=5 if is_c else 3)
        dy = 0.25 if p["ticker"] not in ("TTE", "OXY") else -0.40
        dx = 0.8 if p["ticker"] != "CVX" else 1.2
        ax.text(eb_mg + dx, ev_eb + dy, f"{p['ticker']} ({ev_eb:.1f}x)", fontsize=8.8,
                fontweight="bold" if is_c else "normal", color=CRIMSON if is_c else "#222222")
    ax.axhline(snap["comps_stats"]["peer_median_ev_ebitda"], color=SLATE, ls="--", lw=1.2,
               label=f"Global Peer Median EV/EBITDA: {snap['comps_stats']['peer_median_ev_ebitda']:.1f}x")
    ax.axhline(snap["comps_stats"]["us_median_ev_ebitda"], color=NAVY, ls=":", lw=1.2,
               label=f"U.S. Peer Median EV/EBITDA: {snap['comps_stats']['us_median_ev_ebitda']:.1f}x")
    ax.set_xlabel("LTM EBITDA Margin (%)")
    ax.set_ylabel("LTM EV / EBITDA (x)")
    ax.set_xlim(14, 68); ax.set_ylim(1.0, 10.2)
    ax.set_title("Peer Valuation Benchmark: LTM EV/EBITDA vs. EBITDA Margin (CVX Trades at 61% Peer Premium)")
    ax.legend(loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_16_peer_ev_ebitda_scatter.png", "yfinance market data (2026-11-27 close) & Coverage Model Comps")
    reg("chart_16_peer_ev_ebitda_scatter.png", "Peer Comps Scatter: LTM EV/EBITDA vs. EBITDA Margin", "yfinance & Comps Tab")

    # -------------------------------------------------------------------------
    # 17. chart_17_peer_pe_divyield.png — Peer Forward P/E vs. Dividend Yield
    # -------------------------------------------------------------------------
    p_tks = [p["ticker"] for p in peers]
    p_fpe = [p["forward_pe"] for p in peers]
    p_dy = [p["div_yield_pct"] for p in peers]
    px_i = np.arange(len(p_tks))

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    ax1.bar(px_i, p_fpe, width=0.52, color=[CRIMSON if t == "CVX" else (NAVY if t in ("XOM","COP","EOG","OXY") else LT_BLUE) for t in p_tks],
            edgecolor="#333333", lw=0.6, label="Consensus Forward P/E (x)")
    for xi, fv in zip(px_i, p_fpe):
        ax1.text(xi, fv + 0.25, f"{fv:.1f}x", ha="center", fontsize=8.2, fontweight="bold", color="#222222")
    ax1.set_xticks(px_i); ax1.set_xticklabels(p_tks, fontweight="bold")
    ax1.set_ylim(0, 16)
    ax1.set_ylabel("Forward P/E Multiple (x)")
    ax2 = ax1.twinx()
    ax2.plot(px_i, p_dy, color=TEAL, marker="D", lw=2.0, label="Annualized Dividend Yield (%)")
    ax2.set_ylim(0, 6.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylabel("Dividend Yield (%)", color=TEAL)
    ax2.grid(False)
    ax1.set_title("Supermajor & Large-Cap E&P Peers: Forward P/E Multiple vs. Dividend Yield")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_17_peer_pe_divyield.png", "yfinance market data (2026-11-27 close) & Coverage Model Comps")
    reg("chart_17_peer_pe_divyield.png", "Peer Comparison: Forward P/E Multiple vs. Annualized Dividend Yield", "yfinance & Comps Tab")

    # -------------------------------------------------------------------------
    # 18. chart_18_dcf_ev_bridge.png — DCF Enterprise-to-Equity Value Waterfall ($B)
    # -------------------------------------------------------------------------
    pv_ufcf = snap["headline"]["dcf_perp_pv_ufcf"] / 1000.0
    pv_tv = snap["headline"]["dcf_perp_pv_tv"] / 1000.0
    ev_tot = snap["headline"]["dcf_perp_ev"] / 1000.0
    g_d = -snap["headline"]["gross_debt"] / 1000.0
    nci_v = -snap["headline"]["nci"] / 1000.0
    cash_v = snap["headline"]["cash"] / 1000.0
    eq_tot = (ev_tot + g_d + nci_v + cash_v)

    labels_w = ["PV of 5Y\nUFCF", "PV of Term.\nValue (t=5)", "Implied\nEV", "Less: Gross\nDebt", "Less: NCI\n(incl. HESM)", "Plus: Unrest.\nCash", "Implied\nEquity Val."]
    vals_w = [pv_ufcf, pv_tv, ev_tot, g_d, nci_v, cash_v, eq_tot]
    bottoms = [0, pv_ufcf, 0, ev_tot + g_d, ev_tot + g_d + nci_v, ev_tot + g_d + nci_v, 0]
    heights = [pv_ufcf, pv_tv, ev_tot, -g_d, -nci_v, cash_v, eq_tot]
    colors_w = [BLUE, NAVY, SLATE, CRIMSON, CRIMSON, TEAL, GREEN]
    wx = np.arange(len(labels_w))

    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    ax.bar(wx, heights, bottom=bottoms, width=0.56, color=colors_w, edgecolor="#222222", lw=0.6)
    for xi, (b, h, v) in enumerate(zip(bottoms, heights, vals_w)):
        y_pos = b + h + 7
        txt = f"${v:+.1f}B" if xi in (3, 4, 5) else f"${v:.1f}B"
        ax.text(xi, y_pos, txt, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
    ax.text(6, eq_tot / 2, f"$192.18/sh\n(1,965.2M sh)", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
    ax.set_xticks(wx); ax.set_xticklabels(labels_w, fontsize=8.5)
    ax.set_ylim(0, 465)
    ax.set_ylabel("USD Billions ($B)")
    ax.set_title("DCF Valuation Waterfall: Enterprise Value to Equity Value Bridge ($0 Non-Op Equity Add-Back)")
    finish_fig(fig, CHART_DIR / "chart_18_dcf_ev_bridge.png", "Coverage Model DCF Tab (Base Case: WACC 8.59%, g 2.00%, Q3'26 10-Q Bridge)")
    reg("chart_18_dcf_ev_bridge.png", "DCF Valuation Waterfall: Implied Enterprise Value to Equity Value Bridge", "DCF Tab & Q3'26 10-Q")

    # -------------------------------------------------------------------------
    # 19. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY — float fmt='.1f', NEVER fmt='d'!)
    # -------------------------------------------------------------------------
    grid = np.array(snap["sensitivity_perp"]["grid"])
    w_lbls = [f"{w:.2f}%" for w in snap["sensitivity_perp"]["wacc"]]
    g_lbls = [f"{g:.2f}%" for g in snap["sensitivity_perp"]["tg"]]

    fig, ax = plt.subplots(figsize=(7.6, 4.5))
    hm = sns.heatmap(grid, annot=True, fmt=".2f", cmap="RdYlGn", center=212.45,
                     xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
                     cbar_kws={"label": "Implied Share Price ($/sh vs. $212.45 Current)"}, ax=ax)
    # Prefix $ to annotations cleanly
    for txt in ax.texts:
        txt.set_text("$" + txt.get_text())
        txt.set_fontsize(9.5)
        txt.set_fontweight("bold")
    # Highlight Base center cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold")
    ax.set_title("DCF Perpetuity Sensitivity Heatmap: Implied Share Price (Base Center = $192.18 vs. $212.45)")
    finish_fig(fig, CHART_DIR / "chart_28_dcf_sensitivity_heatmap.png", "Coverage Model DCF Tab live 5x5 SUMPRODUCT Sensitivity Matrix")
    reg("chart_28_dcf_sensitivity_heatmap.png", "DCF 2-Way Sensitivity Heatmap: WACC vs. Terminal Growth (Core Priority Chart)", "DCF Tab 5x5 Matrix")

    # -------------------------------------------------------------------------
    # 20. chart_32_valuation_football_field.png (CORE PRIORITY) — Horizontal Football Field + Scenarios
    # -------------------------------------------------------------------------
    ff = snap["football_field"][:-1]  # Exclude blended row (shown as vertical line!)
    # Add Bear/Base/Bull Scenario DCF bar too for rich context!
    methods = [
        "DCF — Perpetuity Growth\n(50% Wt | ±50bps WACC, ±25bps g)",
        "DCF — Exit EV/EBITDA\n(Cross-Check | 6.3x–7.3x)",
        "Trading Comps — EV/EBITDA\n(25% Wt | 6.5x–8.0x FY27E)",
        "Trading Comps — Fwd P/E\n(25% Wt | 12.0x–15.0x FY27E)",
        "Scenario DCF Range\n(Bear $60 / Base $75 / Bull $88 Brent)",
        "52-Week Trading Range\n(Market Context | 0% Wt)",
        "Wall Street Consensus\n(yfinance Mean $241.63 | 0% Wt)",
    ]
    lows = [ff[0]["low"], ff[1]["low"], ff[2]["low"], ff[3]["low"], snap["scenarios"]["Bear"]["px_perp"], ff[4]["low"], ff[5]["low"]]
    bases = [ff[0]["base"], ff[1]["base"], ff[2]["base"], ff[3]["base"], snap["scenarios"]["Base"]["px_perp"], ff[4]["base"], ff[5]["base"]]
    highs = [ff[0]["high"], ff[1]["high"], ff[2]["high"], ff[3]["high"], snap["scenarios"]["Bull"]["px_perp"], ff[4]["high"], ff[5]["high"]]
    bar_cols = [NAVY, BLUE, TEAL, TEAL, AMBER, SLATE, "#7C3AED"]
    fy = np.arange(len(methods))

    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    for i in range(len(methods)):
        ax.barh(i, highs[i] - lows[i], left=lows[i], height=0.52, color=bar_cols[i], alpha=0.84, edgecolor="#222222", lw=0.7)
        ax.plot(bases[i], i, marker="D", color="white", markeredgecolor="black", ms=6.5, zorder=5)
        ax.text(lows[i] - 4, i, f"${lows[i]:.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color="#222222")
        ax.text(highs[i] + 4, i, f"${highs[i]:.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color="#222222")
    ax.axvline(212.45, color=CRIMSON, lw=2.0, ls="--", label="Current Price: $212.45 (2026-11-27)")
    ax.axvline(185.00, color=NAVY, lw=2.2, ls="-", label="12M Blended Price Target: $185 (-12.9% | SELL)")
    ax.set_yticks(fy); ax.set_yticklabels(methods, fontsize=8.5)
    ax.invert_yaxis()
    ax.set_xlim(35, 355)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price ($/share)")
    ax.set_title("Chevron Corporation (NYSE: CVX) — Valuation Football Field & Scenario Range")
    ax.legend(loc="lower right", frameon=True, facecolor="white")
    finish_fig(fig, CHART_DIR / "chart_32_valuation_football_field.png", "Coverage Model Valuation Summary Tab & yfinance (2026-11-27)")
    reg("chart_32_valuation_football_field.png", "Valuation Football Field & Scenario Range vs. Current & Target Price (Core Priority Chart)", "Valuation Summary Tab")

    # Write chart_index.txt
    idx_lines = [
        "CHEVRON CORPORATION (NYSE: CVX) — INITIATING COVERAGE CHART INDEX",
        "Report Date: 2026-11-30 | Latest Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        f"Total Charts Generated: {len(index_entries)}",
        "=" * 95,
    ]
    for i, (fn, title, src) in enumerate(index_entries, 1):
        idx_lines.append(f"{i:02d}. {fn:<42s} | {title} [{src}]")
    idx_lines += [
        "=" * 95,
        "Omitted Charts (No-Fabrication Compliance):",
        "- Undisclosed customer cohorts / retention / churn metrics: Not applicable to integrated oil & gas.",
        "- Private funding rounds / venture cap table: Not applicable (NYSE-listed since 1926).",
        "- Precedent M&A transaction multiples grid: Omitted as primary valuation (Hess acquisition PPA disclosed in text).",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Generated {len(index_entries)} charts at 300 DPI + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
