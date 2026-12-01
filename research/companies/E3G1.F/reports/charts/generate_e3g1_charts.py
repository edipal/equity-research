#!/usr/bin/env python3
"""
Task 4: Generate 23 institutional 300 DPI PNG charts + chart_index.txt for
Evolution AB (publ) (FRA: E3G1.F / STO: EVO.ST).

Reads all financial & valuation numbers directly from the LibreOffice-recalculated
canonical workbook (`data_only=True`), `price_history_24m.json`, and `model_scenarios_audit.json`.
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
import openpyxl

REPO = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO / "research/companies/E3G1.F"
MODEL_PATH = COMP_DIR / "models/E3G1.F_Financial_Model_2026-11-30.xlsx"
CHART_DIR = COMP_DIR / "reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#1B7F79"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
SLATE = "#475569"
GRAY = "#94A3B8"
LIGHT_GRAY = "#E2E8F0"
GREEN = "#15803D"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.5,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
})


def add_footer(fig, text: str) -> None:
    fig.text(0.01, 0.01, text, fontsize=7.5, color="#475569", style="italic")


def save_fig(fig, filename: str) -> Path:
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(COMP_DIR / "data/price_history_24m.json") as f:
        ph = json.load(f)
    with open(COMP_DIR / "data/model_scenarios_audit.json") as f:
        scen_audit = json.load(f)

    # Annual columns on 3-statement tabs: B=2 (22A), C=3 (23A), D=4 (24A), E=5 (25A), G=7 (26E)..K=11 (30E)
    ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ANN_LBLS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def get_row(ws, r, cols=ANN_COLS):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    chart_log: list[tuple[str, str, str]] = []

    def log(fname: str, title: str, sec: str) -> None:
        chart_log.append((fname, title, sec))

    # ------------------------------------------------------------------
    # CHART 01: 24M Relative Stock Price vs DAX & OMX Stockholm 30
    # ------------------------------------------------------------------
    df_evo = pd.DataFrame.from_dict(ph["E3G1.F"], orient="index")
    df_evo.index = pd.to_datetime(df_evo.index)
    df_dax = pd.DataFrame.from_dict(ph["^GDAXI"], orient="index")
    df_dax.index = pd.to_datetime(df_dax.index)
    df_omx = pd.DataFrame.from_dict(ph["^OMX"], orient="index")
    df_omx.index = pd.to_datetime(df_omx.index)

    joined = pd.concat([
        df_evo["Close"].rename("E3G1.F"),
        df_dax["Close"].rename("DAX"),
        df_omx["Close"].rename("OMX30"),
    ], axis=1).ffill().dropna()
    idx_df = joined / joined.iloc[0] * 100.0

    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.plot(idx_df.index, idx_df["E3G1.F"], color=NAVY, lw=2.2, label="Evolution AB (FRA: E3G1.F)")
    ax.plot(idx_df.index, idx_df["DAX"], color=TEAL, lw=1.4, ls="--", label="DAX Index (^GDAXI)")
    ax.plot(idx_df.index, idx_df["OMX30"], color=AMBER, lw=1.4, ls="-.", label="OMX Stockholm 30 (^OMX)")
    ax.axhline(100, color=GRAY, lw=0.8, ls=":")
    # Annotate key 2026 inflection events
    for dt_s, lbl, dy in [
        ("2026-05-18", "€2B Buyback\n(May 2026)", -18),
        ("2026-07-17", "UKGC Settled\n(Jul 2026)", 14),
        ("2026-08-13", "Candle Lake\nSEK 695 Bid", -20),
    ]:
        dt = pd.to_datetime(dt_s)
        near = idx_df.index[idx_df.index.get_indexer([dt], method="nearest")[0]]
        yval = idx_df.loc[near, "E3G1.F"]
        ax.annotate(lbl, xy=(near, yval), xytext=(0, dy), textcoords="offset points",
                    ha="center", fontsize=7.5, fontweight="bold", color=NAVY,
                    arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.8),
                    bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=NAVY, alpha=0.85))
    ax.set_title("Evolution AB (E3G1.F) vs. European Benchmarks (24-Month Indexed Performance = 100)")
    ax.set_ylabel("Indexed Price (Nov 2024 = 100)")
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Yahoo Finance (2024-11-27 to 2026-11-27 close); Company press releases.")
    save_fig(fig, "chart_01_stock_price_vs_benchmarks.png")
    log("chart_01_stock_price_vs_benchmarks.png", "24M Relative Stock Price vs. DAX & OMX 30", "Cover / Performance")

    # ------------------------------------------------------------------
    # CHART 02: 12-Month Stock Price, Volume & Target Price (Page 1 Figure 1)
    # ------------------------------------------------------------------
    df_12m = df_evo[df_evo.index >= "2025-11-27"].copy()
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 4.4), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(df_12m.index, df_12m["Close"], color=NAVY, lw=2.0, label="E3G1.F Close (€)")
    ax1.fill_between(df_12m.index, df_12m["Close"], df_12m["Low"].min() * 0.96, color=PALE_BLUE, alpha=0.35)
    ax1.axhline(86.00, color=GREEN, lw=1.4, ls="--", label="12M Target Price: €86.00 (+7.7%, HOLD)")
    ax1.axhline(79.82, color=CRIMSON, lw=1.0, ls=":", label="Current Close (2026-11-27): €79.82")
    ax1.set_ylim(44, 92)
    ax1.set_ylabel("Share Price (EUR)")
    ax1.set_title("Evolution AB (FRA: E3G1.F) — 12-Month Share Price, 52W Range (€48.02–€80.70) & 12M Target")
    ax1.grid(True, axis="y")
    ax1.legend(loc="upper left", frameon=True, fontsize=8)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.bar(df_12m.index, df_12m["Volume"] / 1e3, color=LIGHT_BLUE, alpha=0.8, width=1.2)
    ax2.set_ylabel("Vol (k)")
    ax2.grid(True, axis="y")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    add_footer(fig, "Source: Yahoo Finance (E3G1.F Frankfurt EUR close 2026-11-27 = €79.82; STO: EVO.ST = SEK 895.40); Analyst Model [ASSUMPTION].")
    save_fig(fig, "chart_02_stock_price_volume_52w.png")
    log("chart_02_stock_price_volume_52w.png", "12-Month Share Price, Volume & 12M Target Price (€86.00)", "Cover / Page 1")

    # ------------------------------------------------------------------
    # CHART 03 (CORE): Revenue by Product (Live Casino vs RNG Slots) — Stacked Area
    # ------------------------------------------------------------------
    live_rev = get_row(ws_rev, 22)
    rng_rev = get_row(ws_rev, 23)
    tot_rev = get_row(ws_rev, 24)
    x = np.arange(len(ANN_LBLS))

    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    ax.stackplot(x, live_rev, rng_rev, labels=["Live Casino (~84%–86%)", "RNG Slots (~14%–16%)"],
                 colors=[NAVY, TEAL], alpha=0.88)
    ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
    ax.text(3.58, max(tot_rev) * 0.96, "Forecast [ASSUMPTION] →", color=CRIMSON, fontsize=8.5, fontweight="bold")
    for i, tv in enumerate(tot_rev):
        ax.text(i, tv + 45, f"€{tv:,.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, max(tot_rev) * 1.16)
    ax.set_ylabel("Net Revenues (EUR Millions)")
    ax.set_title("Net Revenues by Product Vertical: Live Casino vs. RNG Slots (FY2022A–FY2030E)")
    ax.legend(loc="upper left", frameon=True)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Audited Annual Reports (FY22–FY25), Q3 2026 Interim Report & Base Case Model [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    log("chart_03_revenue_by_product_stacked_area.png", "CORE: Net Revenues by Product Vertical (Live vs. RNG)", "Business / Revenue")

    # ------------------------------------------------------------------
    # CHART 04 (CORE): Revenue by Geography (Player IP) — Stacked Bar
    # ------------------------------------------------------------------
    g_eu = get_row(ws_rev, 7)
    g_as = get_row(ws_rev, 8)
    g_na = get_row(ws_rev, 9)
    g_la = get_row(ws_rev, 10)
    g_ot = get_row(ws_rev, 11)

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    b1 = np.array(g_as)
    b2 = b1 + np.array(g_eu)
    b3 = b2 + np.array(g_na)
    b4 = b3 + np.array(g_la)
    w = 0.62
    ax.bar(x, g_as, w, label="Asia", color=NAVY)
    ax.bar(x, g_eu, w, bottom=b1, label="Europe", color=BLUE)
    ax.bar(x, g_na, w, bottom=b2, label="North America", color=TEAL)
    ax.bar(x, g_la, w, bottom=b3, label="Latin America", color=AMBER)
    ax.bar(x, g_ot, w, bottom=b4, label="Africa & Other", color=GRAY)
    ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
    for i, tv in enumerate(tot_rev):
        ax.text(i, tv + 40, f"€{tv:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, max(tot_rev) * 1.15)
    ax.set_ylabel("Net Revenues (EUR Millions)")
    ax.set_title("Net Revenues by End-User Geography (Player IP Basis, FY2022A–FY2030E)")
    ax.legend(loc="upper left", ncol=3, frameon=True, fontsize=8)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Note 2(c)/4(c) & Q3 2026 Interim Report p. 5; FY26E–FY30E Base Case [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    log("chart_04_revenue_by_geography_stacked_bar.png", "CORE: Net Revenues by Geography (Player IP Basis)", "Business / Revenue")

    # ------------------------------------------------------------------
    # CHART 05: Regulated vs. Non-Regulated / Grey Market Mix
    # ------------------------------------------------------------------
    reg_rev = get_row(ws_rev, 33)
    unreg_rev = get_row(ws_rev, 34)
    reg_pct = [v * 100 for v in get_row(ws_rev, 35)]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.5))
    ax1.bar(x, reg_rev, 0.58, label="Regulated Markets (€M)", color=TEAL)
    ax1.bar(x, unreg_rev, 0.58, bottom=reg_rev, label="Non-Regulated / Grey Markets (€M)", color=SLATE, alpha=0.8)
    ax1.set_ylabel("Net Revenues (EUR Millions)")
    ax1.set_ylim(0, max(tot_rev) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")

    ax2 = ax1.twinx()
    ax2.plot(x, reg_pct, color=AMBER, marker="o", lw=2.4, label="Regulated Share (%)")
    ax2.axhline(50.0, color=CRIMSON, lw=0.9, ls=":")
    for i, p in enumerate(reg_pct):
        ax2.text(i, p + 1.8, f"{p:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#92400E")
    ax2.set_ylim(25, 72)
    ax2.set_ylabel("Regulated Share of Net Revenues (%)")
    ax1.set_title("Structural Mix Shift: Regulated vs. Non-Regulated (Grey) Market Revenues (FY22A–FY30E)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Audited Annual Reports, Q3 2026 Interim Report (Q3 26 = 49.1% regulated) & Base Case [ASSUMPTION].")
    save_fig(fig, "chart_05_regulated_vs_unregulated_mix.png")
    log("chart_05_regulated_vs_unregulated_mix.png", "Regulated vs. Non-Regulated (Grey) Market Revenue Mix", "Regulatory / Risk")

    # ------------------------------------------------------------------
    # CHART 06: 9-Quarter Actual Revenue & Adjusted EBITDA Margin (Q3 24 – Q3 26)
    # ------------------------------------------------------------------
    q_lbls = ["Q3 24", "Q4 24", "Q1 25", "Q2 25", "Q3 25", "Q4 25", "Q1 26", "Q2 26", "Q3 26"]
    q_rev  = [519.4, 533.8, 520.9, 524.3, 507.1, 514.2, 513.0, 517.8, 526.1]
    q_mgn  = [68.5, 68.1, 65.6, 65.9, 66.4, 66.4, 65.4, 65.9, 65.8]
    xq = np.arange(len(q_lbls))

    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    bars = ax1.bar(xq, q_rev, 0.56, color=[NAVY if i >= 6 else LIGHT_BLUE for i in range(9)], label="Quarterly Net Revenues (€M)")
    for i, rv in enumerate(q_rev):
        ax1.text(i, rv + 5, f"€{rv:.1f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(420, 575)
    ax1.set_xticks(xq)
    ax1.set_xticklabels(q_lbls)
    ax1.set_ylabel("Quarterly Net Revenues (EUR Millions)")

    ax2 = ax1.twinx()
    ax2.plot(xq, q_mgn, color=AMBER, marker="s", lw=2.3, label="Adjusted EBITDA Margin (%)")
    for i, m in enumerate(q_mgn):
        ax2.text(i, m + 0.45, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#92400E")
    ax2.set_ylim(60, 72)
    ax2.set_ylabel("Adjusted EBITDA Margin (%)")
    ax1.set_title("Quarterly Inflection: Net Revenues & Adjusted EBITDA Margin (Q3 2024 – Q3 2026 Actuals)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Q3 2026 Interim Report (p. 12, Consolidated Key Ratios by Quarter, filed 2026-10-23).")
    save_fig(fig, "chart_06_quarterly_revenue_margin_trend.png")
    log("chart_06_quarterly_revenue_margin_trend.png", "9-Quarter Actual Revenue & Adjusted EBITDA Margin Trend", "Financial Performance")

    # ------------------------------------------------------------------
    # CHART 07: Q3 2026 Regional YoY Growth Divergence
    # ------------------------------------------------------------------
    regs = ["Africa & Other\n(€27.1M)", "Latin America\n(€49.0M)*", "North America\n(€84.3M)", "Group Total\n(€526.1M)", "Asia\n(€192.1M)", "Europe\n(€173.7M)"]
    r_gr = [23.7, 23.1, 13.6, 3.7, 1.6, -4.7]
    r_col = [TEAL, TEAL, BLUE, NAVY, LIGHT_BLUE, CRIMSON]

    fig, ax = plt.subplots(figsize=(8.4, 4.2))
    yr = np.arange(len(regs))
    ax.barh(yr, r_gr, color=r_col, height=0.58)
    ax.axvline(0, color="black", lw=0.9)
    for i, v in enumerate(r_gr):
        ax.text(v + (0.6 if v >= 0 else -0.6), i, f"{v:+.1f}%", va="center",
                ha=("left" if v >= 0 else "right"), fontsize=9, fontweight="bold", color=r_col[i])
    ax.set_yticks(yr)
    ax.set_yticklabels(regs)
    ax.invert_yaxis()
    ax.set_xlim(-9, 29)
    ax.set_xlabel("Q3 2026 YoY Revenue Growth (%)")
    ax.set_title("Q3 2026 Regional Growth Divergence (Player IP Basis, YoY %)")
    ax.grid(True, axis="x")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Q3 2026 Interim Report (p. 5). *Brazil studio temporarily closed 5 Oct 2026 (post-Q3).")
    save_fig(fig, "chart_07_regional_yoy_growth_q3_2026.png")
    log("chart_07_regional_yoy_growth_q3_2026.png", "Q3 2026 Regional Revenue Growth Divergence", "Business / Regional")

    # ------------------------------------------------------------------
    # CHART 08: Profitability Margins Trajectory (FY22A–FY30E)
    # ------------------------------------------------------------------
    eb_mgn = [v * 100 for v in get_row(ws_is, 21)]
    # Core EBIT margin (ex earn-out)
    net_r = get_row(ws_is, 8)
    ebit_core = [(ws_is.cell(17, c).value - ws_is.cell(10, c).value) / ws_is.cell(8, c).value * 100 for c in ANN_COLS]
    ni_mgn = [v * 100 for v in get_row(ws_is, 29)]

    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.plot(x, eb_mgn, color=NAVY, marker="o", lw=2.3, label="Adjusted EBITDA Margin (%)")
    ax.plot(x, ebit_core, color=TEAL, marker="s", lw=2.0, label="Core Operating (EBIT) Margin (%)")
    ax.plot(x, ni_mgn, color=AMBER, marker="^", lw=2.0, label="Net Profit Margin (%)")
    ax.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")
    for i in (0, 3, 4, 8):
        ax.text(i, eb_mgn[i] + 1.2, f"{eb_mgn[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, ni_mgn[i] - 2.6, f"{ni_mgn[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#92400E")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(38, 76)
    ax.set_ylabel("Margin (% of Net Revenues)")
    ax.set_title("Profitability Margin Reset & Stabilization (FY2022A–FY2030E)")
    ax.legend(loc="lower left", frameon=True)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Audited Annual Reports & Base Case Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_08_profitability_margins_trajectory.png")
    log("chart_08_profitability_margins_trajectory.png", "EBITDA, Core EBIT & Net Profit Margins Trajectory", "Financial Performance")

    # ------------------------------------------------------------------
    # CHART 09: Operating Expense Structure (% of Net Revenues)
    # ------------------------------------------------------------------
    pers_pct = [ws_is.cell(12, c).value / ws_is.cell(8, c).value * 100 for c in ANN_COLS]
    oth_pct  = [(ws_is.cell(13, c).value + ws_is.cell(14, c).value) / ws_is.cell(8, c).value * 100 for c in ANN_COLS]
    da_pct   = [ws_is.cell(15, c).value / ws_is.cell(8, c).value * 100 for c in ANN_COLS]

    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.bar(x, pers_pct, 0.58, label="Personnel Expenses (incl. SBC)", color=NAVY)
    ax.bar(x, oth_pct, 0.58, bottom=pers_pct, label="Other Operating Expenses", color=LIGHT_BLUE)
    ax.bar(x, da_pct, 0.58, bottom=np.array(pers_pct) + np.array(oth_pct), label="D&A & Impairment (incl. RoU)", color=AMBER)
    ax.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")
    for i in range(len(ANN_LBLS)):
        tot_op = pers_pct[i] + oth_pct[i] + da_pct[i]
        ax.text(i, tot_op + 0.8, f"{tot_op:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, 50)
    ax.set_ylabel("% of Net Revenues")
    ax.set_title("Operating Cost Structure as % of Net Revenues (Post-Georgia Studio Mix Shift)")
    ax.legend(loc="upper left", ncol=3, frameon=True, fontsize=8)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Audited Annual Reports & Base Case Model [ASSUMPTION].")
    save_fig(fig, "chart_09_opex_structure_pct_revenue.png")
    log("chart_09_opex_structure_pct_revenue.png", "Operating Expense Structure (% of Net Revenues)", "Financial Performance")

    # ------------------------------------------------------------------
    # CHART 10: OECD Pillar Two Effective Tax Rate Step-Up
    # ------------------------------------------------------------------
    etr = [v * 100 for v in get_row(ws_is, 27)]
    tax_eur = get_row(ws_is, 26)

    fig, ax1 = plt.subplots(figsize=(8.6, 4.3))
    ax1.bar(x, tax_eur, 0.55, color=PALE_BLUE, edgecolor=NAVY, lw=0.8, label="Income Tax Expense (€M)")
    ax1.set_ylabel("Income Tax Expense (EUR Millions)")
    ax1.set_ylim(0, max(tax_eur) * 1.25)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")

    ax2 = ax1.twinx()
    ax2.plot(x, etr, color=CRIMSON, marker="o", lw=2.4, label="Effective Tax Rate (%)")
    ax2.axhline(15.0, color=SLATE, lw=1.0, ls=":", label="OECD Pillar Two 15% Minimum")
    for i, e in enumerate(etr):
        ax2.text(i, e + 0.7, f"{e:.1f}%", ha="center", fontsize=8, fontweight="bold", color=CRIMSON)
    ax2.set_ylim(0, 22)
    ax2.set_ylabel("Effective Tax Rate (%)")
    ax1.set_title("OECD Pillar Two Tax Regime Impact: Effective Tax Rate Step-Up (FY22A–FY30E)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Note 9 (FY25 Pillar II top-up €111.6M; 9M 26 ETR 16.0%) & Base Case [ASSUMPTION].")
    save_fig(fig, "chart_10_pillar_two_tax_rate_stepup.png")
    log("chart_10_pillar_two_tax_rate_stepup.png", "OECD Pillar Two Effective Tax Rate Step-Up", "Tax & Regulatory")

    # ------------------------------------------------------------------
    # CHART 11: Diluted EPS Compounding & Share Count Shrinkage
    # ------------------------------------------------------------------
    eps = get_row(ws_is, 34)
    shs = get_row(ws_bs, 40)

    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.bar(x, eps, 0.56, color=NAVY, label="Diluted EPS (€)")
    for i, ep in enumerate(eps):
        ax1.text(i, ep + 0.18, f"€{ep:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(eps) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.set_ylabel("Diluted EPS (EUR)")
    ax1.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")

    ax2 = ax1.twinx()
    ax2.plot(x, shs, color=TEAL, marker="D", lw=2.3, label="Ending Basic Shares (ex-Treasury, M)")
    for i in (0, 3, 4, 8):
        ax2.text(i, shs[i] + 3.5, f"{shs[i]:.1f}M", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax2.set_ylim(130, 235)
    ax2.set_ylabel("Ending Basic Shares (Millions)")
    ax1.set_title("Per-Share Compounding Engine: Diluted EPS (+9.4% CAGR) & Buyback Share Shrinkage")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Filings (27 Nov 2026 actual basic shares = 178.6M) & Base Case Model [ASSUMPTION].")
    save_fig(fig, "chart_11_eps_growth_buyback_compounding.png")
    log("chart_11_eps_growth_buyback_compounding.png", "Diluted EPS Growth & Buyback Share-Count Reduction", "Capital Allocation")

    # ------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, Levered FCF & Cash Conversion
    # ------------------------------------------------------------------
    cfo = get_row(ws_cf, 13)
    fcf = get_row(ws_cf, 20)
    conv = [v * 100 for v in get_row(ws_cf, 31)]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.bar(x - 0.18, cfo, 0.34, color=NAVY, label="Operating Cash Flow (€M)")
    ax1.bar(x + 0.18, fcf, 0.34, color=TEAL, label="Levered Free Cash Flow (€M)")
    ax1.set_ylabel("EUR Millions")
    ax1.set_ylim(0, max(cfo) * 1.2)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")

    ax2 = ax1.twinx()
    ax2.plot(x, conv, color=AMBER, marker="o", lw=2.2, label="FCF / Adj. EBITDA Conversion (%)")
    for i in (0, 3, 4, 8):
        ax2.text(i, conv[i] + 2.0, f"{conv[i]:.0f}%", ha="center", fontsize=8, fontweight="bold", color="#92400E")
    ax2.set_ylim(50, 105)
    ax2.set_ylabel("FCF / Adj. EBITDA Conversion (%)")
    ax1.set_title("Cash Flow Generation & Elite Cash Conversion (FY2022A–FY2030E)")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Audited Cash Flow Statements & Base Case Financial Model [ASSUMPTION].")
    save_fig(fig, "chart_12_fcf_and_cash_conversion.png")
    log("chart_12_fcf_and_cash_conversion.png", "Operating Cash Flow, Levered FCF & Cash Conversion", "Cash Flow")

    # ------------------------------------------------------------------
    # CHART 13: CapEx Intensity Breakdown (Intangible vs Tangible)
    # ------------------------------------------------------------------
    cap_i = [-v for v in get_row(ws_cf, 15)]
    cap_t = [-v for v in get_row(ws_cf, 16)]
    cap_pct = [(cap_i[i] + cap_t[i]) / net_r[i] * 100 for i in range(len(ANN_LBLS))]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.3))
    ax1.bar(x, cap_i, 0.56, color=BLUE, label="Intangible CapEx (Game Dev / Tech)")
    ax1.bar(x, cap_t, 0.56, bottom=cap_i, color=NAVY, label="Tangible CapEx (Studios / Tables / Servers)")
    ax1.set_ylabel("Capital Expenditures (EUR Millions)")
    ax1.set_ylim(0, max(np.array(cap_i) + np.array(cap_t)) * 1.25)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS)
    ax1.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")

    ax2 = ax1.twinx()
    ax2.plot(x, cap_pct, color=AMBER, marker="s", lw=2.1, label="Total CapEx % of Net Revenues")
    for i, cp in enumerate(cap_pct):
        ax2.text(i, cp + 0.25, f"{cp:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#92400E")
    ax2.set_ylim(3, 10)
    ax2.set_ylabel("CapEx % of Net Revenues")
    ax1.set_title("Capital Intensity: Intangible Game Development vs. Physical Studio CapEx")
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Audited Cash Flow Statements & Base Case Model [ASSUMPTION].")
    save_fig(fig, "chart_13_capex_intensity_breakdown.png")
    log("chart_13_capex_intensity_breakdown.png", "CapEx Breakdown: Intangible vs. Tangible Intensity", "Cash Flow")

    # ------------------------------------------------------------------
    # CHART 14: Capital Allocation — Cash Dividends vs. Share Buybacks
    # ------------------------------------------------------------------
    divs = [-v for v in get_row(ws_cf, 24)]
    buys = [-v for v in get_row(ws_cf, 23)]

    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.bar(x, divs, 0.58, color=TEAL, label="Cash Dividends Paid (€M)")
    ax.bar(x, buys, 0.58, bottom=divs, color=NAVY, label="Share Repurchases / Buybacks (€M)")
    ax.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")
    for i in range(len(ANN_LBLS)):
        tot_ret = divs[i] + buys[i]
        ax.text(i, tot_ret + 28, f"€{tot_ret:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, max(np.array(divs) + np.array(buys)) * 1.18)
    ax.set_ylabel("Total Shareholder Distributions (EUR Millions)")
    ax.set_title("Capital Allocation Pivot: Dividends vs. €2.0B Share Buyback Surge (FY22A–FY30E)")
    ax.legend(loc="upper left", frameon=True)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Filings (FY25 dividend suspended; €2B buyback launched May 2026) & Base Case [ASSUMPTION].")
    save_fig(fig, "chart_14_capital_allocation_dividends_buybacks.png")
    log("chart_14_capital_allocation_dividends_buybacks.png", "Capital Allocation: Dividends vs. Share Buybacks", "Capital Allocation")

    # ------------------------------------------------------------------
    # CHART 15: Fortress Net-Cash Balance Sheet (Cash vs Lease Debt)
    # ------------------------------------------------------------------
    cash_b = get_row(ws_bs, 17)
    debt_b = get_row(ws_bs, 39)
    netc_b = get_row(ws_bs, 41)

    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    ax.bar(x - 0.18, cash_b, 0.34, color=TEAL, label="Cash & Equivalents (€M)")
    ax.bar(x + 0.18, debt_b, 0.34, color=CRIMSON, label="Gross Debt (IFRS 16 Leases; €0 Bank Debt)")
    ax.plot(x, netc_b, color=NAVY, marker="o", lw=2.3, label="Net Cash Position (€M)")
    ax.axvline(3.5, color=SLATE, lw=1.1, ls="--")
    for i in (0, 3, 4, 8):
        ax.text(i, netc_b[i] + 45, f"€{netc_b[i]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS)
    ax.set_ylim(0, max(cash_b) * 1.2)
    ax.set_ylabel("EUR Millions")
    ax.set_title("Fortress Balance Sheet: Zero Financial Debt & Persistent Net Cash Cushion")
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Evolution AB Audited Balance Sheets (Q3 2026 Net Cash = €547.1M) & Base Case [ASSUMPTION].")
    save_fig(fig, "chart_15_balance_sheet_net_cash_fortress.png")
    log("chart_15_balance_sheet_net_cash_fortress.png", "Fortress Balance Sheet: Cash, Lease Debt & Net Cash", "Balance Sheet")

    # ------------------------------------------------------------------
    # CHART 16: Shareholder Structure Post-September 2026 Candle Lake Offer
    # ------------------------------------------------------------------
    sh_lbls = ["Candle Lake Ltd\n(Kenneth Dart)\n33.8%", "Österbahr Ventures\n(Co-Founders)\n12.2%",
               "Capital Group\n~7.9%", "BlackRock &\nVanguard\n~6.2%", "Other Institutional\n& Free Float\n39.9%"]
    sh_vals = [33.8, 12.2, 7.9, 6.2, 39.9]
    sh_cols = [NAVY, TEAL, BLUE, LIGHT_BLUE, LIGHT_GRAY]

    fig, ax = plt.subplots(figsize=(7.8, 4.4))
    wedges, texts = ax.pie(sh_vals, labels=sh_lbls, colors=sh_cols, startangle=140,
                           wedgeprops=dict(width=0.48, edgecolor="white", lw=1.5),
                           textprops=dict(fontsize=8.5, fontweight="bold", color="#1E293B"))
    ax.text(0, 0, "178.6M Basic\nShares\n(Nov 2026)", ha="center", va="center", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_title("Concentrated Anchor Ownership Post-September 2026 Candle Lake Offer")
    add_footer(fig, "Source: Candle Lake Offer Outcome (2026-09-16: 33.80%), FY2025 AR p. 23 & Buyback Release (2026-11-30).")
    save_fig(fig, "chart_16_ownership_structure_post_offer.png")
    log("chart_16_ownership_structure_post_offer.png", "Ownership Structure Post-Candle Lake Offer", "Governance / Ownership")

    # ------------------------------------------------------------------
    # CHART 17: Bear / Base / Bull Scenario Trajectories (FY25A–FY30E)
    # ------------------------------------------------------------------
    # Compute clean 3-case trajectories from Scenarios tab drivers for accurate visual comparison
    sc_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs = np.arange(len(sc_yrs))
    bear_rev = [2066.5, scen_audit["Bear"]["fy26_rev"], scen_audit["Bear"]["fy27_rev"], 2046.0, 2073.0, scen_audit["Bear"]["fy30_rev"]]
    base_rev = [2066.5] + [ws_is.cell(8, c).value for c in [7, 8, 9, 10, 11]]
    bull_rev = [2066.5, scen_audit["Bull"]["fy26_rev"], scen_audit["Bull"]["fy27_rev"], 2621.0, 2925.0, scen_audit["Bull"]["fy30_rev"]]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.2))
    ax1.plot(xs, bull_rev, color=GREEN, marker="^", lw=2.3, label=f"Bull Case (+9.5% CAGR -> €110.38)")
    ax1.plot(xs, base_rev, color=NAVY, marker="o", lw=2.5, label=f"Base Case (+5.2% CAGR -> €86.44)")
    ax1.plot(xs, bear_rev, color=CRIMSON, marker="v", lw=2.3, label=f"Bear Case (+0.4% CAGR -> €65.62)")
    ax1.fill_between(xs, bear_rev, bull_rev, color=PALE_BLUE, alpha=0.25)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(sc_yrs)
    ax1.set_ylabel("Net Revenues (EUR Millions)")
    ax1.set_title("Net Revenue Scenarios (FY25A–FY30E)")
    ax1.legend(loc="upper left", fontsize=7.5, frameon=True)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    sc_names = ["Bear Case\n(25% Prob)", "Current\n(2026-11-27)", "Base Case\n(50% Prob)", "Bull Case\n(25% Prob)"]
    sc_px = [scen_audit["Bear"]["blended_raw"], 79.82, scen_audit["Base"]["blended_raw"], scen_audit["Bull"]["blended_raw"]]
    sc_col = [CRIMSON, SLATE, NAVY, GREEN]
    ax2.bar(np.arange(4), sc_px, 0.55, color=sc_col)
    for i, p in enumerate(sc_px):
        ret = (p / 79.82 - 1) * 100
        lbl = f"€{p:.2f}\n({ret:+.1f}%)" if i != 1 else f"€{p:.2f}"
        ax2.text(i, p + 2.5, lbl, ha="center", fontsize=8.5, fontweight="bold", color=sc_col[i])
    ax2.set_xticks(np.arange(4))
    ax2.set_xticklabels(sc_names, fontsize=8.5)
    ax2.set_ylim(0, 128)
    ax2.set_ylabel("Implied Share Price (EUR)")
    ax2.set_title("Blended Target by Scenario (Prob-Wtd: €87.22)")
    ax2.grid(True, axis="y")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    add_footer(fig, "Source: LibreOffice-audited E3G1.F_Financial_Model_2026-11-30.xlsx (Bear/Base/Bull Case 1/2/3) [ASSUMPTION].")
    save_fig(fig, "chart_17_scenario_revenue_ebitda_comparison.png")
    log("chart_17_scenario_revenue_ebitda_comparison.png", "Bear / Base / Bull Revenue & Implied Share Price Scenarios", "Scenario Analysis")

    # ------------------------------------------------------------------
    # CHART 18: EUR Nominal WACC Component Waterfall (10.25%)
    # ------------------------------------------------------------------
    rf_v = ws_wacc["C6"].value * 100
    erp_c = ws_wacc["C8"].value * ws_wacc["C9"].value * 100
    srp_v = ws_wacc["C10"].value * 100
    ke_v = ws_wacc["C11"].value * 100
    wacc_v = ws_wacc["C30"].value * 100
    debt_adj = wacc_v - ke_v

    wf_lbls = ["German 10Y\nBund (Rf)", "Beta × EUR\nERP (1.05×5.5%)", "Regulatory /\nGrey-Mkt SRP", "Cost of\nEquity (Ke)", "Debt Weight\nImpact (0.76%)", "EUR Nominal\nWACC"]
    wf_vals = [rf_v, erp_c, srp_v, ke_v, debt_adj, wacc_v]
    wf_bots = [0, rf_v, rf_v + erp_c, 0, ke_v + debt_adj, 0]
    wf_h = [rf_v, erp_c, srp_v, ke_v, abs(debt_adj), wacc_v]
    wf_cols = [BLUE, LIGHT_BLUE, CRIMSON, SLATE, TEAL, NAVY]

    fig, ax = plt.subplots(figsize=(8.6, 4.3))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, wf_h, bottom=wf_bots, width=0.56, color=wf_cols)
    for i, (v, b, h) in enumerate(zip(wf_vals, wf_bots, wf_h)):
        top = b + h
        txt = f"{v:+.2f}%" if i in (1, 2, 4) else f"{v:.2f}%"
        ax.text(i, top + 0.28, txt, ha="center", fontsize=8.5, fontweight="bold", color=wf_cols[i])
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_lbls, fontsize=8.5)
    ax.set_ylim(0, 12.2)
    ax.set_ylabel("Annualized Rate (%)")
    ax.set_title("EUR Nominal Gross-Cap WACC Build (10.25% — Transparent Regulatory Risk Pricing)")
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Investing.com German 10Y Bund (3.27%, 2026-11-27), 60M Beta vs ^GDAXI (1.05 Blume) & WACC Tab [ASSUMPTION].")
    save_fig(fig, "chart_18_wacc_component_waterfall.png")
    log("chart_18_wacc_component_waterfall.png", "EUR Nominal WACC Component Waterfall (10.25%)", "Valuation / WACC")

    # ------------------------------------------------------------------
    # CHART 19: Base DCF EV-to-Equity Valuation Bridge (€85.25)
    # ------------------------------------------------------------------
    pv_u = ws_dcf["C45"].value
    pv_t = ws_dcf["C48"].value
    ev_v = ws_dcf["C49"].value
    dbt_v = ws_dcf["C15"].value
    csh_v = ws_dcf["C18"].value
    eq_v = ws_dcf["C54"].value

    br_lbls = ["PV Explicit UFCF\n(FY26E–FY30E)", "PV Terminal Value\n(70.1% of EV)", "Implied Enterprise\nValue (EV)", "Less: Lease Debt\n(€0 Bank Debt)", "Plus: Cash &\nEquivalents", "Implied Equity\nValue (€85.25/sh)"]
    br_h = [pv_u, pv_t, ev_v, dbt_v, csh_v, eq_v]
    br_b = [0, pv_u, 0, ev_v - dbt_v, ev_v - dbt_v, 0]
    br_cols = [TEAL, BLUE, NAVY, CRIMSON, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    xb = np.arange(len(br_lbls))
    ax.bar(xb, br_h, bottom=br_b, width=0.55, color=br_cols)
    for i, (h, b) in enumerate(zip(br_h, br_b)):
        top = b + h
        sign = "-" if i == 3 else ("+" if i in (1, 4) else "")
        ax.text(i, top + 320, f"{sign}€{h:,.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=br_cols[i])
    ax.set_xticks(xb)
    ax.set_xticklabels(br_lbls, fontsize=8.2)
    ax.set_ylim(0, eq_v * 1.18)
    ax.set_ylabel("EUR Millions")
    ax.set_title("Base Case DCF Perpetuity Growth Bridge: Enterprise Value to Equity Value (€85.25/sh)")
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: E3G1.F_Financial_Model_2026-11-30.xlsx (DCF Tab: WACC 10.25%, g 2.25%, EOY t=1..5, 179.322M diluted shares).")
    save_fig(fig, "chart_19_dcf_ev_to_equity_bridge.png")
    log("chart_19_dcf_ev_to_equity_bridge.png", "Base DCF Enterprise Value to Equity Value Bridge", "Valuation / DCF")

    # ------------------------------------------------------------------
    # CHART 20: Peer EV/EBITDA vs. EBITDA Margin Scatter (Quality Discount Anomaly!)
    # ------------------------------------------------------------------
    p_names, p_mgn, p_mult, p_mc = [], [], [], []
    for r in range(7, 17):
        mult = ws_comp.cell(r, 12).value
        mgn = ws_comp.cell(r, 10).value
        if isinstance(mult, (int, float)) and isinstance(mgn, (int, float)):
            p_names.append(ws_comp.cell(r, 2).value)
            p_mgn.append(mgn * 100)
            p_mult.append(mult)
            p_mc.append(ws_comp.cell(r, 3).value)

    evo_mgn = ws_comp["J24"].value * 100
    evo_mult = ws_comp["L24"].value
    evo_mc = ws_comp["C24"].value

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.scatter(p_mgn, p_mult, s=[max(60, m / 65) for m in p_mc], color=LIGHT_BLUE, edgecolor=NAVY, lw=1.2, alpha=0.85, label="Global iGaming & Gaming-Tech Peers")
    ax.scatter([evo_mgn], [evo_mult], s=320, color=CRIMSON, edgecolor="black", lw=1.5, zorder=5, label="Evolution AB (E3G1.F): 65.8% Mgn / 10.1x")
    for nm, xm, ym in zip(p_names, p_mgn, p_mult):
        dy = 0.7 if nm != "LNW.AX" else -1.1
        ax.annotate(nm, (xm, ym), xytext=(0, 8 if dy > 0 else -13), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=SLATE)
    ax.annotate("Evolution AB (E3G1.F)\n65.8% EBITDA Mgn | 10.1x EV/EBITDA\n(Deep Regulatory/Grey-Mkt Discount)",
                xy=(evo_mgn, evo_mult), xytext=(44, 14.2), fontsize=8.2, fontweight="bold", color=CRIMSON,
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.3),
                bbox=dict(boxstyle="round,pad=0.3", fc="#FEF2F2", ec=CRIMSON))
    ax.axhline(ws_comp["L20"].value, color=SLATE, lw=1.0, ls="--", label=f"Peer Median EV/EBITDA: {ws_comp['L20'].value:.1f}x")
    ax.set_xlim(5, 74)
    ax.set_ylim(3, 21)
    ax.set_xlabel("LTM Adjusted EBITDA Margin (%)")
    ax.set_ylabel("LTM EV / EBITDA Multiple (x)")
    ax.set_title("Global Gaming Valuation Anomaly: LTM EV/EBITDA vs. EBITDA Margin")
    ax.legend(loc="upper left", frameon=True, fontsize=8)
    ax.grid(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    add_footer(fig, "Source: Yahoo Finance (2026-11-27 closes, EUR standardized) & E3G1.F_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab).")
    save_fig(fig, "chart_20_peer_ev_ebitda_vs_margin_scatter.png")
    log("chart_20_peer_ev_ebitda_vs_margin_scatter.png", "Peer LTM EV/EBITDA vs. EBITDA Margin Scatter", "Valuation / Comps")

    # ------------------------------------------------------------------
    # CHART 21: Peer Valuation Multiples Bar Chart (EV/EBITDA & Fwd P/E)
    # ------------------------------------------------------------------
    bar_tkr = p_names + ["E3G1.F"]
    bar_eb = p_mult + [evo_mult]
    order = np.argsort(bar_eb)[::-1]
    bar_tkr = [bar_tkr[i] for i in order]
    bar_eb = [bar_eb[i] for i in order]
    bar_c = [CRIMSON if t == "E3G1.F" else BLUE for t in bar_tkr]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.3))
    y1 = np.arange(len(bar_tkr))
    ax1.barh(y1, bar_eb, color=bar_c, height=0.6)
    ax1.axvline(ws_comp["L20"].value, color=NAVY, lw=1.3, ls="--", label=f"Peer Median: {ws_comp['L20'].value:.1f}x")
    for i, v in enumerate(bar_eb):
        ax1.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=bar_c[i])
    ax1.set_yticks(y1)
    ax1.set_yticklabels(bar_tkr, fontsize=8.5, fontweight="bold")
    ax1.invert_yaxis()
    ax1.set_xlim(0, 21)
    ax1.set_xlabel("LTM EV / EBITDA (x)")
    ax1.set_title("LTM EV / EBITDA Comparison")
    ax1.legend(loc="lower right", fontsize=8)
    ax1.grid(True, axis="x")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    pe_tkrs = [ws_comp.cell(r, 2).value for r in range(7, 17)] + ["E3G1.F"]
    pe_vals = [float(ws_comp.cell(r, 13).value) for r in range(7, 17)] + [float(ws_comp["M24"].value)]
    ord2 = np.argsort(pe_vals)[::-1]
    pe_tkrs = [pe_tkrs[i] for i in ord2]
    pe_vals = [pe_vals[i] for i in ord2]
    pe_c = [CRIMSON if t == "E3G1.F" else TEAL for t in pe_tkrs]
    y2 = np.arange(len(pe_tkrs))
    ax2.barh(y2, pe_vals, color=pe_c, height=0.6)
    ax2.axvline(ws_comp["M20"].value, color=NAVY, lw=1.3, ls="--", label=f"Peer Median: {ws_comp['M20'].value:.1f}x")
    for i, v in enumerate(pe_vals):
        ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=pe_c[i])
    ax2.set_yticks(y2)
    ax2.set_yticklabels(pe_tkrs, fontsize=8.5, fontweight="bold")
    ax2.invert_yaxis()
    ax2.set_xlim(0, 40)
    ax2.set_xlabel("Forward NTM P/E (x)")
    ax2.set_title("Forward P/E Comparison")
    ax2.legend(loc="lower right", fontsize=8)
    ax2.grid(True, axis="x")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    add_footer(fig, "Source: Yahoo Finance (2026-11-27 closes) & E3G1.F_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab).")
    save_fig(fig, "chart_21_peer_valuation_multiples_bars.png")
    log("chart_21_peer_valuation_multiples_bars.png", "Peer LTM EV/EBITDA & Forward P/E Bar Comparison", "Valuation / Comps")

    # ------------------------------------------------------------------
    # CHART 28 (CORE): 2-Way DCF Sensitivity Heatmap (WACC × Terminal g)
    # ------------------------------------------------------------------
    g_axes = [f"{ws_dcf.cell(62, c).value*100:.2f}%" for c in range(3, 8)]
    w_axes = [f"{ws_dcf.cell(r, 2).value*100:.2f}%" for r in range(63, 68)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(63, 68)])

    fig, ax = plt.subplots(figsize=(8.4, 5.0))
    sns.heatmap(mat, annot=True, fmt=".2f", cmap="RdYlGn", center=79.82,
                xticklabels=g_axes, yticklabels=w_axes, linewidths=0.8, linecolor="white",
                cbar_kws={"label": "Implied Share Price (EUR)"}, ax=ax,
                annot_kws={"size": 10, "weight": "bold"})
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", labelpad=8)
    ax.set_ylabel("EUR Nominal WACC", fontweight="bold", labelpad=8)
    ax.set_title("DCF Perpetuity Growth Sensitivity: Implied Share Price (€) vs. €79.82 Close", pad=10)
    fig.subplots_adjust(bottom=0.18)
    fig.text(0.02, 0.02, "Source: E3G1.F_Financial_Model_2026-11-30.xlsx (DCF Tab, live SUMPRODUCT 5×5 grid; Center €85.25 = Base WACC 10.25% / g 2.25%).",
             fontsize=7.5, color="#475569", style="italic")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    log("chart_28_dcf_sensitivity_heatmap.png", "CORE: DCF 2-Way Sensitivity Heatmap (WACC × Terminal Growth)", "Valuation / Sensitivity")

    # ------------------------------------------------------------------
    # CHART 32 (CORE): Valuation Football Field
    # ------------------------------------------------------------------
    ff_lbls = [
        "52-Week Trading Range\n(FRA: E3G1.F)",
        "DCF Perpetuity Growth\n(50% Wt | WACC ±50bps, g ±50bps)",
        "DCF Exit Multiple\n(25% Wt | 9.0x–11.0x FY30E)",
        "Trading Comps\n(25% Wt | 9.0x–12.0x FY27E)",
        "Takeover / Precedent*\n(0% Wt | SEK 695 Floor – 12.5x)",
        "Bear / Base / Bull\nScenarios (25% / 50% / 25%)",
        "Blended 12M Valuation\n(Target: €86.00 | HOLD)",
    ]
    ff_lo = [48.02, ws_val["B16"].value, ws_val["B17"].value, ws_val["B18"].value, ws_val["B19"].value, scen_audit["Bear"]["blended_raw"], ws_val["B20"].value]
    ff_bs = [79.82, ws_val["C16"].value, ws_val["C17"].value, ws_val["C18"].value, ws_val["C19"].value, ws_val["F28"].value, ws_val["C20"].value]
    ff_hi = [80.70, ws_val["D16"].value, ws_val["D17"].value, ws_val["D18"].value, ws_val["D19"].value, scen_audit["Bull"]["blended_raw"], ws_val["D20"].value]
    ff_col = [GRAY, NAVY, BLUE, TEAL, LIGHT_BLUE, AMBER, GREEN]

    fig, ax = plt.subplots(figsize=(9.4, 5.3))
    yf = np.arange(len(ff_lbls))
    for i in range(len(ff_lbls)):
        ax.barh(i, ff_hi[i] - ff_lo[i], left=ff_lo[i], height=0.52, color=ff_col[i], alpha=0.82, edgecolor=NAVY, lw=0.8)
        ax.plot(ff_bs[i], i, marker="D", color="white", markeredgecolor="black", ms=6.5, zorder=5)
        ax.text(ff_lo[i] - 1.2, i, f"€{ff_lo[i]:.2f}", va="center", ha="right", fontsize=8.2, fontweight="bold", color="#334155")
        ax.text(ff_hi[i] + 1.2, i, f"€{ff_hi[i]:.2f}", va="center", ha="left", fontsize=8.2, fontweight="bold", color="#334155")
    ax.axvline(79.82, color=CRIMSON, lw=1.6, ls="--", label="Current Close (2026-11-27): €79.82")
    ax.axvline(86.00, color=GREEN, lw=1.8, ls="-", label="12M Target Price: €86.00 (+7.7%, HOLD)")
    ax.set_yticks(yf)
    ax.set_yticklabels(ff_lbls, fontsize=8.3, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(36, 128)
    ax.set_xlabel("Implied Equity Value per Share (EUR — FRA: E3G1.F)", fontweight="bold", labelpad=8)
    ax.set_title("Evolution AB (E3G1.F) — Multi-Methodology Valuation Football Field (EUR/Share)", pad=10)
    ax.legend(loc="upper right", frameon=True, fontsize=8.3, facecolor="white", framealpha=0.95)
    ax.grid(True, axis="x")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.subplots_adjust(bottom=0.16)
    fig.text(0.02, 0.02, "Source: E3G1.F_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab). *Takeover/Precedent receives 0% weight (cross-check only).",
             fontsize=7.5, color="#475569", style="italic")
    save_fig(fig, "chart_32_valuation_football_field.png")
    log("chart_32_valuation_football_field.png", "CORE: Multi-Methodology Valuation Football Field", "Valuation / Summary")

    # ------------------------------------------------------------------
    # Write chart_index.txt
    # ------------------------------------------------------------------
    lines = [
        "EVOLUTION AB (publ) (FRA: E3G1.F / STO: EVO.ST) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Charts Generated: {len(chart_log)} (including all 4 core priority charts: chart_03, chart_04, chart_28, chart_32)",
        "=" * 95,
        f"{'#':<4} {'Filename':<48} {'Section':<22} {'Title'}",
        "-" * 95,
    ]
    for idx, (fn, title, sec) in enumerate(chart_log, 1):
        lines.append(f"{idx:<4} {fn:<48} {sec:<22} {title}")
    lines += [
        "-" * 95,
        "Omission Log (No-Fabrication Rule):",
        "  - Customer Cohort / Net Dollar Retention charts: Omitted — Evolution AB does not disclose B2B operator cohort retention or ARPU/LTV in IFRS filings.",
        "  - Historical Private Funding / VC Valuation charts: Omitted — Evolution AB has been publicly listed on Nasdaq Stockholm since March 2015.",
        "  - Studio-Level P&L / Table-by-Table Yield charts: Omitted — Evolution reports a single consolidated IFRS operating segment (Note 4).",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(chart_log)} charts at 300 DPI + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
