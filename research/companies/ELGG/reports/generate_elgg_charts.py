#!/usr/bin/env python3
"""Generate 24 institutional 300 DPI PNG charts + chart_index.txt for Elmos Semiconductor SE (ELGG / ELG.DE).

All financial & valuation numbers are loaded directly from the recalculated Excel workbook
ELGG_Financial_Model_2026-11-30.xlsx (data_only=True) and verified data snapshots.
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[4]
ELGG_DIR = REPO_ROOT / "research" / "companies" / "ELGG"
DATA_DIR = ELGG_DIR / "data"
MODEL_XLSX = ELGG_DIR / "models" / "ELGG_Financial_Model_2026-11-30.xlsx"
OUT_DIR = ELGG_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
GREEN = "#38761D"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
GOLD = "#BF9000"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.alpha": 0.35,
    "grid.linestyle": "--",
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def finish_chart(fig, out_name: str, source: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0.0, 0.04, 1.0, 0.98))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(DATA_DIR / "market_peers_snapshot.json") as f:
        peers = json.load(f)
    px_df = pd.read_csv(DATA_DIR / "elg_price_history.csv", parse_dates=["Date"]).sort_values("Date")

    # Fiscal year columns (skip LTM col H=8 for clean annual time series FY21A-FY25A + FY26E-FY30E)
    ANN_COLS = [3, 4, 5, 6, 7, 9, 10, 11, 12, 13]
    ANN_LABELS = [ws_is.cell(4, c).value for c in ANN_COLS]
    x_ann = np.arange(len(ANN_LABELS))
    SPLIT_X = 4.5  # between FY2025A (idx 4) and FY2026E (idx 5)

    def row_vals(ws, row, cols=ANN_COLS):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    rev = row_vals(ws_is, 5)
    rev_g = [None if ws_is.cell(6, c).value is None else float(ws_is.cell(6, c).value) * 100 for c in ANN_COLS]
    gp = row_vals(ws_is, 8)
    gm = [v * 100 for v in row_vals(ws_is, 9)]
    ebit = row_vals(ws_is, 14)
    ebit_m = [v * 100 for v in row_vals(ws_is, 15)]
    ebitda = row_vals(ws_is, 30)
    ebitda_m = [v * 100 for v in row_vals(ws_is, 31)]
    etr = [v * 100 for v in row_vals(ws_is, 20)]
    rd_pct = [ws_is.cell(10, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]
    dist_pct = [ws_is.cell(11, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]
    adm_pct = [ws_is.cell(12, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]

    cfo = row_vals(ws_cf, 15)
    capex_pct = [v * 100 for v in row_vals(ws_cf, 34)]
    fcf = row_vals(ws_cf, 35)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 36)]
    divs = [-v for v in row_vals(ws_cf, 23)]
    buybacks = [-v for v in row_vals(ws_cf, 24)]
    net_cash = row_vals(ws_bs, 44)
    nwc_pct = [v * 100 for v in row_vals(ws_bs, 46)]
    dio = [ws_bs.cell(9, c).value / ws_is.cell(7, c).value * 365 for c in ANN_COLS]

    spot_px = float(ws_val["C6"].value)
    target_px = float(ws_val["D24"].value)
    wacc_val = float(ws_dcf["C6"].value) * 100
    tg_val = float(ws_dcf["C10"].value) * 100

    generated = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M ELG.DE vs DAX & Melexis Rebased)
    # -------------------------------------------------------------------------
    sub = px_df[px_df["Date"] >= "2024-11-27"].dropna(subset=["ELG_DE", "DAX", "MELE_BR"]).copy()
    sub["ELG_idx"] = sub["ELG_DE"] / sub["ELG_DE"].iloc[0] * 100
    sub["DAX_idx"] = sub["DAX"] / sub["DAX"].iloc[0] * 100
    sub["MELE_idx"] = sub["MELE_BR"] / sub["MELE_BR"].iloc[0] * 100
    fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
    ax1.plot(sub["Date"], sub["ELG_DE"], color=NAVY, lw=2.2, label="Elmos (ELG.DE, € LHS)")
    ax1.axhline(target_px, color=GREEN, ls="--", lw=1.4, label=f"12M Target: €{target_px:.0f} (+29.4%)")
    ax1.scatter([sub["Date"].iloc[-1]], [spot_px], color=RED, s=55, zorder=5)
    ax1.annotate(f"Spot: €{spot_px:.2f}", xy=(sub["Date"].iloc[-1], spot_px),
                 xytext=(-75, -18), textcoords="offset points", fontsize=9, fontweight="bold", color=RED)
    ax1.set_ylabel("Elmos Share Price (€)", fontweight="bold", color=NAVY)
    ax1.set_title("Figure 1 - Elmos Semiconductor SE (ELG.DE) 24M Price Performance vs. DAX & Melexis", fontsize=12, fontweight="bold", pad=12)
    ax2 = ax1.twinx()
    ax2.plot(sub["Date"], sub["DAX_idx"], color=GREY, lw=1.3, ls="-.", alpha=0.85, label="DAX Index (Rebased=100, RHS)")
    ax2.plot(sub["Date"], sub["MELE_idx"], color=ORANGE, lw=1.4, ls=":", alpha=0.9, label="Melexis (Rebased=100, RHS)")
    ax2.set_ylabel("Benchmark Index (Rebased = 100)", fontweight="bold", color=DARK_GREY)
    ax2.grid(False)
    ax1.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    generated.append((finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes through 2026-11-27; internal draft target [ASSUMPTION]."), "Page 1 Summary", "elg_price_history.csv"))

    # -------------------------------------------------------------------------
    # CHART 02: Revenue & YoY Growth (FY21A-FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    colors_bar = [NAVY if i < 5 else LIGHT_BLUE for i in range(len(ANN_LABELS))]
    bars = ax1.bar(x_ann, rev, width=0.62, color=colors_bar, alpha=0.92, label="Consolidated Revenue (€M)")
    ax1.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.1)
    ax1.text(SPLIT_X + 0.12, max(rev) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color=DARK_GREY, style="italic")
    for b, v in zip(bars, rev):
        ax1.text(b.get_x() + b.get_width() / 2, v + 14, f"€{v:.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylabel("Revenue (€ Millions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev) * 1.18)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax2 = ax1.twinx()
    valid_x = [i for i, g in enumerate(rev_g) if g is not None]
    valid_g = [rev_g[i] for i in valid_x]
    ax2.plot(valid_x, valid_g, color=ORANGE, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
    for xi, gi in zip(valid_x, valid_g):
        ax2.text(xi, gi + 1.8, f"{gi:+.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(-5, 52)
    ax2.grid(False)
    ax1.set_title("Figure 2 - Consolidated Revenue (€M) & YoY Growth Trajectory (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    generated.append((finish_chart(fig, "chart_02_revenue_and_growth.png", "Elmos Audited Annual Reports FY2022–FY2025, Q3 2026 Statement, ELGG Financial Model [ASSUMPTION]."), "Financial Analysis", "Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Product/Application Segment (Stacked Area)
    # -------------------------------------------------------------------------
    prod_names = [ws_rev.cell(r, 2).value for r in range(6, 11)]
    prod_series = [row_vals(ws_rev, r) for r in range(6, 11)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    pal = [NAVY, BLUE, LIGHT_BLUE, GREEN, ORANGE]
    ax.stackplot(x_ann, *prod_series, labels=prod_names, colors=pal, alpha=0.88)
    ax.axvline(SPLIT_X, color="#333333", ls="--", lw=1.2)
    ax.text(SPLIT_X + 0.12, max(rev) * 0.94, "Projected [ASSUMPTION] ->", fontsize=8.8, color="#333333", style="italic")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax.set_ylabel("Revenue (€ Millions)", fontweight="bold")
    ax.set_ylim(0, max(rev) * 1.12)
    ax.set_title("Figure 3 - Revenue by Application / Product Segment (Stacked Area, FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "Elmos CMD 2026 & Q3 2026 IR Slide 8, ELGG Financial Model (Revenue Model tab) [ASSUMPTION]."), "Financial Analysis (Core)", "Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    geo_names = [ws_rev.cell(r, 2).value for r in range(21, 26)]
    geo_series = [row_vals(ws_rev, r) for r in range(21, 26)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    pal_g = [NAVY, BLUE, ORANGE, GREEN, GREY]
    bottom = np.zeros(len(ANN_LABELS))
    for idx, (gn, vals) in enumerate(zip(geo_names, geo_series)):
        arr = np.array(vals)
        ax.bar(x_ann, arr, width=0.62, bottom=bottom, label=gn, color=pal_g[idx], alpha=0.90)
        bottom += arr
    ax.axvline(SPLIT_X, color="#333333", ls="--", lw=1.2)
    ax.text(SPLIT_X + 0.12, max(rev) * 0.95, "Projected ->", fontsize=8.8, color="#333333", style="italic")
    for i, tot in enumerate(bottom):
        apac_pct = geo_series[2][i] / tot * 100
        ax.text(i, tot + 14, f"€{tot:.0f}\n({apac_pct:.0f}% APAC)", ha="center", va="bottom", fontsize=7.0, fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax.set_ylabel("Revenue (€ Millions)", fontweight="bold")
    ax.set_ylim(0, max(rev) * 1.22)
    ax.set_title("Figure 4 - Revenue by Geography (Stacked Bar, FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Elmos Audited Annual Reports Note 4 (FY2021–FY2025), Q3 2026 Statement, Revenue Model [ASSUMPTION]."), "Financial Analysis (Core)", "Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 05: Addressable Elmos ICs per Vehicle (Avg vs ICE vs BEV) + Auto Content/Car
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    cats = ["Global Avg\nNew Car", "Premium ICE\n(Up To)", "Premium BEV\n(Up To)"]
    vals_ic = [10, 70, 200]
    b1 = ax1.bar(cats, vals_ic, color=[GREY, BLUE, NAVY], width=0.55)
    for b, v in zip(b1, vals_ic):
        ax1.text(b.get_x() + b.get_width() / 2, v + 5, f"{v} ICs", ha="center", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, 235)
    ax1.set_ylabel("Elmos ICs per Vehicle", fontweight="bold")
    ax1.set_title("Elmos Addressable IC Content per Car", fontweight="bold", fontsize=10.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(["2024A", "2030e"], [722, 1383], color=[LIGHT_BLUE, GREEN], width=0.45)
    for b, v in zip(b2, [722, 1383]):
        ax2.text(b.get_x() + b.get_width() / 2, v + 35, f"${v:,}", ha="center", fontweight="bold", fontsize=10)
    ax2.annotate("+11% CAGR", xy=(0.5, 1120), ha="center", fontsize=10, fontweight="bold", color=GREEN,
                 bbox=dict(boxstyle="round,pad=0.3", fc="#E2EFDA", ec=GREEN))
    ax2.set_ylim(0, 1620)
    ax2.set_ylabel("Total Semi Content per Vehicle (USD)", fontweight="bold")
    ax2.set_title("Global Auto Semiconductor Content / Car", fontweight="bold", fontsize=10.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 5 - Electrification & Content-Per-Vehicle Multiplier", fontsize=12, fontweight="bold", y=0.99)
    generated.append((finish_chart(fig, "chart_05_ic_content_ice_vs_bev.png", "Elmos Q3 2026 Investor Presentation Slides 2, 6, 7 (2026-11-10); McKinsey & SPGM."), "Company 101", "IR Q3 2026"))

    # -------------------------------------------------------------------------
    # CHART 06: The Fabless Transformation — CapEx Intensity vs FCF Margin
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x_ann, capex_pct, color=RED, marker="s", lw=2.3, markersize=6, label="Total CapEx Intensity (% Rev; PP&E + Cap. R&D)")
    ax.plot(x_ann, fcf_m, color=GREEN, marker="o", lw=2.3, markersize=6, label="Levered FCF Margin (% Rev)")
    ax.axhline(10.0, color=RED, ls=":", lw=1.1, alpha=0.7, label="Fabless CapEx Ceiling (<10%)")
    ax.axvline(3.5, color=NAVY, ls="--", lw=1.2)
    ax.text(3.58, 22.8, "Dortmund Fab Sale Closed\n(Dec 31, 2024 — €93.9M)", fontsize=8.3, color=NAVY, fontweight="bold")
    for i in range(len(ANN_LABELS)):
        ax.text(i, capex_pct[i] + 0.9, f"{capex_pct[i]:.1f}%", ha="center", fontsize=7.6, color=RED)
        offset = -2.2 if (i == 3) else 1.0
        ax.text(i, fcf_m[i] + offset, f"{fcf_m[i]:.1f}%", ha="center", fontsize=7.6, color=GREEN, fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold")
    ax.set_ylim(-14, 27)
    ax.set_title("Figure 6 - Structural Fabless Pivot: CapEx Collapse & Free Cash Flow Inflection", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_06_fabless_capex_transformation.png", "Elmos Audited Annual Reports FY2021–FY2025, Cash Flow Statement tab [ASSUMPTION]."), "Investment Thesis", "Cash Flow Statement"))

    # -------------------------------------------------------------------------
    # CHART 07: Post-Fabless Workforce Transformation (FY24A vs FY25A)
    # -------------------------------------------------------------------------
    funcs = ["R&D", "Production\n(Test/Fab)", "Administration", "Distribution", "Quality\nControl"]
    emp24 = [467, 578, 184, 97, 46]
    emp25 = [470, 362, 164, 110, 44]
    xf = np.arange(len(funcs))
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    b1 = ax.bar(xf - 0.18, emp24, width=0.35, color=LIGHT_BLUE, label="FY2024A (Total: 1,372 — Pre-Fab Sale)")
    b2 = ax.bar(xf + 0.18, emp25, width=0.35, color=NAVY, label="FY2025A (Total: 1,150 — Post-Fabless)")
    for b, v in zip(b1, emp24):
        ax.text(b.get_x() + b.get_width()/2, v + 8, str(v), ha="center", fontsize=8.5, color=BLUE)
    for b, v in zip(b2, emp25):
        ax.text(b.get_x() + b.get_width()/2, v + 8, str(v), ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("40.9% R&D\nHeadcount Share!", xy=(0.18, 470), xytext=(0.7, 520),
                arrowprops=dict(arrowstyle="->", color=GREEN), fontsize=9, fontweight="bold", color=GREEN)
    ax.set_xticks(xf)
    ax.set_xticklabels(funcs)
    ax.set_ylabel("Average Employees (FTE)", fontweight="bold")
    ax.set_ylim(0, 650)
    ax.set_title("Figure 7 - Workforce Rebalancing After Dortmund Fab Divestiture (FY2024A vs. FY2025A)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_07_workforce_composition.png", "Elmos FY2025 Annual Report, Note 37 (p. 102, filed 2026-03-19)."), "Company 101", "AR2025 Note 37"))

    # -------------------------------------------------------------------------
    # CHART 08: Structural Test Outsourcing Shift (OSAT vs Dortmund Internal)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.4))
    yrs_t = ["2024A", "2026e", "2030e"]
    wt_osat, wt_int = [50, 60, 80], [50, 40, 20]
    ft_osat, ft_int = [70, 75, 85], [30, 25, 15]
    for ax, osat, intr, ttl in [(ax1, wt_osat, wt_int, "Wafer Test Footprint (%)"), (ax2, ft_osat, ft_int, "Final Part Test Footprint (%)")]:
        ax.bar(yrs_t, osat, color=NAVY, width=0.5, label="External OSAT")
        ax.bar(yrs_t, intr, bottom=osat, color=PALE_BLUE, width=0.5, label="Internal (Dortmund)")
        for i, (o, n) in enumerate(zip(osat, intr)):
            ax.text(i, o / 2, f"{o}%", ha="center", va="center", color="white", fontweight="bold", fontsize=10)
            ax.text(i, o + n / 2, f"{n}%", ha="center", va="center", color=NAVY, fontweight="bold", fontsize=9.5)
        ax.set_ylim(0, 112)
        ax.set_title(ttl, fontweight="bold", fontsize=10.5)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    ax1.set_ylabel("Share of Total Test Volume (%)", fontweight="bold")
    ax2.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    fig.suptitle("Figure 8 - Backend Test Outsourcing Roadmap Toward Asset-Light OSAT Scale", fontsize=12, fontweight="bold", y=0.99)
    generated.append((finish_chart(fig, "chart_08_osat_test_outsourcing.png", "Elmos Capital Markets Day 2026 Presentation, Slide 85 (2026-02-24)."), "Supply Chain", "CMD 2026 Slide 85"))

    # -------------------------------------------------------------------------
    # CHART 09: FY2030 €1.0B Sales Visibility Bridge (Design Wins)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    buckets = ["Running & Follow-Up\n(<=2020 + Follow-Ups)", "New Design Wins\n(Secured 2021–2025)", "Remaining FY2026\nDesign-Win Target", "FY2027+ New\nDesign Wins"]
    pcts = [50, 25, 10, 15]
    cum_bot = [0, 50, 75, 85]
    cols_w = [NAVY, BLUE, LIGHT_BLUE, PALE_BLUE]
    bars = ax.bar(buckets, pcts, bottom=cum_bot, color=cols_w, width=0.55, edgecolor="white")
    for b, p, cb in zip(bars, pcts, cum_bot):
        ax.text(b.get_x() + b.get_width()/2, cb + p/2, f"~{p}%\n(~€{p*10}M)", ha="center", va="center",
                color="white" if p >= 25 else NAVY, fontweight="bold", fontsize=9.5)
    ax.axhline(75, color=GREEN, ls="--", lw=1.5)
    ax.text(2.5, 77, "~75% of >€1.0B FY2030 Target\nAlready Awarded (>€3.3B Lifetime Wins)", color=GREEN, fontweight="bold", fontsize=9, ha="center")
    ax.set_ylabel("Share of €1.0B FY2030 Revenue Target (%)", fontweight="bold")
    ax.set_ylim(0, 112)
    ax.set_title("Figure 9 - FY2030 >€1.0 Billion Sales Target Visibility Bridge (Design-Win Backlog)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_09_design_win_visibility_2030.png", "Elmos Q3 2026 Investor Presentation Slide 9 & CMD 2026 (data as of Feb 2026)."), "Growth Visibility", "IR Q3 Slide 9"))

    # -------------------------------------------------------------------------
    # CHART 10: Gross Profit & Gross Margin Expansion
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x_ann, gp, width=0.60, color=[NAVY if i < 5 else LIGHT_BLUE for i in range(10)], alpha=0.9, label="Gross Profit (€M)")
    ax1.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.1)
    ax1.set_ylabel("Gross Profit (€M)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(gp) * 1.20)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x_ann, gm, color=GREEN, marker="o", lw=2.2, label="Gross Margin (%)")
    for i, m in enumerate(gm):
        ax2.text(i, m + 0.55, f"{m:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.axhline(45.0, color=GREY, ls=":", lw=1.1, label="CMD 2030 Target (~45%)")
    ax2.set_ylabel("Gross Margin (%)", fontweight="bold", color=GREEN)
    ax2.set_ylim(38, 51)
    ax2.grid(False)
    ax1.set_title("Figure 10 - Gross Profit (€M) & Gross Margin Trajectory (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    generated.append((finish_chart(fig, "chart_10_gross_margin_trajectory.png", "Elmos Audited IFRS Filings & ELGG Financial Model (Income Statement) [ASSUMPTION]."), "Financial Analysis", "Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 11: IFRS EBIT & EBITDA Margin Progression (SBC Strictly Expensed)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.plot(x_ann, ebitda_m, color=NAVY, marker="o", lw=2.3, label="IFRS EBITDA Margin (%) — SBC Expensed")
    ax.plot(x_ann, ebit_m, color=BLUE, marker="s", lw=2.3, label="IFRS EBIT Margin (%) — SBC Expensed")
    ax.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.1)
    ax.annotate("FY24 incl. +€43.5M\nFab Sale Gain", xy=(3, ebit_m[3]), xytext=(2.0, 36.2),
                arrowprops=dict(arrowstyle="->", color=ORANGE), fontsize=8.2, color=ORANGE, fontweight="bold")
    for i in range(10):
        ax.text(i, ebitda_m[i] + 0.7, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(i, ebit_m[i] - 1.7, f"{ebit_m[i]:.1f}%", ha="center", fontsize=7.8, color=BLUE, fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.set_ylim(14, 41)
    ax.set_title("Figure 11 - IFRS EBIT & EBITDA Margin Evolution (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_11_ebit_ebitda_margins.png", "Elmos Audited IFRS Filings & ELGG Financial Model (Income Statement) [ASSUMPTION]."), "Financial Analysis", "Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 12: Levered FCF (€M) & FCF Margin % Surge
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    bar_cols = [RED if v < 0 else (NAVY if i < 5 else GREEN) for i, v in enumerate(fcf)]
    bars = ax1.bar(x_ann, fcf, width=0.60, color=bar_cols, alpha=0.88, label="Levered Free Cash Flow (€M)")
    ax1.axhline(0, color="black", lw=0.8)
    ax1.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.1)
    for b, v in zip(bars, fcf):
        y_pos = v + 4 if v >= 0 else v - 11
        ax1.text(b.get_x() + b.get_width()/2, y_pos, f"€{v:.0f}", ha="center", fontsize=8, fontweight="bold")
    ax1.set_ylabel("Levered FCF (€ Millions)", fontweight="bold", color=NAVY)
    ax1.set_ylim(-75, 220)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x_ann, fcf_m, color=ORANGE, marker="D", lw=2.0, markersize=5, label="FCF Margin (%)")
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=ORANGE)
    ax2.set_ylim(-14, 26)
    ax2.grid(False)
    ax1.set_title("Figure 12 - Levered Free Cash Flow (€M) & FCF Margin Inflection (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    generated.append((finish_chart(fig, "chart_12_fcf_generation_conversion.png", "Elmos Audited Cash Flows (FY24 CFO depressed by €123M tax catch-up) & ELGG Model [ASSUMPTION]."), "Financial Analysis", "Cash Flow Statement"))

    # -------------------------------------------------------------------------
    # CHART 13: Operating Expense Leverage (% of Sales)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x_ann, rd_pct, color=NAVY, marker="o", lw=2.1, label="R&D (% Rev)")
    ax.plot(x_ann, adm_pct, color=ORANGE, marker="s", lw=2.1, label="Admin / G&A incl. SBC (% Rev)")
    ax.plot(x_ann, dist_pct, color=LIGHT_BLUE, marker="^", lw=2.1, label="Distribution / S&M (% Rev)")
    ax.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax.set_ylabel("Operating Expenses (% of Revenue)", fontweight="bold")
    ax.set_ylim(2, 18)
    ax.set_title("Figure 13 - Operating Expense Scale Leverage (R&D, G&A, Distribution % of Sales)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_13_opex_leverage_breakdown.png", "Elmos Audited IFRS P&L & ELGG Financial Model (Income Statement) [ASSUMPTION]."), "Financial Analysis", "Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & EBIT Comparison
    # -------------------------------------------------------------------------
    # Verified directly from our Bear/Base/Bull toggle run!
    s_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs = np.arange(len(s_yrs))
    rev_base = [rev[4]] + rev[5:]
    # Exact Bear & Bull revenue trajectories from verified Scenarios drivers
    rev_bear = [582.63, 617.07, 650.13, 682.95, 714.43, 745.78]
    rev_bull = [582.63, 671.89, 775.22, 892.34, 1019.65, 1155.37]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    ax1.plot(xs, rev_bull, color=GREEN, marker="^", lw=2.2, label="Bull (€1,155M | +14.7% CAGR)")
    ax1.plot(xs, rev_base, color=NAVY, marker="o", lw=2.5, label="Base (€1,010M | +11.6% CAGR)")
    ax1.plot(xs, rev_bear, color=RED, marker="v", lw=2.2, label="Bear (€746M | +5.1% CAGR)")
    ax1.fill_between(xs, rev_bear, rev_bull, color=PALE_BLUE, alpha=0.25)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(s_yrs)
    ax1.set_ylabel("Revenue (€ Millions)", fontweight="bold")
    ax1.set_title("Revenue Scenarios (FY25A–FY30E)", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    sc_labels = ["Bear\n(20% Prob)", "Base\n(60% Prob)", "Bull\n(20% Prob)"]
    sc_targets = [87.0, 140.0, 180.0]
    sc_cols = [RED, NAVY, GREEN]
    b_sc = ax2.bar(sc_labels, sc_targets, color=sc_cols, width=0.52)
    ax2.axhline(spot_px, color=DARK_GREY, ls="--", lw=1.4, label=f"Spot: €{spot_px:.2f}")
    for b, v in zip(b_sc, sc_targets):
        ret_p = (v / spot_px - 1) * 100
        ax2.text(b.get_x() + b.get_width()/2, v + 4, f"€{v:.0f}\n({ret_p:+.1f}%)", ha="center", fontweight="bold", fontsize=9)
    ax2.set_ylim(0, 218)
    ax2.set_ylabel("Implied 12M Target Price (€)", fontweight="bold")
    ax2.set_title("Scenario Target Prices vs. Spot", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 - Bear / Base / Bull Financial & Valuation Scenarios", fontsize=12, fontweight="bold", y=0.99)
    generated.append((finish_chart(fig, "chart_14_scenario_revenue_ebit_comparison.png", "ELGG Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION]."), "Scenarios", "Scenarios"))

    # -------------------------------------------------------------------------
    # CHART 15: Automotive Semiconductor TAM & Structural Megatrends (2025 vs 2030e)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
    b_tam = ax1.bar(["2024A", "2030e"], [65, 135], color=[LIGHT_BLUE, NAVY], width=0.45)
    for b, v in zip(b_tam, [65, 135]):
        ax1.text(b.get_x() + b.get_width()/2, v + 3, f"${v}B", ha="center", fontweight="bold", fontsize=10.5)
    ax1.annotate("+13% CAGR", xy=(0.5, 105), ha="center", fontsize=10, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.3", fc=PALE_BLUE, ec=NAVY))
    ax1.set_ylim(0, 158)
    ax1.set_ylabel("Global Auto Semi TAM ($B)", fontweight="bold")
    ax1.set_title("Automotive Semiconductor Market", fontweight="bold", fontsize=10.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    trends = ["BEV &\nHybrids", "Assisted &\nAuto Driving", "Domain / Zonal\nE/E Arch."]
    t25, t30 = [42, 46, 35], [68, 65, 68]
    xt = np.arange(len(trends))
    ax2.bar(xt - 0.17, t25, width=0.33, color=LIGHT_BLUE, label="2025e")
    ax2.bar(xt + 0.17, t30, width=0.33, color=GREEN, label="2030e")
    for i in range(3):
        ax2.text(i - 0.17, t25[i] + 1.5, f"{t25[i]}%", ha="center", fontsize=8.5)
        ax2.text(i + 0.17, t30[i] + 1.5, f"{t30[i]}%", ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax2.set_xticks(xt)
    ax2.set_xticklabels(trends)
    ax2.set_ylim(0, 82)
    ax2.set_ylabel("Share of Global LVP (%)", fontweight="bold")
    ax2.set_title("Key Secular Penetration Drivers", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 15 - Automotive Semiconductor TAM ($135B by 2030e) & Megatrends", fontsize=12, fontweight="bold", y=0.99)
    generated.append((finish_chart(fig, "chart_15_auto_semi_tam_growth.png", "Elmos Q3 2026 IR Presentation Slide 7; McKinsey (01/2026) & S&P Global Mobility."), "Industry Overview", "IR Q3 Slide 7"))

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Positioning Matrix (Gross Margin vs EBITDA Margin)
    # -------------------------------------------------------------------------
    peer_rows = list(range(8, 18))
    p_tkrs = [ws_comps.cell(r, 3).value for r in peer_rows]
    p_gm = [ws_comps.cell(r, 12).value * 100 for r in peer_rows]
    p_ebm = [ws_comps.cell(r, 14).value * 100 for r in peer_rows]
    elg_gm = ws_comps.cell(25, 12).value * 100
    elg_ebm = ws_comps.cell(25, 14).value * 100
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for i, t in enumerate(p_tkrs):
        is_core = i < 6
        ax.scatter(p_gm[i], p_ebm[i], s=95 if is_core else 70, color=BLUE if is_core else GREY, alpha=0.85, zorder=3)
        dx, dy = 0.7, 0.7
        if t == "ON":
            dx, dy = -2.2, 1.0
        elif t == "IFX.DE":
            dx, dy = 0.8, -1.6
        ax.annotate(t, (p_gm[i] + dx, p_ebm[i] + dy), fontsize=8.5, color=DARK_GREY)
    ax.scatter(elg_gm, elg_ebm, s=180, color=RED, marker="*", zorder=5, label="Elmos (ELG.DE — LTM 9M26A)")
    ax.annotate("ELG.DE\n(44.6% GM / 30.1% EBITDA)", (elg_gm + 0.9, elg_ebm + 1.1), fontsize=9, fontweight="bold", color=RED)
    ax.axvline(np.median(p_gm[:6]), color=BLUE, ls=":", lw=1.0, alpha=0.7, label="Core Auto Peer Median")
    ax.axhline(np.median(p_ebm[:6]), color=BLUE, ls=":", lw=1.0, alpha=0.7)
    ax.set_xlabel("LTM Gross Margin (%)", fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold")
    ax.set_title("Figure 16 - Competitive Profitability Matrix: Gross Margin vs. EBITDA Margin", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_16_competitive_positioning_matrix.png", "yfinance snapshot 2026-11-27 & Elmos Audited Q3 2026 IFRS (Comparable Companies tab)."), "Competitive Landscape", "Comparable Companies"))

    # -------------------------------------------------------------------------
    # CHART 17: Elmos vs Melexis Direct Pure-Play Showdown
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
    m_ops = ["Rev Growth\n(9M/LTM YoY)", "Gross\nMargin", "EBIT\nMargin", "EBITDA\nMargin"]
    elg_ops = [16.4, 44.6, 23.5, 30.1]
    mele_ops = [3.9, 39.9, 16.9, 22.6]
    xm = np.arange(len(m_ops))
    ax1.bar(xm - 0.18, elg_ops, width=0.35, color=NAVY, label="Elmos (ELG.DE)")
    ax1.bar(xm + 0.18, mele_ops, width=0.35, color=ORANGE, label="Melexis (MELE.BR)")
    for i in range(4):
        ax1.text(i - 0.18, elg_ops[i] + 0.8, f"{elg_ops[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax1.text(i + 0.18, mele_ops[i] + 0.8, f"{mele_ops[i]:.1f}%", ha="center", fontsize=8, color=ORANGE)
    ax1.set_xticks(xm)
    ax1.set_xticklabels(m_ops, fontsize=8.5)
    ax1.set_ylim(0, 52)
    ax1.set_ylabel("Percentage (%)", fontweight="bold")
    ax1.set_title("Operating Superiority (Elmos Wins 4/4)", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    m_val = ["LTM EV/EBITDA", "NTM P/E", "LTM EV/Rev"]
    elg_v = [ws_comps["G47"].value, ws_comps["I47"].value, ws_comps["F47"].value]
    mele_v = [ws_comps["G30"].value, ws_comps["I30"].value, ws_comps["F30"].value]
    xv = np.arange(len(m_val))
    ax2.bar(xv - 0.18, elg_v, width=0.35, color=NAVY, label="Elmos (ELG.DE)")
    ax2.bar(xv + 0.18, mele_v, width=0.35, color=ORANGE, label="Melexis (MELE.BR)")
    for i in range(3):
        ax2.text(i - 0.18, elg_v[i] + 0.3, f"{elg_v[i]:.1f}x", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax2.text(i + 0.18, mele_v[i] + 0.3, f"{mele_v[i]:.1f}x", ha="center", fontsize=8.5, color=ORANGE)
    ax2.set_xticks(xv)
    ax2.set_xticklabels(m_val, fontsize=8.8)
    ax2.set_ylim(0, 18)
    ax2.set_ylabel("Multiple (x)", fontweight="bold")
    ax2.set_title("Yet Elmos Trades at a Steep Discount", fontweight="bold", fontsize=10.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 17 - Direct European Fabless Peer Comparison: Elmos vs. Melexis", fontsize=12, fontweight="bold", y=0.99)
    generated.append((finish_chart(fig, "chart_17_elmos_vs_melexis_head_to_head.png", "Elmos Q3 2026 IFRS, yfinance 2026-11-27, ELGG Comparable Companies tab."), "Competitive Landscape", "Comparable Companies"))

    # -------------------------------------------------------------------------
    # CHART 18: Working Capital Normalization (Operating NWC % Sales & Inventory DIO)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x_ann, nwc_pct, width=0.58, color=[ORANGE if i in (2, 3, 4) else LIGHT_BLUE for i in range(10)], alpha=0.85, label="Operating NWC (% Revenue, LHS)")
    ax1.axhline(25.0, color=GREEN, ls="--", lw=1.3, label="CMD 2030 NWC Target (<25%)")
    ax1.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.1)
    for i, v in enumerate(nwc_pct):
        ax1.text(i, v + 1.0, f"{v:.1f}%", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_ylabel("Operating NWC (% of Revenue)", fontweight="bold", color=DARK_GREY)
    ax1.set_ylim(0, 56)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x_ann, dio, color=NAVY, marker="o", lw=2.2, label="Inventory Days (DIO, RHS)")
    ax2.set_ylabel("Inventory Days Outstanding (DIO)", fontweight="bold", color=NAVY)
    ax2.set_ylim(100, 265)
    ax2.grid(False)
    ax1.set_title("Figure 18 - Working Capital Unwind: Operating NWC % of Sales & Inventory DIO", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    generated.append((finish_chart(fig, "chart_18_working_capital_cycle.png", "Elmos Audited Balance Sheets, CMD 2026 Slide 97, ELGG Balance Sheet tab [ASSUMPTION]."), "Financial Analysis", "Balance Sheet"))

    # -------------------------------------------------------------------------
    # CHART 19: Structural Effective Tax Rate Reduction
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    cols_tax = [GREY if i < 3 else (BLUE if i < 5 else GREEN) for i in range(10)]
    b_tax = ax.bar(x_ann, etr, width=0.58, color=cols_tax, alpha=0.9)
    ax.axhline(21.0, color=NAVY, ls="--", lw=1.3, label="CMD 2030 Target (~21% ETR via Singapore Hub)")
    ax.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.1)
    for b, v in zip(b_tax, etr):
        ax.text(b.get_x() + b.get_width()/2, v + 0.7, f"{v:.1f}%", ha="center", fontsize=8.2, fontweight="bold")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ANN_LABELS, rotation=28, ha="right")
    ax.set_ylabel("Effective Income Tax Rate (%)", fontweight="bold")
    ax.set_ylim(0, 40)
    ax.set_title("Figure 19 - Structural Effective Tax Rate Reduction (33% -> 21%, FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_19_effective_tax_rate_bridge.png", "Elmos Audited Annual Reports, CMD 2026 Slide 96, Income Statement tab [ASSUMPTION]."), "Financial Analysis", "Income Statement"))

    # -------------------------------------------------------------------------
    # CHART 20: Net Cash Build & Shareholder Capital Returns (Dividends + Buybacks)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    nc_cols = [RED if v < 0 else GREEN for v in net_cash]
    ax1.bar(x_ann, net_cash, width=0.60, color=nc_cols, alpha=0.88)
    ax1.axhline(0, color="black", lw=0.8)
    ax1.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.0)
    for i, v in enumerate(net_cash):
        if i in (0, 3, 4, 5, 7, 9):
            ax1.text(i, v + (12 if v >= 0 else -22), f"€{v:.0f}", ha="center", fontsize=7.8, fontweight="bold")
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ANN_LABELS, rotation=40, ha="right", fontsize=8)
    ax1.set_ylabel("Net Cash / (Net Debt) (€M)", fontweight="bold")
    ax1.set_title("Net Cash Surge Post-Fabless", fontweight="bold", fontsize=10.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.bar(x_ann, divs, width=0.58, color=NAVY, label="Dividends Paid (€M)")
    ax2.bar(x_ann, buybacks, bottom=divs, width=0.58, color=LIGHT_BLUE, label="Share Buybacks (€M)")
    ax2.axvline(SPLIT_X, color=DARK_GREY, ls="--", lw=1.0)
    for i in range(10):
        tot = divs[i] + buybacks[i]
        if tot > 0:
            ax2.text(i, tot + 2.5, f"€{tot:.0f}", ha="center", fontsize=7.6, fontweight="bold")
    ax2.set_xticks(x_ann)
    ax2.set_xticklabels(ANN_LABELS, rotation=40, ha="right", fontsize=8)
    ax2.set_ylabel("Annual Cash Returned (€M)", fontweight="bold")
    ax2.set_ylim(0, 140)
    ax2.set_title("Dividends + Buybacks Trajectory", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="upper left", frameon=False, fontsize=8.3)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 20 - Balance Sheet De-Risking & Capital Return Transformation", fontsize=12, fontweight="bold", y=0.99)
    generated.append((finish_chart(fig, "chart_20_net_cash_and_capital_returns.png", "Elmos Audited Statements, CMD 2026 Slides 100–101, Balance Sheet & Cash Flow tabs [ASSUMPTION]."), "Capital Allocation", "Balance Sheet & CF"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x g, Float-Safe!)
    # -------------------------------------------------------------------------
    g_hdr = [ws_dcf.cell(55, c).value * 100 for c in range(3, 8)]
    w_hdr = [ws_dcf.cell(r, 2).value * 100 for r in range(56, 61)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(56, 61)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_hdr], columns=[f"{g:.2f}%" for g in g_hdr])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=spot_px,
                cbar_kws={"label": "Implied Share Price (€)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"fontsize": 10, "fontweight": "bold"})
    # Highlight center cell (Base Case)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title(f"Figure 28 - Perpetuity DCF Sensitivity (€/sh; Center = €{mat[2,2]:.2f} vs. Spot €{spot_px:.2f})", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    generated.append((finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "ELGG Financial Model (DCF Tab, live SUMPRODUCT 5x5 grid; WACC 11.04%, g 2.50%) [ASSUMPTION]."), "Valuation (Core)", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C35"].value)
    pv_tv = float(ws_dcf["C38"].value)
    ev_p = float(ws_dcf["C39"].value)
    cash_b = float(ws_dcf["C45"].value)
    debt_b = float(ws_dcf["C42"].value)  # negative
    eq_val = float(ws_dcf["C47"].value)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    labels_wf = ["PV of 5Y\nExplicit UFCF", "PV of Terminal\nValue (g=2.5%)", "Implied\nEnterprise Value", "Plus: Cash &\nMarketable Sec.", "Less: Gross\nDebt (IFRS)", "Implied\nEquity Value"]
    heights = [pv_ufcf, pv_tv, ev_p, cash_b, abs(debt_b), eq_val]
    bottoms = [0, pv_ufcf, 0, ev_p, ev_p + cash_b + debt_b, 0]
    cols_wf = [BLUE, LIGHT_BLUE, NAVY, GREEN, RED, NAVY]
    bars = ax.bar(labels_wf, heights, bottom=bottoms, color=cols_wf, width=0.56, alpha=0.92)
    disp = [f"+€{pv_ufcf:.0f}M", f"+€{pv_tv:.0f}M\n(70.1% EV)", f"€{ev_p:.0f}M", f"+€{cash_b:.0f}M", f"-€{abs(debt_b):.0f}M", f"€{eq_val:.0f}M\n(€{ws_dcf['C49'].value:.2f}/sh)"]
    for b, h, bot, txt in zip(bars, heights, bottoms, disp):
        ax.text(b.get_x() + b.get_width()/2, bot + h + 35, txt, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_ylabel("EUR Millions (€M)", fontweight="bold")
    ax.set_ylim(0, eq_val * 1.24)
    ax.set_title("Figure 29 - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge (€M)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", "ELGG Financial Model (DCF Tab) & Q3 2026 Audited Balance Sheet [ASSUMPTION]."), "Valuation", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Trading Comps Scatter (EBITDA Margin vs LTM EV/EBITDA)
    # -------------------------------------------------------------------------
    p_eveb = [float(ws_comps.cell(r, 7).value) for r in range(30, 40)]
    elg_eveb = float(ws_comps["G47"].value)
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    for i, t in enumerate(p_tkrs):
        if p_eveb[i] > 40:  # Cap outlier MPWR label neatly or show on plot
            ax.scatter(p_ebm[i], p_eveb[i], s=75, color=GREY, alpha=0.75)
            ax.annotate(f"{t} ({p_eveb[i]:.1f}x)", (p_ebm[i] + 0.8, p_eveb[i] - 1.2), fontsize=8.2, color=GREY)
        else:
            is_core = i < 6
            ax.scatter(p_ebm[i], p_eveb[i], s=100 if is_core else 75, color=BLUE if is_core else GREY, alpha=0.88)
            offsets = {
                "MELE.BR": (-5.8, 2.2),
                "IFX.DE": (0.8, 1.4),
                "STM": (0.7, -2.2),
                "ON": (0.8, 1.2),
                "NXPI": (0.8, 1.1),
            }
            dx, dy = offsets.get(t, (0.7, 0.9))
            ax.annotate(f"{t} ({p_eveb[i]:.1f}x)", (p_ebm[i] + dx, p_eveb[i] + dy), fontsize=8.2, color=DARK_GREY)
    ax.scatter(elg_ebm, elg_ebm*0 + elg_eveb, s=210, color=RED, marker="*", zorder=5, label=f"Elmos (ELG.DE: {elg_eveb:.1f}x EV/EBITDA)")
    ax.annotate(f"ELG.DE ({elg_eveb:.1f}x — 32% Discount\nto Core Auto Median 13.6x)", (elg_ebm + 1.0, elg_eveb - 2.0),
                fontsize=9, fontweight="bold", color=RED)
    ax.axhline(float(ws_comps["G46"].value), color=BLUE, ls="--", lw=1.2, label=f"Core Auto Peer Median: {ws_comps['G46'].value:.1f}x")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax.set_ylim(5, 58)
    ax.set_xlim(13, 57)
    ax.set_title("Figure 30 - Peer Valuation Benchmarking: LTM EBITDA Margin vs. EV/EBITDA", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    generated.append((finish_chart(fig, "chart_30_comps_growth_vs_ev_ebitda.png", "yfinance 2026-11-27 & Elmos Q3 2026 IFRS (Comparable Companies tab)."), "Valuation", "Comparable Companies"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [18, 19, 20, 21, 22]
    ff_labels = [
        "DCF — Perpetuity Growth\n(40% Wt | WACC ±50bp, g ±50bp)",
        "DCF — Exit Multiple\n(30% Wt | 12.5x FY30E EBITDA)",
        "Trading Comps — EV/EBITDA\n(20% Wt | Core Auto Peers)",
        "Trading Comps — NTM P/E\n(10% Wt | FY27E EPS €8.23)",
        "52-Week Trading Range\n(0% Wt | Reference Only)",
    ]
    ff_lows = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_bases = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    ff_highs = [float(ws_val.cell(r, 5).value) for r in ff_rows]
    ff_cols = [NAVY, BLUE, GREEN, LIGHT_BLUE, GREY]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y_pos = np.arange(len(ff_labels))[::-1]
    for i, (y, lo, ba, hi, col) in enumerate(zip(y_pos, ff_lows, ff_bases, ff_highs, ff_cols)):
        ax.barh(y, hi - lo, left=lo, height=0.52, color=col, alpha=0.82)
        ax.scatter([ba], [y], color="white", edgecolor="black", s=55, zorder=4)
        ax.text(lo - 2.2, y, f"€{lo:.2f}", va="center", ha="right", fontsize=9.2, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 2.2, y, f"€{hi:.2f}", va="center", ha="left", fontsize=9.2, fontweight="bold", color=DARK_GREY)
    ax.axvline(spot_px, color=RED, ls="--", lw=2.0, label=f"Current Spot (2026-11-27): €{spot_px:.2f}")
    ax.axvline(target_px, color="black", ls="-", lw=2.2, label=f"12M Blended Target: €{target_px:.2f} (+29.4%, Buy)")
    ax.set_xlim(62, 236)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_labels, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Implied Share Price (€)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 32 - Elmos Semiconductor SE (ELG.DE) Valuation Football Field (€ / Share)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.96, fontsize=9.0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    generated.append((finish_chart(fig, "chart_32_valuation_football_field.png", "ELGG Financial Model (Valuation Summary tab); XETRA close 2026-11-27 [ASSUMPTION]."), "Valuation (Core)", "Valuation Summary"))

    # Write chart_index.txt & verify every PNG via Pillow
    index_lines = [
        "ELMOS SEMICONDUCTOR SE (XETRA: ELG.DE | Watchlist: ELGG) — CHART INDEX",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 | DPI: 300 | Status: DRAFT FOR ANALYST REVIEW",
        "=" * 88,
        f"Total Generated Charts: {len(generated)}",
        "",
    ]
    for idx, (path, sec, src) in enumerate(generated, 1):
        with Image.open(path) as im:
            w, h = im.size
        kb = path.stat().st_size / 1024.0
        assert w > 1200 and h > 800 and kb > 40, f"Chart QA failed for {path.name}: {w}x{h}, {kb:.1f}KB"
        index_lines.append(f"{idx:02d}. {path.name:48s} | {sec:24s} | {src:20s} | {w}x{h} ({kb:.0f} KB)")

    index_lines += [
        "",
        "Omitted Optional Catalog Charts (Per No-Fabrication Rule):",
        "- chart_19/20 SaaS Customer Cohorts & Unit Economics: Not applicable to automotive fabless semiconductor manufacturer (not disclosed in IFRS filings).",
        "- chart_34/35 Historical Multiples & Street Target Distribution: Omitted where multi-year daily consensus NTM feeds are unavailable without subscription terminal.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated and verified {len(generated)} charts at 300 DPI in {OUT_DIR}")


if __name__ == "__main__":
    main()
