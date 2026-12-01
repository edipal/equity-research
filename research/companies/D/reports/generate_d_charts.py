#!/usr/bin/env python3
"""Generate 23 institutional 300 DPI PNG charts + chart_index.txt for Dominion Energy (NYSE: D).

All financial & valuation data read directly from recalculated D_Financial_Model_2026-11-30.xlsx (data_only=True),
verified yfinance CSVs, and SEC filings.
"""

from __future__ import annotations

import json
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/D/data"
MODEL_PATH = REPO_ROOT / "research/companies/D/models/D_Financial_Model_2026-11-30.xlsx"
OUT_DIR = REPO_ROOT / "research/companies/D/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
GREEN = "#548235"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK = "#262626"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def style_ax(ax, title: str, ylabel: str = "", xlabel: str = "") -> None:
    ax.set_title(title, fontsize=12.5, fontweight="bold", color=NAVY, pad=12, loc="left")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=10, fontweight="bold", color=DARK)
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=10, fontweight="bold", color=DARK)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=9.2, colors=DARK)


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_ddm = wb["DDM"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    ws_scen = wb["Scenarios"]

    summary = json.loads((DATA_DIR / "model_summary.json").read_text())
    peers_raw = json.loads((DATA_DIR / "peer_market_data.json").read_text())

    periods = [ws_is.cell(5, c).value for c in range(2, 11)]
    # Annual-only indices (exclude LTM Q3 2026 index=3 for clean annual time series charts, or keep LTM where appropriate)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10]  # FY23A..FY25A, FY26E..FY30E
    ann_labels = [ws_is.cell(5, c).value for c in ann_cols]

    index_entries: list[tuple[str, str, str, str]] = []

    def reg(fname: str, fig_num: str, section: str, title: str, src: str):
        index_entries.append((fname, f"Figure {fig_num}: {title}", section, src))

    # -------------------------------------------------------------------------
    # 1. chart_01_stock_price_performance.png (24M vs XLU & S&P 500)
    # -------------------------------------------------------------------------
    df_d = pd.read_csv(DATA_DIR / "D_5y_history.csv", parse_dates=["Date"])
    df_xlu = pd.read_csv(DATA_DIR / "XLU_5y_history.csv", parse_dates=["Date"])
    df_sp = pd.read_csv(DATA_DIR / "GSPC_5y_history.csv", parse_dates=["Date"])
    for df in (df_d, df_xlu, df_sp):
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_localize(None)
    cutoff = pd.Timestamp("2024-11-27")
    end_dt = pd.Timestamp("2026-11-28")
    df_d2 = df_d[(df_d["Date"] >= cutoff) & (df_d["Date"] <= end_dt)].copy()
    df_xlu2 = df_xlu[(df_xlu["Date"] >= cutoff) & (df_xlu["Date"] <= end_dt)].copy()
    df_sp2 = df_sp[(df_sp["Date"] >= cutoff) & (df_sp["Date"] <= end_dt)].copy()

    m = df_d2[["Date", "Close"]].rename(columns={"Close": "D"}).merge(
        df_xlu2[["Date", "Close"]].rename(columns={"Close": "XLU"}), on="Date", how="inner"
    ).merge(
        df_sp2[["Date", "Close"]].rename(columns={"Close": "SP500"}), on="Date", how="inner"
    )
    m["D_idx"] = m["D"] / m["D"].iloc[0] * 100
    m["XLU_idx"] = m["XLU"] / m["XLU"].iloc[0] * 100
    m["SP_idx"] = m["SP500"] / m["SP500"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(m["Date"], m["D"], color=NAVY, linewidth=2.2, label=f"Dominion Energy (D): ${m['D'].iloc[-1]:.2f}")
    ax1.axhline(72.00, color=GREEN, linestyle="--", linewidth=1.3, label="12M Price Target: $72.00 (+6.0%)")
    ax1.axhline(69.54, color=AMBER, linestyle=":", linewidth=1.4, label="Pending NEE Merger Value: $69.54")
    # Annotate key catalysts
    ev_dates = [
        ("2025-11-25", "VA SCC 9.80% ROE\n& Rate Hike", (0, -28)),
        ("2026-05-18", "NextEra Merger\nAnnounced", (-25, 18)),
        ("2026-11-23", "DOJ Clears\nMerger", (-48, -28)),
    ]
    for ds, lbl, offs in ev_dates:
        sub = m[m["Date"] >= pd.Timestamp(ds)]
        if not sub.empty:
            pt_d, pt_y = sub["Date"].iloc[0], sub["D"].iloc[0]
            ax1.scatter([pt_d], [pt_y], color=RED, s=28, zorder=5)
            ax1.annotate(lbl, xy=(pt_d, pt_y), xytext=offs, textcoords="offset points",
                         fontsize=7.8, fontweight="bold", color=DARK,
                         arrowprops=dict(arrowstyle="->", color=GREY, lw=0.8),
                         bbox=dict(boxstyle="round,pad=0.25", fc="#FFF9E6", ec="#D9B38C", lw=0.7))
    style_ax(ax1, "Figure 1 — Dominion Energy (NYSE: D) 24-Month Share Price vs. Target & Pending Merger Value", "Share Price ($)")
    ax1.legend(loc="upper left", fontsize=8.4, frameon=True, facecolor="white", framealpha=0.9)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2.plot(m["Date"], m["D_idx"] - 100, color=NAVY, lw=1.6, label=f"D ({m['D_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(m["Date"], m["XLU_idx"] - 100, color=BLUE, lw=1.3, linestyle="--", label=f"XLU ({m['XLU_idx'].iloc[-1]-100:+.1f}%)")
    ax2.plot(m["Date"], m["SP_idx"] - 100, color=GREY, lw=1.1, linestyle=":", label=f"S&P 500 ({m['SP_idx'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(0, color="#BFBFBF", lw=0.8)
    ax2.set_ylabel("24M Rel. %", fontsize=9, fontweight="bold")
    ax2.legend(loc="upper left", ncol=3, fontsize=8.0, frameon=False)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    save_fig(fig, "chart_01_stock_price_performance.png", "yfinance daily market closes through 2026-11-27; SEC Form 8-K filings.")
    reg("chart_01_stock_price_performance.png", "1", "Page 1 / Executive Summary", "24-Month Share Price Performance vs. XLU & S&P 500", "yfinance (2026-11-27)")

    # -------------------------------------------------------------------------
    # 2. chart_02_revenue_and_growth.png
    # -------------------------------------------------------------------------
    revs = [ws_is.cell(6, c).value / 1000.0 for c in ann_cols]
    rev_g = [None if c == 2 else (ws_is.cell(7, c).value * 100.0) for c in ann_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(ann_labels))
    bar_colors = [NAVY if "A" in lb else BLUE for lb in ann_labels]
    bars = ax1.bar(x, revs, width=0.58, color=bar_colors, alpha=0.92, label="Operating Revenue ($B)")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.45, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
    ax1.axvline(2.5, color=GREY, linestyle="--", lw=1.1)
    ax1.text(2.6, max(revs) * 1.07, "Projected (FY26E-FY30E) [ASSUMPTION] ->", fontsize=8.5, color=GREY, style="italic")
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    style_ax(ax1, "Figure 2 — Consolidated Operating Revenue ($B) & YoY Growth (FY2023A–FY2030E)", "Revenue ($ Billions)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))

    ax2 = ax1.twinx()
    gx = [i for i, g in enumerate(rev_g) if g is not None]
    gy = [g for g in rev_g if g is not None]
    ax2.plot(gx, gy, color=AMBER, marker="o", lw=2.0, markersize=6, label="YoY Growth (%)")
    for xi, yi in zip(gx, gy):
        ax2.text(xi, yi + 1.1, f"{yi:+.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.set_ylim(-5, max(gy) + 9)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Dominion Energy FY2025 10-K, Q3 2026 10-Q, and Model Projections [ASSUMPTION].")
    reg("chart_02_revenue_and_growth.png", "2", "Financial Performance", "Consolidated Operating Revenue & YoY Growth", "Model / 10-K")

    # -------------------------------------------------------------------------
    # 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY!)
    # -------------------------------------------------------------------------
    dev_r = [ws_rev.cell(6, c).value / 1000.0 for c in ann_cols]
    desc_r = [ws_rev.cell(7, c).value / 1000.0 for c in ann_cols]
    ce_r = [ws_rev.cell(8, c).value / 1000.0 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(x, dev_r, desc_r, ce_r,
                 labels=["Dominion Energy Virginia (DEV)", "Dominion Energy South Carolina (DESC)", "Contracted Energy (Millstone & Solar/RNG)"],
                 colors=[NAVY, LTBLUE, GREEN], alpha=0.88)
    ax.axvline(2.5, color=DARK, linestyle="--", lw=1.1)
    ax.text(2.6, 24.5, "Projected [ASSUMPTION] ->", fontsize=8.8, color=DARK, style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 3 — Operating Revenue by Continuing GAAP Segment (FY2023A–FY2030E)", "Segment External Revenue ($ Billions)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2025 10-K Note 26, Q3 2026 10-Q Note 20, and Model (excl. minor Corp/Eliminations).")
    reg("chart_03_revenue_by_product_stacked_area.png", "3", "Financial Performance (Core)", "Revenue by Continuing GAAP Segment (Stacked Area)", "Model / 10-K Note 26")

    # -------------------------------------------------------------------------
    # 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY!)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    w = 0.58
    ax.bar(x, dev_r, w, label="Virginia & NE North Carolina (DEV)", color=NAVY)
    ax.bar(x, desc_r, w, bottom=dev_r, label="South Carolina (DESC)", color=LTBLUE)
    b2 = np.array(dev_r) + np.array(desc_r)
    ax.bar(x, ce_r, w, bottom=b2, label="Connecticut / New England & Other U.S. (Contracted)", color=GREEN)
    totals = b2 + np.array(ce_r)
    for xi, tot, dv in zip(x, totals, dev_r):
        ax.text(xi, tot + 0.35, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=DARK)
        ax.text(xi, dv / 2, f"{dv/tot*100:.0f}%", ha="center", va="center", fontsize=8.2, fontweight="bold", color="white")
    ax.axvline(2.5, color=GREY, linestyle="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels)
    ax.set_ylim(0, max(totals) * 1.15)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 4 — Operating Revenue by U.S. Utility Jurisdiction (100% Domestic, FY2023A–FY2030E)", "Operating Revenue ($ Billions)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2025 10-K Note 26 & Model Projections [ASSUMPTION] (100% U.S. regulated/contracted footprint).")
    reg("chart_04_revenue_by_geography_stacked_bar.png", "4", "Financial Performance (Core)", "Revenue by U.S. Utility Jurisdiction (Stacked Bar)", "Model / 10-K")

    # -------------------------------------------------------------------------
    # 5. chart_05_customer_class_highload_mix.png
    # -------------------------------------------------------------------------
    hl_rev = [ws_rev.cell(23, c).value / 1000.0 for c in ann_cols]
    hl_pct = [ws_rev.cell(33, c).value * 100.0 for c in ann_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    bars = ax1.bar(x, hl_rev, width=0.56, color=[NAVY if i < 3 else AMBER for i in range(len(x))], alpha=0.9)
    for b, v in zip(bars, hl_rev):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.14, f"${v:.2f}B", ha="center", fontsize=8.4, fontweight="bold")
    ax1.axvline(2.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    ax1.set_ylim(0, max(hl_rev) * 1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    style_ax(ax1, "Figure 5 — Virginia High-Load (Data Center >=25 MW) Revenue & Share of Total Revenue", "High-Load Revenue ($ Billions)")
    ax2 = ax1.twinx()
    ax2.plot(x, hl_pct, color=RED, marker="s", lw=2.0, markersize=5.5, label="% of Consolidated Revenue")
    for xi, p in zip(x, hl_pct):
        ax2.text(xi, p + 0.8, f"{p:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=RED)
    ax2.set_ylabel("% of Consolidated Revenue", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(0, max(hl_pct) * 1.25)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    save_fig(fig, "chart_05_customer_class_highload_mix.png", "FY2025 10-K Note 4, Q3 2026 10-Q Note 3 (+64.8% YoY in 9M 2026), and Model [ASSUMPTION].")
    reg("chart_05_customer_class_highload_mix.png", "5", "Company 101 / Demand", "Virginia High-Load Data Center Revenue Explosion", "10-K Note 4 / 10-Q Note 3")

    # -------------------------------------------------------------------------
    # 6. chart_06_data_center_pipeline_gw.png
    # -------------------------------------------------------------------------
    stages = ["Dec 2024\nPipeline", "Dec 2025\nPipeline", "Q1 2026\nPipeline", "Q3 2026\nPipeline (54.9 GW)"]
    esa = [8.8, 9.8, 10.4, 12.2]
    cloa = [7.5, 8.8, 9.2, 9.8]
    eloa = [23.7, 30.0, 30.8, 32.9]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    xs = np.arange(len(stages))
    ax.bar(xs, esa, 0.52, label="Electric Service Agreements (ESA — Binding Revenue Commitments)", color=NAVY)
    ax.bar(xs, cloa, 0.52, bottom=esa, label="Construction Letters of Authorization (CLOA)", color=BLUE)
    ax.bar(xs, eloa, 0.52, bottom=np.array(esa)+np.array(cloa), label="Engineering Letters of Authorization (ELOA)", color=PALE)
    for i in range(len(stages)):
        tot = esa[i] + cloa[i] + eloa[i]
        ax.text(i, tot + 1.0, f"{tot:.1f} GW", ha="center", fontsize=9.5, fontweight="bold", color=NAVY)
        ax.text(i, esa[i]/2, f"{esa[i]:.1f}", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
        ax.text(i, esa[i]+cloa[i]/2, f"{cloa[i]:.1f}", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white")
        ax.text(i, esa[i]+cloa[i]+eloa[i]/2, f"{eloa[i]:.1f}", ha="center", va="center", fontsize=8.5, fontweight="bold", color=DARK)
    ax.set_xticks(xs)
    ax.set_xticklabels(stages, fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 65)
    style_ax(ax, "Figure 6 — Dominion Energy Virginia Contracted Data Center Pipeline Progression (GW)", "Contracted Capacity (Gigawatts)")
    ax.legend(loc="upper left", fontsize=8.4, frameon=True, facecolor="white")
    save_fig(fig, "chart_06_data_center_pipeline_gw.png", "Dominion Energy Q3 2026 & Q1 2026 Investor Presentations (Oct 30, 2026: 54.9 GW total = 12.2 ESA + 9.8 CLOA + 32.8 ELOA).")
    reg("chart_06_data_center_pipeline_gw.png", "6", "Company 101 / Data Centers", "Northern Virginia Contracted Data Center Pipeline (54.9 GW)", "Q3 2026 IR Presentation")

    # -------------------------------------------------------------------------
    # 7. chart_07_five_year_capex_plan.png
    # -------------------------------------------------------------------------
    yrs5 = ["2026E", "2027E", "2028E", "2029E", "2030E"]
    dev_c = [9.6, 9.2, 10.6, 13.7, 12.7]
    desc_c = [1.5, 1.6, 1.7, 1.5, 1.4]
    ce_c = [0.4, 0.4, 0.3, 0.3, 0.3]
    corp_c = [0.1, 0.1, 0.1, 0.1, 0.1]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x5 = np.arange(5)
    ax.bar(x5, dev_c, 0.55, label="Dominion Energy Virginia ($55.8B / 85%)", color=NAVY)
    ax.bar(x5, desc_c, 0.55, bottom=dev_c, label="Dominion Energy South Carolina ($7.6B / 12%)", color=LTBLUE)
    b_ce = np.array(dev_c) + np.array(desc_c)
    ax.bar(x5, ce_c, 0.55, bottom=b_ce, label="Contracted Energy ($1.7B / 3%)", color=GREEN)
    ax.bar(x5, corp_c, 0.55, bottom=b_ce + np.array(ce_c), label="Corporate & Other ($0.6B / 1%)", color=GREY)
    tots5 = [11.5, 11.3, 12.6, 15.6, 14.6]
    for xi, t in zip(x5, tots5):
        ax.text(xi, t + 0.3, f"${t:.1f}B", ha="center", fontsize=9.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x5)
    ax.set_xticklabels(yrs5, fontweight="bold")
    ax.set_ylim(0, 18.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 7 — $65.7 Billion Consolidated 5-Year Gross Capital Plan (2026–2030)", "Annual Capital Expenditures ($ Billions)")
    ax.legend(loc="upper left", fontsize=8.4, frameon=True, facecolor="white")
    save_fig(fig, "chart_07_five_year_capex_plan.png", "Dominion Energy FY2025 Form 10-K (Item 7, Liquidity & Capital Resources, filed 2026-02-23).")
    reg("chart_07_five_year_capex_plan.png", "7", "Market Opportunity / CapEx", "$65.7B 5-Year Capital Expenditure Plan (2026–2030)", "FY2025 10-K Item 7")

    # -------------------------------------------------------------------------
    # 8. chart_08_cvow_progress_and_cost_bands.png
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5), gridspec_kw={"width_ratios": [1.3, 1]})
    bands = ["100% Customer\nRecovery Cap", "50/50 Cost\nSharing Cap", "Q3 2026 Budget\n($11.65B)", "0% Customer\nRecovery Band", "VA Prudency\nLCOE Equiv."]
    # Left panel: CVOW Cost Sharing Waterfall/Bands
    ax1.barh(["0% Customer\n($11.3B–$13.7B)", "50/50 Split\n($10.3B–$11.3B)", "100% Customer\n($0–$10.3B)"],
             [2.4, 1.0, 10.3], left=[11.3, 10.3, 0.0], color=[RED, AMBER, GREEN], alpha=0.82, height=0.52)
    ax1.axvline(11.65, color=NAVY, lw=2.2, linestyle="--", label="Q3 2026 Budget: $11.65B")
    ax1.axvline(10.10, color=BLUE, lw=1.8, linestyle=":", label="Spent Through Q3 2026: $10.1B")
    ax1.set_xlim(0, 14.5)
    ax1.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "CVOW ($11.65B) VA SCC Cost-Sharing Bands", "", "Total Project Cost ($B, ex-financing)")
    ax1.legend(loc="lower right", fontsize=8.0, frameon=True, facecolor="white")

    # Right panel: Remaining $1.5B Funding Split & Physical Progress
    cats = ["Spent Thru\nSep 30, 2026", "Remaining:\nDominion (52%)", "Remaining:\nStonepeak (48%)"]
    vals_cv = [10.1, 0.8, 0.75]
    bars_cv = ax2.bar(cats, vals_cv, color=[NAVY, BLUE, LTBLUE], width=0.55)
    for b, v in zip(bars_cv, vals_cv):
        ax2.text(b.get_x()+b.get_width()/2, v + 0.25, f"${v:.2f}B", ha="center", fontsize=8.8, fontweight="bold")
    ax2.set_ylim(0, 12.0)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax2, "CVOW 85% Complete: Spend vs. Remaining", "$ Billions")
    ax2.text(0.5, 9.8, "44/176 Turbines Installed\nLCOE: $62/MWh (Cap $149)\nCOD: Year-End 2027",
             ha="center", fontsize=8.2, fontweight="bold", color=NAVY,
             bbox=dict(boxstyle="round,pad=0.35", fc="#EDF2F8", ec=NAVY, lw=0.8))
    fig.suptitle("Figure 8 — Coastal Virginia Offshore Wind (CVOW, 2.6 GW): Cost-Sharing & De-Risking", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_08_cvow_progress_and_cost_bands.png", "Dominion Energy Q3 2026 Form 10-Q (MD&A p. 75), FY2025 10-K, and Q3 2026 Investor Presentation.")
    reg("chart_08_cvow_progress_and_cost_bands.png", "8", "Company 101 / Projects", "CVOW (2.6 GW) Cost-Sharing Bands & Q3 2026 Progress", "Q3 2026 10-Q & IR")

    # -------------------------------------------------------------------------
    # 9. chart_09_rate_base_net_ppe_trajectory.png
    # -------------------------------------------------------------------------
    nppe = [ws_bs.cell(17, c).value / 1000.0 for c in ann_cols]
    da_yr = [ws_is.cell(13, c).value / 1000.0 for c in ann_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    bars = ax1.bar(x, nppe, width=0.58, color=[NAVY if i < 3 else BLUE for i in range(len(x))], alpha=0.9, label="Net PP&E / Rate Base Proxy ($B)")
    for b, v in zip(bars, nppe):
        ax1.text(b.get_x()+b.get_width()/2, v + 1.8, f"${v:.1f}B", ha="center", fontsize=8.4, fontweight="bold")
    ax1.axvline(2.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    ax1.set_ylim(0, max(nppe) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Figure 9 — Net Property, Plant & Equipment (Rate-Base Proxy: 9.9% CAGR FY25A–FY30E)", "Net PP&E ($ Billions)")
    ax2 = ax1.twinx()
    ax2.plot(x, da_yr, color=AMBER, marker="o", lw=2.0, label="Annual D&A ($B)")
    ax2.set_ylabel("Annual D&A ($ Billions)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.set_ylim(0, max(da_yr) * 1.45)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    save_fig(fig, "chart_09_rate_base_net_ppe_trajectory.png", "Dominion Energy FY2024/FY2025 10-K Balance Sheets and Model Projections [ASSUMPTION].")
    reg("chart_09_rate_base_net_ppe_trajectory.png", "9", "Financial Analysis", "Net Utility Plant (Rate-Base Proxy) & D&A Trajectory", "Model / Balance Sheet")

    # -------------------------------------------------------------------------
    # 10. chart_10_ebit_and_ebitda_margins.png
    # -------------------------------------------------------------------------
    ebit = [ws_is.cell(16, c).value / 1000.0 for c in ann_cols]
    ebitda = [ws_is.cell(19, c).value / 1000.0 for c in ann_cols]
    ebitda_m = [ws_is.cell(20, c).value * 100.0 for c in ann_cols]
    ebit_m = [ws_is.cell(17, c).value * 100.0 for c in ann_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    w = 0.36
    ax1.bar(x - w/2, ebitda, w, label="GAAP EBITDA ($B)", color=NAVY)
    ax1.bar(x + w/2, ebit, w, label="GAAP Operating Income / EBIT ($B)", color=LTBLUE)
    ax1.axvline(2.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    ax1.set_ylim(0, max(ebitda) * 1.25)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Figure 10 — GAAP Operating Income (EBIT), EBITDA & Margin Trajectory (FY2023A–FY2030E)", "USD Billions")
    ax2 = ax1.twinx()
    ax2.plot(x, ebitda_m, color=AMBER, marker="o", lw=2.0, label="EBITDA Margin (%)")
    ax2.plot(x, ebit_m, color=GREEN, marker="s", lw=1.8, linestyle="--", label="EBIT Margin (%)")
    ax2.set_ylabel("Margin (%)", fontsize=10, fontweight="bold")
    ax2.set_ylim(15, 60)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=8.2, frameon=True, facecolor="white")
    save_fig(fig, "chart_10_ebit_and_ebitda_margins.png", "FY2025 10-K, Q3 2026 10-Q, and Model Projections (SBC strictly expensed; FY26E reflects $873M RNG impairment).")
    reg("chart_10_ebit_and_ebitda_margins.png", "10", "Financial Analysis", "GAAP EBIT, EBITDA & Margin Expansion Trajectory", "Model / Income Statement")

    # -------------------------------------------------------------------------
    # 11. chart_11_eps_and_dividend_payout.png
    # -------------------------------------------------------------------------
    gaap_eps = [ws_is.cell(35, c).value for c in ann_cols]
    op_eps = [ws_is.cell(36, c).value for c in ann_cols]
    dps = [ws_is.cell(37, c).value for c in ann_cols]
    payout = [ws_is.cell(38, c).value * 100.0 for c in ann_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    w = 0.27
    ax1.bar(x - w, op_eps, w, label="Operating EPS (Non-GAAP / Converged)", color=NAVY)
    ax1.bar(x, gaap_eps, w, label="GAAP Diluted EPS", color=LTBLUE)
    ax1.bar(x + w, dps, w, label="Common DPS ($/sh)", color=GREEN)
    for xi, oe in zip(x, op_eps):
        ax1.text(xi - w, oe + 0.08, f"${oe:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    ax1.set_ylim(0, 5.6)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    style_ax(ax1, "Figure 11 — Operating EPS, GAAP EPS, Common DPS & Payout Normalization (FY2023A–FY2030E)", "Per Share ($)")
    ax2 = ax1.twinx()
    ax2.plot(x, payout, color=RED, marker="o", lw=2.0, label="Payout Ratio (% Op. EPS)")
    ax2.axhline(67.5, color=RED, linestyle=":", lw=1.1, label="Target Payout Band (~65–70%)")
    ax2.set_ylabel("Payout Ratio (%)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(45, 150)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", ncol=2, fontsize=7.8, frameon=True, facecolor="white")
    save_fig(fig, "chart_11_eps_and_dividend_payout.png", "FY2025 10-K, Q4 2025/Q3 2026 Form 8-K EX-99.1, and Model Projections [ASSUMPTION].")
    reg("chart_11_eps_and_dividend_payout.png", "11", "Financial Analysis", "Operating EPS, GAAP EPS, Common DPS & Payout Normalization", "Model / Income Statement")

    # -------------------------------------------------------------------------
    # 12. chart_12_cash_flow_and_capex_bridge.png
    # -------------------------------------------------------------------------
    cfo = [ws_cf.cell(12, c).value / 1000.0 for c in ann_cols]
    capex = [abs(ws_cf.cell(13, c).value) / 1000.0 for c in ann_cols]
    fcf = [ws_cf.cell(16, c).value / 1000.0 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    w = 0.28
    ax.bar(x - w, cfo, w, label="Operating Cash Flow (CFO)", color=GREEN)
    ax.bar(x, [-c for c in capex], w, label="Gross Capital Expenditures", color=NAVY)
    ax.bar(x + w, fcf, w, label="Levered Free Cash Flow (CFO - CapEx)", color=RED, alpha=0.85)
    ax.axhline(0, color=DARK, lw=0.9)
    ax.axvline(2.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_labels)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 12 — Operating Cash Flow, Peak Capital Expenditures & Levered FCF (FY2023A–FY2030E)", "USD Billions")
    ax.legend(loc="lower left", ncol=3, fontsize=8.3, frameon=True, facecolor="white")
    save_fig(fig, "chart_12_cash_flow_and_capex_bridge.png", "FY2025 10-K Cash Flows and Model Projections [ASSUMPTION].")
    reg("chart_12_cash_flow_and_capex_bridge.png", "12", "Financial Analysis", "CFO, Capital Expenditures & Free Cash Flow Profile", "Model / Cash Flow Statement")

    # -------------------------------------------------------------------------
    # 13. chart_13_credit_metrics_and_debt_profile.png
    # -------------------------------------------------------------------------
    gdebt = [ws_bs.cell(27, c).value / 1000.0 for c in ann_cols]
    jsn = [ws_bs.cell(26, c).value / 1000.0 for c in ann_cols]
    ffo_d = [ws_cf.cell(32, c).value * 100.0 for c in ann_cols]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(x, np.array(gdebt) - np.array(jsn), 0.55, label="Senior & Short-Term Debt ($B)", color=NAVY)
    ax1.bar(x, jsn, 0.55, bottom=np.array(gdebt) - np.array(jsn), label="Junior Subordinated Hybrids (50% Eq. Credit)", color=LTBLUE)
    for xi, gd in zip(x, gdebt):
        ax1.text(xi, gd + 1.4, f"${gd:.1f}B", ha="center", fontsize=8.3, fontweight="bold")
    ax1.axvline(2.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_labels)
    ax1.set_ylim(0, max(gdebt) * 1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Figure 13 — Gross Debt Stack, Hybrid Notes & FFO / Adjusted Debt Credit Metric", "Gross Debt ($ Billions)")
    ax2 = ax1.twinx()
    ax2.plot(x, ffo_d, color=AMBER, marker="o", lw=2.2, label="FFO / Adjusted Debt (%)")
    ax2.axhline(14.0, color=RED, linestyle=":", lw=1.3, label="~14–15% Baa2/BBB+ Rating Zone")
    ax2.set_ylabel("FFO / Adjusted Debt (%)", fontsize=10, fontweight="bold", color=AMBER)
    ax2.set_ylim(8, 20)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, fontsize=8.0, frameon=True, facecolor="white")
    save_fig(fig, "chart_13_credit_metrics_and_debt_profile.png", "FY2025 10-K, Q3 2026 10-Q, and Model Projections (50% hybrid equity credit per Moody's/S&P).")
    reg("chart_13_credit_metrics_and_debt_profile.png", "13", "Financial Analysis / Credit", "Debt Structure & FFO / Adjusted Debt Credit Profile", "Model / Balance Sheet & CF")

    # -------------------------------------------------------------------------
    # 14. chart_14_debt_maturity_schedule.png (EXACT FY2025 10-K Footnote!)
    # -------------------------------------------------------------------------
    mat_yrs = ["2026", "2027", "2028", "2029", "2030", "Thereafter\n(2031+)"]
    mat_amt = [2.291, 1.963, 2.477, 0.698, 2.508, 36.395]
    mat_wac = [2.80, 3.86, 4.31, 3.44, 4.02, 5.09]
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    xm = np.arange(len(mat_yrs))
    bars = ax1.bar(xm, mat_amt, 0.52, color=[BLUE]*5 + [NAVY], alpha=0.9, label="Scheduled Principal ($B)")
    for b, v in zip(bars, mat_amt):
        ax1.text(b.get_x()+b.get_width()/2, v + 0.6, f"${v:.2f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(xm)
    ax1.set_xticklabels(mat_yrs, fontweight="bold")
    ax1.set_ylim(0, 42)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax1, "Figure 14 — Long-Term Debt Maturity Schedule ($46.3B Principal) & Refinancing Coupon Cliff", "Scheduled Maturities ($ Billions)")
    ax2 = ax1.twinx()
    ax2.plot(xm, mat_wac, color=RED, marker="D", lw=2.0, label="Maturing Weighted-Avg Coupon (%)")
    ax2.axhline(5.55, color=AMBER, linestyle="--", lw=1.4, label="Marginal New-Issue Yield (~5.55%)")
    ax2.set_ylabel("Coupon / Yield (%)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(1.5, 6.8)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
    save_fig(fig, "chart_14_debt_maturity_schedule.png", "Dominion Energy FY2025 Form 10-K Debt Footnote (as of Dec 31, 2025) & Nov 16, 2026 Form 8-K.")
    reg("chart_14_debt_maturity_schedule.png", "14", "Financial Analysis / Credit", "Long-Term Debt Maturity Schedule & Coupon Cliff", "FY2025 10-K Debt Footnote")

    # -------------------------------------------------------------------------
    # 15. chart_15_scenario_eps_and_revenue.png
    # -------------------------------------------------------------------------
    cases = summary["cases"]
    c_lbls = ["Bear Case\n(Case 1)", "Base Case\n(Case 2)", "Bull Case\n(Case 3)"]
    rev30 = [cases["1"]["rev_30"]/1000.0, cases["2"]["rev_30"]/1000.0, cases["3"]["rev_30"]/1000.0]
    eps30 = [cases["1"]["opeps_30"], cases["2"]["opeps_30"], cases["3"]["opeps_30"]]
    px_bl = [summary["football_field"]["blended"][0], summary["football_field"]["blended"][1], summary["football_field"]["blended"][2]]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    b1 = ax1.bar(c_lbls, eps30, color=[RED, NAVY, GREEN], width=0.52, alpha=0.88)
    for b, v in zip(b1, eps30):
        ax1.text(b.get_x()+b.get_width()/2, v + 0.12, f"${v:.2f}", ha="center", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 6.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    style_ax(ax1, "FY2030E Operating EPS ($/sh)", "EPS ($)")

    b2 = ax2.bar(c_lbls, px_bl, color=[RED, NAVY, GREEN], width=0.52, alpha=0.88)
    ax2.axhline(67.94, color=DARK, linestyle="--", lw=1.4, label="Current: $67.94")
    for b, v in zip(b2, px_bl):
        ax2.text(b.get_x()+b.get_width()/2, v + 1.8, f"${v:.2f}", ha="center", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 108)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.legend(loc="upper left", fontsize=8.4)
    style_ax(ax2, "Blended 12M Fair Value ($/sh)", "Implied Price ($)")
    fig.suptitle("Figure 15 — Bear / Base / Bull Scenario Operating EPS & Implied Share Price", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_15_scenario_eps_and_revenue.png", "D_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    reg("chart_15_scenario_eps_and_revenue.png", "15", "Scenario Analysis", "Bear / Base / Bull FY2030E EPS & Implied Share Price", "Model / Scenarios")

    # -------------------------------------------------------------------------
    # 16. chart_16_wacc_and_capital_structure.png
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
    w_e, w_d, w_p = ws_wacc["D20"].value*100, ws_wacc["D21"].value*100, ws_wacc["D22"].value*100
    wedges, texts, autotexts = ax1.pie(
        [w_e, w_d, w_p],
        labels=[f"Common Equity\n({w_e:.1f}%)", f"Gross Debt\n({w_d:.1f}%)", f"Preferred\n({w_p:.1f}%)"],
        colors=[NAVY, LTBLUE, AMBER], autopct="", startangle=140, wedgeprops=dict(width=0.48, edgecolor="white")
    )
    ax1.text(0, 0, f"$115.6B\nGross Cap", ha="center", va="center", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_title("3-Tranche Gross Capitalization (E+D+P)", fontsize=11, fontweight="bold", color=NAVY)

    c_names = ["Risk-Free\n(10Y UST)", "Cost of\nEquity (Ke)", "After-Tax\nDebt (Kd)", "Preferred\n(Kp)", "Blended\nWACC"]
    c_vals = [ws_wacc["C6"].value*100, ws_wacc["C9"].value*100, ws_wacc["C15"].value*100, ws_wacc["C16"].value*100, ws_wacc["C30"].value*100]
    bars_w = ax2.bar(c_names, c_vals, color=[GREY, NAVY, LTBLUE, AMBER, GREEN], width=0.55)
    for b, v in zip(bars_w, c_vals):
        ax2.text(b.get_x()+b.get_width()/2, v + 0.18, f"{v:.2f}%", ha="center", fontsize=8.8, fontweight="bold")
    ax2.set_ylim(0, 9.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    style_ax(ax2, "Cost of Capital Build (%)", "Rate (%)")
    fig.suptitle("Figure 16 — 3-Tranche Gross-Capitalization Weights & WACC (6.08%) / Ke (7.89%)", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_16_wacc_and_capital_structure.png", "D_Financial_Model_2026-11-30.xlsx (WACC tab); ^TNX=4.94%, Beta=0.59 (yfinance 2026-11-27).")
    reg("chart_16_wacc_and_capital_structure.png", "16", "Valuation / WACC", "3-Tranche Gross Capitalization & WACC Build", "Model / WACC")

    # -------------------------------------------------------------------------
    # 17. chart_17_ddm_dividend_pv_profile.png
    # -------------------------------------------------------------------------
    ddm_yrs = [ws_ddm.cell(12, c).value for c in range(2, 12)]
    ddm_dps = [ws_ddm.cell(15, c).value for c in range(2, 12)]
    ddm_pvs = [ws_ddm.cell(17, c).value for c in range(2, 12)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5), gridspec_kw={"width_ratios": [1.55, 1]})
    xd = np.arange(10)
    ax1.bar(xd, ddm_dps, 0.55, color=[NAVY]*5 + [LTBLUE]*5, alpha=0.88, label="Projected DPS ($/sh)")
    ax1.plot(xd, ddm_pvs, color=AMBER, marker="o", lw=2.0, label="PV of DPS at Ke=7.89%")
    ax1.axvline(4.5, color=GREY, linestyle="--", lw=1.0)
    ax1.text(0.6, 3.85, "Stage 1 (Explicit)", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.text(5.2, 3.85, "Stage 2 (Glide -> 4.0%)", fontsize=8.2, fontweight="bold", color=BLUE)
    ax1.set_xticks(xd)
    ax1.set_xticklabels([y.replace("FY", "'") for y in ddm_yrs], fontsize=8.5)
    ax1.set_ylim(0, 4.35)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    style_ax(ax1, "10-Year DPS & Present Value ($/sh)", "$/share")
    ax1.legend(loc="lower right", fontsize=8.0, frameon=True, facecolor="white")

    pv_exp = ws_ddm["C20"].value
    pv_tv = ws_ddm["C23"].value
    ddm_tot = ws_ddm["C24"].value
    bars_d = ax2.bar(["PV of 10Y\nDividends", "PV of Yr-10\nTerminal Value", "Total 3-Stage\nDDM Value"],
                     [pv_exp, pv_tv, ddm_tot], color=[BLUE, LTBLUE, NAVY], width=0.55)
    for b, v in zip(bars_d, [pv_exp, pv_tv, ddm_tot]):
        ax2.text(b.get_x()+b.get_width()/2, v + 1.5, f"${v:.2f}", ha="center", fontsize=9.2, fontweight="bold")
    ax2.set_ylim(0, 82)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_ax(ax2, "3-Stage DDM Value Decomposition", "$/share")
    fig.suptitle("Figure 17 — Regulated Utility 3-Stage Dividend Discount Model (35% Weight: $69.13/sh)", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_17_ddm_dividend_pv_profile.png", "D_Financial_Model_2026-11-30.xlsx (DDM tab; Ke=7.89%, g_DDM=4.00%) [ASSUMPTION].")
    reg("chart_17_ddm_dividend_pv_profile.png", "17", "Valuation / DDM", "3-Stage DDM Dividend Trajectory & Value Decomposition", "Model / DDM")

    # -------------------------------------------------------------------------
    # 18. chart_18_ddm_sensitivity_heatmap.png
    # -------------------------------------------------------------------------
    ke_ax = [v * 100 for v in summary["ddm_sensitivity"]["ke_axes"]]
    g_ax = [v * 100 for v in summary["ddm_sensitivity"]["g_axes"]]
    ddm_mat = np.array(summary["ddm_sensitivity"]["matrix"], dtype=float)
    df_ddm_h = pd.DataFrame(ddm_mat, index=[f"{v:.2f}%" for v in ke_ax], columns=[f"{v:.2f}%" for v in g_ax])
    fig, ax = plt.subplots(figsize=(7.6, 5.1))
    sns.heatmap(df_ddm_h, annot=True, fmt=".2f", cmap="RdYlGn", center=67.94,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.7, linecolor="white", ax=ax)
    ax.set_xlabel("Terminal Sustainable DPS Growth Rate (g_DDM)", fontsize=10, fontweight="bold")
    ax.set_ylabel("Cost of Equity (Ke)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 18 — 3-Stage DDM 5×5 Sensitivity Heatmap (USD/share; Center = $69.13)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_18_ddm_sensitivity_heatmap.png", "D_Financial_Model_2026-11-30.xlsx (DDM tab; current price $67.94 midpoint color scale).")
    reg("chart_18_ddm_sensitivity_heatmap.png", "18", "Valuation / DDM", "3-Stage DDM 5×5 Sensitivity Heatmap (Ke vs. g_DDM)", "Model / DDM")

    # -------------------------------------------------------------------------
    # 19. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY!)
    # -------------------------------------------------------------------------
    w_ax = [v * 100 for v in summary["dcf_sensitivity"]["wacc_axes"]]
    tg_ax = [v * 100 for v in summary["dcf_sensitivity"]["tg_axes"]]
    dcf_mat = np.array(summary["dcf_sensitivity"]["matrix"], dtype=float)
    df_dcf_h = pd.DataFrame(dcf_mat, index=[f"{v:.2f}%" for v in w_ax], columns=[f"{v:.2f}%" for v in tg_ax])
    fig, ax = plt.subplots(figsize=(7.6, 5.1))
    sns.heatmap(df_dcf_h, annot=True, fmt=".2f", cmap="RdYlGn", center=67.94,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.7, linecolor="white", ax=ax)
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 19 — Normalized DCF 5×5 Sensitivity Heatmap (USD/share; Center = $74.27)", fontsize=12, fontweight="bold", color=NAVY, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "D_Financial_Model_2026-11-30.xlsx (DCF tab; WACC=6.08%, g=2.75%, EOY discounting).")
    reg("chart_28_dcf_sensitivity_heatmap.png", "19", "Valuation / DCF (Core)", "Normalized DCF 5×5 Sensitivity Heatmap (WACC vs. g)", "Model / DCF")

    # -------------------------------------------------------------------------
    # 20. chart_29_dcf_ev_to_equity_waterfall.png
    # -------------------------------------------------------------------------
    pv_ufcf = ws_dcf["C30"].value / 1000.0
    pv_tv_d = ws_dcf["C32"].value / 1000.0
    ev_d = ws_dcf["C33"].value / 1000.0
    debt_d = ws_dcf["C35"].value / 1000.0
    pref_nci = (ws_dcf["C36"].value + ws_dcf["C37"].value) / 1000.0
    cash_d = ws_dcf["C38"].value / 1000.0
    eq_d = ws_dcf["C39"].value / 1000.0

    wf_labels = ["PV of 5Y\nUFCF", "PV of Term.\nValue", "Implied\nEV", "Less: Gross\nDebt", "Less: Pref\n& Stonepeak", "Plus:\nCash", "Implied\nEquity Val."]
    wf_vals = [pv_ufcf, pv_tv_d, ev_d, debt_d, pref_nci, cash_d, eq_d]
    bottoms = [0, pv_ufcf, 0, ev_d + debt_d, ev_d + debt_d + pref_nci, ev_d + debt_d + pref_nci, 0]
    heights = [pv_ufcf, pv_tv_d, ev_d, -debt_d, -pref_nci, cash_d, eq_d]
    wf_colors = [RED, GREEN, NAVY, RED, AMBER, GREEN, BLUE]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    xw = np.arange(len(wf_labels))
    for i in range(len(wf_labels)):
        if i in (0,):
            ax.bar(i, wf_vals[i], 0.56, bottom=0, color=wf_colors[i], alpha=0.88)
            ax.text(i, wf_vals[i] - 5, f"${wf_vals[i]:.1f}B", ha="center", va="top", fontsize=8.5, fontweight="bold", color=RED)
        elif i in (2, 6):
            ax.bar(i, wf_vals[i], 0.56, bottom=0, color=wf_colors[i], alpha=0.92)
            lbl_extra = f"\n(${eq_d*1000/882.1:.2f}/sh)" if i == 6 else ""
            ax.text(i, wf_vals[i] + 2.5, f"${wf_vals[i]:.1f}B{lbl_extra}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
        else:
            b_val = bottoms[i]
            h_val = heights[i]
            ax.bar(i, h_val, 0.56, bottom=b_val, color=wf_colors[i], alpha=0.85)
            top_y = b_val + h_val if wf_vals[i] > 0 else b_val + h_val
            ax.text(i, max(b_val, b_val + h_val) + 2.2, f"{wf_vals[i]:+.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
    ax.axhline(0, color=DARK, lw=0.9)
    ax.set_xticks(xw)
    ax.set_xticklabels(wf_labels, fontsize=8.6, fontweight="bold")
    ax.set_ylim(-28, 148)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    style_ax(ax, "Figure 20 — Normalized DCF Enterprise-to-Equity Value Bridge Waterfall ($B)", "USD Billions")
    save_fig(fig, "chart_29_dcf_ev_to_equity_waterfall.png", "D_Financial_Model_2026-11-30.xlsx (DCF tab; Q3 2026 10-Q debt/preferred/NCI/cash bridge).")
    reg("chart_29_dcf_ev_to_equity_waterfall.png", "20", "Valuation / DCF", "Normalized DCF Enterprise-to-Equity Value Bridge Waterfall", "Model / DCF")

    # -------------------------------------------------------------------------
    # 21. chart_30_comps_pe_vs_yield_scatter.png
    # -------------------------------------------------------------------------
    peer_tks = [ws_comp.cell(r, 2).value for r in range(6, 16)]
    peer_pe = [ws_comp.cell(r, 10).value for r in range(6, 16)]
    peer_ev = [ws_comp.cell(r, 11).value for r in range(6, 16)]
    peer_dy = [ws_comp.cell(r, 12).value * 100.0 for r in range(6, 16)]
    peer_mc = [ws_comp.cell(r, 4).value / 1000.0 for r in range(6, 16)]
    d_pe = ws_comp["J23"].value
    d_dy = ws_comp["L23"].value * 100.0
    d_mc = ws_comp["D23"].value / 1000.0

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    ax.scatter(peer_dy, peer_pe, s=[mc * 2.5 + 50 for mc in peer_mc], color=LTBLUE, edgecolors=NAVY, lw=1.2, alpha=0.82, label="10 U.S. Regulated Utility Peers (size = Market Cap)")
    ax.scatter([d_dy], [d_pe], s=[d_mc * 2.5 + 80], color=RED, edgecolors="black", lw=1.6, zorder=6, label=f"Dominion Energy (D): {d_pe:.1f}x P/E, {d_dy:.2f}% Yield")
    for tk, x_v, y_v in zip(peer_tks, peer_dy, peer_pe):
        dy_off = 0.25 if tk not in ("SO", "WEC") else -0.42
        ax.annotate(tk, (x_v, y_v), xytext=(6, 4 if dy_off > 0 else -11), textcoords="offset points", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.annotate("D (Dominion)", (d_dy, d_pe), xytext=(-70, 10), textcoords="offset points", fontsize=9.2, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
    ax.axhline(ws_comp["J19"].value, color=GREY, linestyle="--", lw=1.1, label=f"Peer Median Fwd P/E: {ws_comp['J19'].value:.1f}x")
    ax.axvline(ws_comp["L19"].value * 100, color=GREY, linestyle=":", lw=1.1, label=f"Peer Median Yield: {ws_comp['L19'].value*100:.2f}%")
    ax.set_xlim(2.1, 4.35)
    ax.set_ylim(14.0, 22.5)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    style_ax(ax, "Figure 21 — Regulated Electric Utility Positioning: Forward P/E vs. Dividend Yield", "Forward P/E Multiple (x)", "Annual Dividend Yield (%)")
    ax.legend(loc="lower left", fontsize=8.2, frameon=True, facecolor="white")
    save_fig(fig, "chart_30_comps_pe_vs_yield_scatter.png", "D_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); live yfinance data (2026-11-27/30).")
    reg("chart_30_comps_pe_vs_yield_scatter.png", "21", "Valuation / Comps", "Regulated Utility Peer Scatter: Forward P/E vs. Dividend Yield", "Model / Comps")

    # -------------------------------------------------------------------------
    # 22. chart_31_comps_peer_multiples_bar.png
    # -------------------------------------------------------------------------
    all_tks = peer_tks + ["D"]
    all_pe = peer_pe + [d_pe]
    # Use FY27E EV/EBITDA for D (13.0x) vs peers so apples-to-apples normalized (ex-9M26 RNG impairment)
    d_ev_fwd = ws_val["C14"].value / ws_is["G19"].value
    all_ev = peer_ev + [d_ev_fwd]

    order_pe = np.argsort(all_pe)[::-1]
    order_ev = np.argsort(all_ev)[::-1]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))

    tks1 = [all_tks[i] for i in order_pe]
    vals1 = [all_pe[i] for i in order_pe]
    cols1 = [RED if t == "D" else (AMBER if t == "NEE" else NAVY) for t in tks1]
    b1 = ax1.barh(tks1[::-1], vals1[::-1], color=cols1[::-1], height=0.62)
    ax1.axvline(ws_comp["J19"].value, color=DARK, linestyle="--", lw=1.3, label=f"Peer Median: {ws_comp['J19'].value:.1f}x")
    for b, v in zip(b1, vals1[::-1]):
        ax1.text(v + 0.25, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax1.set_xlim(0, 24.5)
    style_ax(ax1, "Forward P/E Multiple (x)", "", "Multiple (x)")
    ax1.legend(loc="lower right", fontsize=8.0)

    tks2 = [all_tks[i] for i in order_ev]
    vals2 = [all_ev[i] for i in order_ev]
    cols2 = [RED if t == "D" else (AMBER if t == "NEE" else BLUE) for t in tks2]
    b2 = ax2.barh(tks2[::-1], vals2[::-1], color=cols2[::-1], height=0.62)
    ax2.axvline(ws_comp["K19"].value, color=DARK, linestyle="--", lw=1.3, label=f"Peer Median: {ws_comp['K19'].value:.1f}x")
    for b, v in zip(b2, vals2[::-1]):
        ax2.text(v + 0.3, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax2.set_xlim(0, 25.5)
    style_ax(ax2, "EV / EBITDA Multiple (x) [D = FY27E Norm.]", "", "Multiple (x)")
    ax2.legend(loc="lower right", fontsize=8.0)
    fig.suptitle("Figure 22 — 10-Peer U.S. Regulated Electric Utility Valuation Multiples (Red = D, Amber = NEE)", fontsize=12.0, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_31_comps_peer_multiples_bar.png", "D_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); live yfinance data (2026-11-27/30).")
    reg("chart_31_comps_peer_multiples_bar.png", "22", "Valuation / Comps", "10-Peer Regulated Utility Multiples Comparison", "Model / Comps")

    # -------------------------------------------------------------------------
    # 23. chart_32_valuation_football_field.png (CORE PRIORITY!)
    # -------------------------------------------------------------------------
    ff = summary["football_field"]
    methods = [
        "Pending NextEra Merger*\n(0.8138 NEE + $0.41, 0% Wt)",
        "DCF Exit Multiple*\n(13.6x FY30E EBITDA, 0% Wt)",
        "Regulated Utility Comps\n(10 Peers, 40% Wt)",
        "Normalized Enterprise DCF\n(WACC 6.08%, g 2.75%, 25% Wt)",
        "3-Stage Utility DDM\n(Ke 7.89%, g 4.00%, 35% Wt)",
        "Blended 12M Valuation\n(100% Standalone Weighted)",
    ]
    lows = [ff["merger"][0], ff["exit_dcf"][0], ff["comps"][0], ff["dcf"][0], ff["ddm"][0], ff["blended"][0]]
    mids = [ff["merger"][1], ff["exit_dcf"][1], ff["comps"][1], ff["dcf"][1], ff["ddm"][1], ff["blended"][1]]
    highs = [ff["merger"][2], ff["exit_dcf"][2], ff["comps"][2], ff["dcf"][2], ff["ddm"][2], ff["blended"][2]]
    ff_cols = [AMBER, GREY, LTBLUE, BLUE, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    yp = np.arange(len(methods))
    for i, (lo, mid, hi, col) in enumerate(zip(lows, mids, highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=col, alpha=0.84, edgecolor=DARK, lw=0.6)
        ax.scatter([mid], [i], color="white", edgecolors=DARK, s=48, zorder=5, lw=1.3)
        ax.text(lo - 1.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.6, fontweight="bold", color=DARK)
        ax.text(hi + 1.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.6, fontweight="bold", color=DARK)
        ax.text(mid, i + 0.31, f"Base: ${mid:.2f}", va="bottom", ha="center", fontsize=7.6, fontweight="bold", color=col)

    ax.axvline(67.94, color=RED, linestyle="--", lw=1.9, label="Current Price (11/27/26): $67.94")
    ax.axvline(72.00, color=DARK, linestyle="-", lw=2.0, label="12M Price Target (Hold): $72.00 (+6.0%)")
    ax.set_xlim(18, 138)
    ax.set_yticks(yp)
    ax.set_yticklabels(methods, fontsize=8.8, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_ax(ax, "Figure 23 — Dominion Energy (NYSE: D) Valuation Football Field ($/Share)", "", "Implied Equity Value Per Share ($)")
    ax.legend(loc="upper right", fontsize=8.4, frameon=True, facecolor="white", framealpha=0.95)
    save_fig(fig, "chart_32_valuation_football_field.png", "D_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). *0%-weighted cross-checks.")
    reg("chart_32_valuation_football_field.png", "23", "Valuation Summary (Core)", "Valuation Football Field (DDM, DCF, Comps, Merger Cross-Check)", "Model / Valuation Summary")

    # Verify every PNG via PIL and write chart_index.txt
    lines = [
        "DOMINION ENERGY, INC. (NYSE: D) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 90,
        f"Total Charts Generated: {len(index_entries)}",
        "",
    ]
    for fname, caption, section, src in index_entries:
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        sz_kb = fpath.stat().st_size / 1024.0
        lines.append(f"{fname} | {caption} | Section: {section} | Source: {src} | {w_px}x{h_px}px ({sz_kb:.0f} KB)")

    lines.extend([
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- SaaS/Consumer cohort charts (chart_19 Customer Acquisition, chart_20 LTV/CAC Unit Economics, chart_23 R&D Intensity, chart_24 S&M Efficiency): Not applicable to a state-regulated electric utility (SIC 4911); replaced with utility-specific Northern Virginia Data Center Pipeline (54.9 GW), CVOW Cost-Sharing Bands, $65.7B Rate-Base CapEx Plan, Credit FFO/Debt, and 3-Stage DDM charts.",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(index_entries)} verified 300 DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
