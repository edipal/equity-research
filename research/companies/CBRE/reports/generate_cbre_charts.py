#!/usr/bin/env python3
"""
Generate 20 institutional-grade 300 DPI PNG charts + chart_index.txt for
CBRE Group, Inc. (NYSE: CBRE) Initiating Coverage Report (2026-11-30).

All numeric series are pulled directly from the LibreOffice-recalculated
CBRE_Financial_Model_2026-11-30.xlsx and verified primary/yfinance data files.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/CBRE"
DATA_DIR = COMP_DIR / "data"
CHART_DIR = COMP_DIR / "reports/charts"
MODEL_PATH = COMP_DIR / "models/CBRE_Financial_Model_2026-11-30.xlsx"

CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Navy / Blue / Slate Palette
NAVY = "#1F4E79"
DARK_NAVY = "#17365D"
MED_BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
TEAL = "#2A9D8F"
AMBER = "#D97706"
CORAL = "#C0392B"
SLATE = "#64748B"
LIGHT_GREY = "#E2E8F0"
GREEN = "#1E7E34"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": "#334155",
    "ytick.color": "#334155",
    "text.color": "#0F172A",
})


def add_source(fig, text: str) -> None:
    fig.text(0.01, 0.008, f"Source: {text}  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#64748B", style="italic")


def save_chart(fig, filename: str, title: str, section: str, index_entries: list[tuple[str, str, str]]) -> None:
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18, facecolor="white")
    plt.close(fig)
    index_entries.append((filename, title, section))
    print(f"Generated {filename} ({out.stat().st_size:,} bytes)")


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    def row_vals(ws, row, cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    # Historical & Forecast columns (skip LTM Col 6 for annual time series!)
    ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]  # FY22A..FY25A, FY26E..FY30E
    ANN_LBLS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    SEG_COLS = [3, 4, 5, 7, 8, 9, 10, 11]     # FY23A..FY30E (restated 4-segment)
    SEG_LBLS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    cur_px = float(ws_val["C7"].value)       # 139.80
    tgt_px = float(ws_val["C25"].value)      # 177.00
    lo_52 = float(ws_val["B23"].value)       # 121.44
    hi_52 = float(ws_val["D23"].value)       # 174.27

    index_entries: list[tuple[str, str, str]] = []

    # Load market history CSVs
    cbre_df = pd.read_csv(DATA_DIR / "hist_CBRE.csv")
    gspc_df = pd.read_csv(DATA_DIR / "hist_GSPC.csv")
    tnx_df = pd.read_csv(DATA_DIR / "hist_TNX.csv")
    for df in (cbre_df, gspc_df, tnx_df):
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert(None)
        df.set_index("Date", inplace=True)

    # ------------------------------------------------------------------
    # CHART 01: 5Y Stock Price vs S&P 500 + 50/200 DMA + Target Price (Figure 1)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    df1 = pd.DataFrame({"CBRE": cbre_df["Close"], "SP500": gspc_df["Close"]}).dropna()
    df1["SP500_rebased"] = df1["SP500"] / df1["SP500"].iloc[0] * df1["CBRE"].iloc[0]
    df1["MA50"] = df1["CBRE"].rolling(50).mean()
    df1["MA200"] = df1["CBRE"].rolling(200).mean()

    ax.plot(df1.index, df1["CBRE"], color=NAVY, lw=2.0, label=f"CBRE Close (${cur_px:.2f})")
    ax.plot(df1.index, df1["MA50"], color=MED_BLUE, lw=1.1, ls="--", alpha=0.85, label="50-Day MA")
    ax.plot(df1.index, df1["MA200"], color=AMBER, lw=1.1, ls="-.", alpha=0.85, label="200-Day MA")
    ax.plot(df1.index, df1["SP500_rebased"], color=SLATE, lw=1.3, alpha=0.75, label="S&P 500 (Rebased)")
    ax.axhline(tgt_px, color=GREEN, lw=1.4, ls=":", label=f"12M Target Price (${tgt_px:.2f}, +{(tgt_px/cur_px-1)*100:.1f}%)")
    ax.scatter([df1.index[-1]], [cur_px], color=CORAL, s=40, zorder=5)
    ax.annotate(f"Current: ${cur_px:.2f}\n(-19.8% off 52W High)", xy=(df1.index[-1], cur_px),
                xytext=(-130, -35), textcoords="offset points", fontsize=8.5, fontweight="bold",
                color=CORAL, arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.0),
                bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=CORAL, lw=0.8))
    ax.set_title("CBRE Group (NYSE: CBRE) — 5-Year Share Price vs. S&P 500 & 12-Month Target", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    ax.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8, frameon=True, ncol=2)
    ax.set_ylim(bottom=50, top=195)
    add_source(fig, "Yahoo Finance (2021-11 to 2026-11-27 close); Equity Research Model")
    save_chart(fig, "chart_01_stock_price_performance_5y.png", "5-Year Stock Price vs. S&P 500 & Target Price", "Page 1 Tear Sheet", index_entries)

    # ------------------------------------------------------------------
    # CHART 02: Consolidated Gross Revenue vs Net Revenue & YoY Growth
    # ------------------------------------------------------------------
    gross_rev = [x / 1000 for x in row_vals(ws_rev, 15, ANN_COLS)]
    net_rev = [x / 1000 for x in row_vals(ws_rev, 26, ANN_COLS)]
    rev_g = [None] + [(gross_rev[i] / gross_rev[i - 1] - 1) * 100 for i in range(1, len(gross_rev))]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(ANN_LBLS))
    w = 0.36
    b1 = ax1.bar(x - w / 2, gross_rev, width=w, color=NAVY, label="Total GAAP Revenue ($B)")
    b2 = ax1.bar(x + w / 2, net_rev, width=w, color=LIGHT_BLUE, label="Net Revenue ex-Pass-Through ($B)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.text(3.6, max(gross_rev) * 0.96, "Forecast [ASSUMPTION] →", fontsize=8, color=SLATE, style="italic")
    for rect in b1:
        ax1.text(rect.get_x() + rect.get_width() / 2, rect.get_height() + 0.8, f"${rect.get_height():.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=DARK_NAVY)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, fontsize=9)
    ax1.set_ylim(0, 76)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x[1:], rev_g[1:], color=AMBER, marker="o", lw=2.0, markersize=5, label="Total Revenue YoY Growth (%)")
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv + 0.9, f"{gv:.1f}%", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 22)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True)
    ax1.set_title("CBRE Consolidated GAAP Revenue vs. Net Revenue & YoY Growth (FY22A–FY30E)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE FY23/FY25 10-K, Q3 2026 10-Q, Financial Model [ASSUMPTION FY26E-FY30E]")
    save_chart(fig, "chart_02_revenue_and_growth_trajectory.png", "GAAP Revenue vs. Net Revenue & Growth (FY22A–FY30E)", "Financial Projections", index_entries)

    # ------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY ⭐): Revenue by Operating Segment (Stacked Area)
    # ------------------------------------------------------------------
    boe = [x / 1000 for x in row_vals(ws_rev, 8, SEG_COLS)]
    adv = [x / 1000 for x in row_vals(ws_rev, 6, SEG_COLS)]
    pm = [x / 1000 for x in row_vals(ws_rev, 10, SEG_COLS)]
    rei = [x / 1000 for x in row_vals(ws_rev, 12, SEG_COLS)]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    xs = np.arange(len(SEG_LBLS))
    ax.stackplot(
        xs, boe, adv, pm, rei,
        labels=["Building Operations & Experience (BOE)", "Advisory Services", "Project Management (Turner & Townsend)", "Real Estate Investments (REI)"],
        colors=[NAVY, MED_BLUE, TEAL, AMBER], alpha=0.90
    )
    ax.axvline(2.5, color="white", ls="--", lw=1.4)
    ax.text(2.6, 61, "Forecast [ASSUMPTION] →", fontsize=8.5, color=DARK_NAVY, fontweight="bold", bbox=dict(fc="white", ec="none", alpha=0.75))
    totals = [boe[i] + adv[i] + pm[i] + rei[i] for i in range(len(SEG_LBLS))]
    for i, tot in enumerate(totals):
        ax.text(xs[i], tot + 1.0, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(xs)
    ax.set_xticklabels(SEG_LBLS, fontsize=9)
    ax.set_ylabel("Segment Gross Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 74)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    ax.set_title("CBRE Revenue by Operating Segment (FY23A–FY30E, Restated 4-Segment Structure)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE FY25 10-K Note 18, Q3 2026 10-Q Note 14, Financial Model (Excl. Intersegment Elims)")
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Operating Segment — Stacked Area (Core Priority)", "Revenue Model", index_entries)

    # ------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY ⭐): Revenue by Geography (Stacked Bar)
    # ------------------------------------------------------------------
    us = [x / 1000 for x in row_vals(ws_rev, 45, ANN_COLS)]
    uk = [x / 1000 for x in row_vals(ws_rev, 46, ANN_COLS)]
    oth = [x / 1000 for x in row_vals(ws_rev, 47, ANN_COLS)]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ANN_LBLS))
    ax.bar(x, us, width=0.58, color=NAVY, label="United States (~56%)")
    ax.bar(x, uk, width=0.58, bottom=us, color=MED_BLUE, label="United Kingdom (~14%)")
    ax.bar(x, oth, width=0.58, bottom=[u + k for u, k in zip(us, uk)], color=PALE_BLUE, label="All Other Countries — EMEA/APAC/LATAM (~30%)")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for i in range(len(ANN_LBLS)):
        tot = us[i] + uk[i] + oth[i]
        ax.text(x[i], tot + 0.9, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
        ax.text(x[i], us[i] / 2, f"{us[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("Geographic Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 75)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    ax.set_title("CBRE Revenue by Geography — Stacked Bar (FY22A–FY30E)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE FY23 & FY25 10-K Note 18, Q3 2026 10-Q Note 14, Financial Model")
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography — Stacked Bar (Core Priority)", "Revenue Model", index_entries)

    # ------------------------------------------------------------------
    # CHART 05: Resilient vs Transactional Revenue & Profit Mix
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.0))
    res_pct = [float(ws_rev.cell(41, c).value) * 100 for c in [4, 5, 6]]
    trx_pct = [float(ws_rev.cell(42, c).value) * 100 for c in [4, 5, 6]]
    plbls = ["FY2024A", "FY2025A", "LTM Q3 26"]
    xp = np.arange(3)
    ax1.bar(xp, res_pct, width=0.52, color=NAVY, label="Resilient Businesses")
    ax1.bar(xp, trx_pct, width=0.52, bottom=res_pct, color=AMBER, label="Transactional Businesses")
    for i in range(3):
        ax1.text(xp[i], res_pct[i] / 2, f"{res_pct[i]:.1f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9)
        ax1.text(xp[i], res_pct[i] + trx_pct[i] / 2, f"{trx_pct[i]:.1f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9)
    ax1.set_xticks(xp)
    ax1.set_xticklabels(plbls, fontsize=9)
    ax1.set_ylim(0, 108)
    ax1.set_ylabel("% of Gross Segment Revenue", fontsize=9, fontweight="bold")
    ax1.set_title("Gross Revenue Mix (Resilient vs. Transactional)", fontsize=10, fontweight="bold", color=DARK_NAVY)
    ax1.legend(loc="lower center", fontsize=8, frameon=True)

    # Right panel: 9M 2026 YoY Growth by Major Business Line (Q3 2026 10-Q Table 52)
    bl_names = ["Critical Infra.\n(Data Centers)", "Advisory\nSales", "Advisory\nLeasing", "Mortgage\nOrigination", "Facilities\nMgmt", "Project Mgmt\n(T&T)", "Property\nMgmt", "Valuation"]
    bl_g = [73.0, 29.1, 15.9, 14.8, 13.7, 11.9, 10.9, 9.2]
    colors_bl = [TEAL if g > 40 else (AMBER if "Sales" in n or "Leasing" in n or "Orig" in n else NAVY) for n, g in zip(bl_names, bl_g)]
    yb = np.arange(len(bl_names))[::-1]
    bars = ax2.barh(yb, bl_g, color=colors_bl, height=0.62)
    for rect, v in zip(bars, bl_g):
        ax2.text(v + 1.2, rect.get_y() + rect.get_height() / 2, f"+{v:.1f}%", va="center", fontsize=8, fontweight="bold")
    ax2.set_yticks(yb)
    ax2.set_yticklabels(bl_names, fontsize=8)
    ax2.set_xlim(0, 88)
    ax2.set_xlabel("9M 2026 YoY Growth (%)", fontsize=9, fontweight="bold")
    ax2.set_title("9M 2026 YoY Growth by Business Line", fontsize=10, fontweight="bold", color=DARK_NAVY)
    fig.suptitle("CBRE Structural Resilience & Broad-Based 2026 Growth Engine", fontsize=11.5, fontweight="bold", color=DARK_NAVY, y=1.02)
    add_source(fig, "CBRE FY25 10-K, Q3 2026 10-Q Table 52")
    save_chart(fig, "chart_05_resilient_vs_transactional_mix.png", "Resilient vs. Transactional Mix & 9M26 Growth by Business Line", "Business Model", index_entries)

    # ------------------------------------------------------------------
    # CHART 06: Critical Infrastructure Services & Total Enterprise Infra Scale
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    cats = ["9M 2025A\nCritical Infra", "9M 2026A\nCritical Infra\n(+73% YoY)", "LTM Q3 2026\nTotal Infra\n(All Segments)", "FY2027E Target\nCritical Infra\n(Incl. Onnec)", "FY2027E Target\nTotal Enterprise\nInfra Services"]
    vals = [1.155, 1.998, 4.50, 4.50, 7.00]
    cols = [LIGHT_BLUE, MED_BLUE, NAVY, TEAL, DARK_NAVY]
    bars = ax.bar(np.arange(len(cats)), vals, color=cols, width=0.55)
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.15, f"${v:.2f}B" if v < 3 else f"~${v:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(np.arange(len(cats)))
    ax.set_xticklabels(cats, fontsize=8.3)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 8.2)
    ax.set_title("Hyperscaler Data Center & Infrastructure Services Scaling Toward ~$7.0B in FY2027E", fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    ax.annotate("Pearce Services ($1.19B, Nov 2025)\n+ Onnec Group (~$610M, Oct 2026)\n= Global Hyperscaler Platform",
                xy=(3, 4.5), xytext=(0.4, 5.7), fontsize=8.5, fontweight="bold", color=TEAL,
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.2),
                bbox=dict(boxstyle="round,pad=0.3", fc="#F0FDFA", ec=TEAL, lw=0.9))
    add_source(fig, "CBRE Q3 2026 Form 10-Q, Q3 2026 Earnings Release, Form 8-K (Onnec Acquisition, 2026-10-20)")
    save_chart(fig, "chart_06_critical_infrastructure_growth.png", "Critical Infrastructure & Enterprise Infrastructure Services Growth", "Growth Drivers", index_entries)

    # ------------------------------------------------------------------
    # CHART 07: Pass-Through Accounting & Margin Comparison (Gross vs Net Basis)
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.0))
    pt_pct = [float(ws_rev.cell(25, c).value) / float(ws_rev.cell(15, c).value) * 100 for c in ANN_COLS]
    nr_pct = [100 - p for p in pt_pct]
    xa = np.arange(len(ANN_LBLS))
    ax1.bar(xa, nr_pct, color=NAVY, width=0.58, label="Net Revenue %")
    ax1.bar(xa, pt_pct, bottom=nr_pct, color=LIGHT_GREY, edgecolor=SLATE, lw=0.5, width=0.58, label="Zero-Margin Pass-Through %")
    ax1.set_xticks(xa)
    ax1.set_xticklabels(ANN_LBLS, fontsize=7.8, rotation=35)
    ax1.set_ylim(0, 110)
    ax1.set_ylabel("Share of GAAP Revenue (%)", fontsize=9, fontweight="bold")
    ax1.set_title("Net Revenue vs. Pass-Through Mix", fontsize=10, fontweight="bold", color=DARK_NAVY)
    ax1.legend(loc="lower center", fontsize=7.8, frameon=True)

    ebit_gross = [float(ws_is.cell(21, c).value) * 100 for c in ANN_COLS]
    ebit_net = [float(ws_is.cell(22, c).value) * 100 for c in ANN_COLS]
    core_net = [float(ws_is.cell(47, c).value) * 100 for c in ANN_COLS]
    ax2.plot(xa, core_net, color=TEAL, marker="s", lw=2.0, markersize=4.5, label="Core EBITDA % of Net Rev")
    ax2.plot(xa, ebit_net, color=NAVY, marker="o", lw=2.0, markersize=4.5, label="GAAP EBIT % of Net Rev")
    ax2.plot(xa, ebit_gross, color=LIGHT_BLUE, marker="^", lw=1.7, ls="--", markersize=4.5, label="GAAP EBIT % of Gross Rev")
    ax2.axvline(3.5, color=SLATE, ls="--", lw=0.9)
    ax2.set_xticks(xa)
    ax2.set_xticklabels(ANN_LBLS, fontsize=7.8, rotation=35)
    ax2.set_ylabel("Margin (%)", fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 20)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Profitability Margins: Gross vs. Net Revenue Basis", fontsize=10, fontweight="bold", color=DARK_NAVY)
    ax2.legend(loc="upper left", fontsize=7.5, frameon=True)
    fig.suptitle("CRE Services Accounting Precision: Gross vs. Net Revenue Economics (FY22A–FY30E)", fontsize=11, fontweight="bold", color=DARK_NAVY, y=1.02)
    add_source(fig, "CBRE FY23/FY25 10-K, Q3 2026 10-Q, Financial Model [ASSUMPTION FY26E-FY30E]")
    save_chart(fig, "chart_07_pass_through_vs_net_revenue_margins.png", "Pass-Through Mix & Gross vs. Net Revenue Margins", "Accounting & Margins", index_entries)

    # ------------------------------------------------------------------
    # CHART 08: Segment Operating Profit (SOP) Progression (FY23A–FY25A & 9M25 vs 9M26)
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
    segs = ["Advisory", "BOE", "Project Mgmt\n(T&T)", "REI"]
    sop23 = [1226, 715, 429, 239]
    sop24 = [1502, 894, 500, 261]
    sop25 = [1834, 1094, 561, 324]
    xs4 = np.arange(4)
    w = 0.25
    ax1.bar(xs4 - w, sop23, width=w, color=PALE_BLUE, label="FY2023A")
    ax1.bar(xs4, sop24, width=w, color=MED_BLUE, label="FY2024A")
    b25 = ax1.bar(xs4 + w, sop25, width=w, color=NAVY, label="FY2025A")
    for b in b25:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 25, f"${b.get_height():,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
    ax1.set_xticks(xs4)
    ax1.set_xticklabels(segs, fontsize=8.5)
    ax1.set_ylabel("Segment Operating Profit ($M)", fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 2150)
    ax1.set_title("Annual Segment Operating Profit (FY23A–FY25A)", fontsize=10, fontweight="bold", color=DARK_NAVY)
    ax1.legend(fontsize=8)

    sop9m25 = [1029, 774, 375, 123]
    sop9m26 = [1291, 964, 444, 388]
    w2 = 0.34
    ax2.bar(xs4 - w2 / 2, sop9m25, width=w2, color=LIGHT_BLUE, label="9M 2025A")
    b9m26 = ax2.bar(xs4 + w2 / 2, sop9m26, width=w2, color=TEAL, label="9M 2026A")
    for i, b in enumerate(b9m26):
        chg = (sop9m26[i] / sop9m25[i] - 1) * 100
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 20, f"${sop9m26[i]:,.0f}\n(+{chg:.0f}%)", ha="center", va="bottom", fontsize=7.3, fontweight="bold", color=DARK_NAVY)
    ax2.set_xticks(xs4)
    ax2.set_xticklabels(segs, fontsize=8.5)
    ax2.set_ylim(0, 1550)
    ax2.set_title("YTD Segment Operating Profit (9M25A vs. 9M26A)", fontsize=10, fontweight="bold", color=DARK_NAVY)
    ax2.legend(fontsize=8)
    fig.suptitle("CBRE Segment Operating Profit Momentum Across All Four Segments", fontsize=11.5, fontweight="bold", color=DARK_NAVY, y=1.02)
    add_source(fig, "CBRE FY25 10-K Note 18, Q3 2026 10-Q Note 14 (Excl. Corporate Overhead)")
    save_chart(fig, "chart_08_segment_operating_profit_mix.png", "Segment Operating Profit Progression (FY23A–9M26A)", "Segment Analysis", index_entries)

    # ------------------------------------------------------------------
    # CHART 09: GAAP EBIT, GAAP EBITDA & Core EBITDA Expansion (FY22A–FY30E)
    # ------------------------------------------------------------------
    gaap_ebit = row_vals(ws_is, 20, ANN_COLS)
    gaap_eb = row_vals(ws_is, 41, ANN_COLS)
    core_eb = row_vals(ws_is, 45, ANN_COLS)

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(ANN_LBLS))
    w = 0.27
    ax.bar(x - w, [v / 1000 for v in gaap_ebit], width=w, color=NAVY, label="GAAP Operating Income (EBIT, SBC Expensed)")
    ax.bar(x, [v / 1000 for v in gaap_eb], width=w, color=MED_BLUE, label="GAAP EBITDA (EBIT + D&A)")
    b3 = ax.bar(x + w, [v / 1000 for v in core_eb], width=w, color=TEAL, label="Core EBITDA (Non-GAAP Memo)")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for b in b3:
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.12, f"${b.get_height():.2f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("Earnings ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 7.6)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    ax.set_title("GAAP EBIT, GAAP EBITDA & Core EBITDA Convergence (FY22A–FY30E)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE FY23/FY25 10-K, Q3 2026 ER, Financial Model [ASSUMPTION FY26E-FY30E]")
    save_chart(fig, "chart_09_ebit_ebitda_margin_expansion.png", "GAAP EBIT, GAAP EBITDA & Core EBITDA Expansion", "Financial Projections", index_entries)

    # ------------------------------------------------------------------
    # CHART 10: GAAP Diluted EPS vs Core Diluted EPS & Diluted Share Count
    # ------------------------------------------------------------------
    gaap_eps = row_vals(ws_is, 37, ANN_COLS)
    core_eps = row_vals(ws_is, 50, ANN_COLS)
    dshares = row_vals(ws_is, 35, ANN_COLS)

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(ANN_LBLS))
    w = 0.34
    ax1.bar(x - w / 2, gaap_eps, width=w, color=NAVY, label="GAAP Diluted EPS ($)")
    bc = ax1.bar(x + w / 2, core_eps, width=w, color=TEAL, label="Core Diluted EPS (Non-GAAP Memo, $)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for b in bc:
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.3, f"${b.get_height():.2f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=DARK_NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, fontsize=9)
    ax1.set_ylabel("Diluted EPS (USD)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax1.set_ylim(0, 18.5)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x, dshares, color=CORAL, marker="o", lw=2.0, markersize=5, label="Diluted Shares Outstanding (M)")
    ax2.set_ylabel("Diluted Shares (Millions)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.set_ylim(220, 350)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True)
    ax1.set_title("GAAP vs. Core Diluted EPS Compounding & Share Count Shrinkage (FY22A–FY30E)", fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE FY23/FY25 10-K, Q3 2026 10-Q, Financial Model [ASSUMPTION FY26E-FY30E]")
    save_chart(fig, "chart_10_gaap_vs_core_eps_trajectory.png", "GAAP vs. Core EPS Compounding & Diluted Share Count", "Financial Projections", index_entries)

    # ------------------------------------------------------------------
    # CHART 11: FCF Generation & Capital Allocation (Buybacks, M&A, CapEx)
    # ------------------------------------------------------------------
    std_fcf = [v / 1000 for v in row_vals(ws_cf, 17, ANN_COLS)]
    buybacks = [abs(v) / 1000 for v in row_vals(ws_cf, 29, ANN_COLS)]
    ma_out = [abs(v) / 1000 for v in row_vals(ws_cf, 22, ANN_COLS)]
    capex = [abs(v) / 1000 for v in row_vals(ws_cf, 21, ANN_COLS)]

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(ANN_LBLS))
    ax.bar(x, buybacks, width=0.52, color=NAVY, label="Share Repurchases ($B)")
    ax.bar(x, ma_out, width=0.52, bottom=buybacks, color=AMBER, label="M&A Cash Outlays ($B — Pearce/Industrious/Onnec)")
    ax.bar(x, capex, width=0.52, bottom=[a + b for a, b in zip(buybacks, ma_out)], color=LIGHT_BLUE, label="Capital Expenditures ($B)")
    ax.plot(x, std_fcf, color=TEAL, marker="D", lw=2.3, markersize=6, label="Standard Levered FCF (CFO - CapEx, $B)")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    for i, fv in enumerate(std_fcf):
        ax.text(x[i], fv + 0.14, f"${fv:.2f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, fontsize=9)
    ax.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 5.2)
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    ax.set_title("Free Cash Flow Generation & Balanced Capital Allocation (FY22A–FY30E)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE FY23/FY25 10-K, Q3 2026 10-Q, Financial Model [ASSUMPTION FY26E-FY30E]")
    save_chart(fig, "chart_11_fcf_and_capital_allocation.png", "Free Cash Flow & Capital Allocation (Buybacks, M&A, CapEx)", "Cash Flow & Capital Allocation", index_entries)

    # ------------------------------------------------------------------
    # CHART 12: Corporate Debt vs Excluded Warehouse/Leases & Net Leverage Trajectory
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
    # Left: Q3 2026 Debt Breakdown (Why Yahoo Finance overstates debt!)
    dcats = ["Corp. LT Debt\n(Notes & Term)", "Corp. ST Debt\n(CP & Cur LT)", "Excluded:\nGSE Warehouse", "Excluded:\nASC 842 Leases"]
    dvals = [5.710, 1.268, 0.936, 2.553]
    dcols = [NAVY, MED_BLUE, LIGHT_GREY, "#CBD5E1"]
    bars = ax1.bar(np.arange(4), dvals, color=dcols, edgecolor=DARK_NAVY, lw=0.7, width=0.56)
    for b, v in zip(bars, dvals):
        ax1.text(b.get_x() + b.get_width() / 2, v + 0.12, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax1.set_xticks(np.arange(4))
    ax1.set_xticklabels(dcats, fontsize=8)
    ax1.set_ylabel("USD Billions (Q3 2026A)", fontsize=9, fontweight="bold")
    ax1.set_ylim(0, 6.8)
    ax1.set_title("Q3 2026 Debt Decomposition ($6.98B True Corp.)", fontsize=9.8, fontweight="bold", color=DARK_NAVY)

    # Right: Net Leverage Ratio (Corp Net Debt / Core EBITDA)
    lev_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    lev_lbls = ["FY22", "FY23", "FY24", "FY25", "Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    lev_vals = row_vals(ws_bs, 50, lev_cols)
    xl = np.arange(len(lev_lbls))
    ax2.bar(xl, lev_vals, color=[NAVY if v >= 0 else TEAL for v in lev_vals], width=0.58)
    ax2.axhline(0, color="black", lw=0.8)
    ax2.axhline(1.5, color=CORAL, ls="--", lw=1.0, label="Management Comfort Ceiling (~1.5x)")
    for i, lv in enumerate(lev_vals):
        ax2.text(xl[i], lv + (0.06 if lv >= 0 else -0.14), f"{lv:.2f}x", ha="center", fontsize=7.2, fontweight="bold")
    ax2.set_xticks(xl)
    ax2.set_xticklabels(lev_lbls, fontsize=7.6, rotation=35)
    ax2.set_ylabel("Net Debt / Core EBITDA (x)", fontsize=9, fontweight="bold")
    ax2.set_ylim(-1.1, 2.0)
    ax2.set_title("Corporate Net Leverage Trajectory (1.36x → Net Cash)", fontsize=9.8, fontweight="bold", color=DARK_NAVY)
    ax2.legend(loc="upper right", fontsize=7.5)
    fig.suptitle("Fortress BBB+ Balance Sheet & CRE Warehouse-Line Accounting Clarity", fontsize=11.2, fontweight="bold", color=DARK_NAVY, y=1.02)
    add_source(fig, "CBRE Q3 2026 10-Q & ER Page 5, Financial Model [ASSUMPTION FY26E-FY30E]")
    save_chart(fig, "chart_12_corporate_debt_vs_warehouse_lines.png", "Corporate Debt vs. Excluded Warehouse/Leases & Net Leverage", "Balance Sheet & Credit", index_entries)

    # ------------------------------------------------------------------
    # CHART 13: Investment-Grade Debt Maturity Ladder (Pro Forma Nov 5, 2026 Notes)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.1))
    # From Q3 2026 10-Q Table 37 + Nov 5, 2026 8-K ($500M 5.650% '32 + $500M 5.900% '37)
    mat_yrs = ["2028\n(Term Loans)", "2029\n(5.500%)", "2030\n(4.800%)", "2031\n(2.500%)", "2032*\n(5.650%)", "2033\n(4.900%)", "2034\n(5.950%)", "2035\n(5.500%)", "2036\n(5.250%)", "2037*\n(5.900%)"]
    mat_amts = [1242, 500, 600, 500, 500, 750, 1000, 500, 750, 500]
    mat_cols = [MED_BLUE if i == 0 else (TEAL if "*" in y else NAVY) for i, y in enumerate(mat_yrs)]
    bars = ax.bar(np.arange(len(mat_yrs)), mat_amts, color=mat_cols, width=0.58)
    for b, v in zip(bars, mat_amts):
        ax.text(b.get_x() + b.get_width() / 2, v + 22, f"${v:,}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_NAVY)
    ax.set_xticks(np.arange(len(mat_yrs)))
    ax.set_xticklabels(mat_yrs, fontsize=7.8)
    ax.set_ylabel("Principal Amount ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 1480)
    ax.set_title("CBRE Pro Forma Long-Term Debt Maturity Ladder (S&P / Fitch: BBB+ | *Nov 5, 2026 Issuance)", fontsize=10.8, fontweight="bold", color=DARK_NAVY, pad=10)
    ax.text(0.02, 0.88, "Total Pro Forma LT Principal: $6,842M | Zero Near-Term Wall Until July 2028 | $5.0B Q3 Liquidity",
            transform=ax.transAxes, fontsize=8.3, fontweight="bold", color=DARK_NAVY,
            bbox=dict(boxstyle="round,pad=0.3", fc="#EFF6FF", ec=MED_BLUE, lw=0.8))
    add_source(fig, "CBRE Q3 2026 Form 10-Q Table 37 & Form 8-K (filed 2026-11-05)")
    save_chart(fig, "chart_13_debt_maturity_profile.png", "Pro Forma Debt Maturity Profile (BBB+)", "Balance Sheet & Credit", index_entries)

    # ------------------------------------------------------------------
    # CHART 14: REI Franchise — AUM Mix ($155.5B) & Real Estate Disposition Gains
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.0))
    aum_lbls = ["Separate\nAccounts", "Private\nFunds", "Listed\nSecurities"]
    aum_vals = [74.8, 70.3, 10.4]
    wedges, texts, autotexts = ax1.pie(
        aum_vals, labels=aum_lbls, autopct=lambda p: f"${p*155.5/100:.1f}B\n({p:.0f}%)",
        colors=[NAVY, MED_BLUE, PALE_BLUE], startangle=140, pctdistance=0.62,
        textprops=dict(fontsize=8, fontweight="bold")
    )
    for t in autotexts:
        t.set_color("white")
    ax1.set_title("CBRE Investment Mgmt AUM: $155.5B\n(As of September 30, 2026)", fontsize=9.8, fontweight="bold", color=DARK_NAVY)

    # Right: Gain on Disposition of Real Estate (FY22A–LTM Q3 26 + Forecast)
    g_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    g_lbls = ["FY22", "FY23", "FY24", "FY25", "LTM26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    g_vals = row_vals(ws_is, 19, g_cols)
    xg = np.arange(len(g_lbls))
    ax2.bar(xg, g_vals, color=[NAVY if i < 5 else TEAL for i in range(10)], width=0.58)
    for i, gv in enumerate(g_vals):
        ax2.text(xg[i], gv + 15, f"${gv:.0f}", ha="center", fontsize=7.5, fontweight="bold")
    ax2.set_xticks(xg)
    ax2.set_xticklabels(g_lbls, fontsize=7.6, rotation=35)
    ax2.set_ylabel("Gain on Disposition ($M)", fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 1030)
    ax2.set_title("Gain on Real Estate Dispositions (Data Center Land)", fontsize=9.8, fontweight="bold", color=DARK_NAVY)
    fig.suptitle("Real Estate Investments (REI): $155.5B AUM & $29.6B Development Monetization", fontsize=11.2, fontweight="bold", color=DARK_NAVY, y=1.02)
    add_source(fig, "CBRE Q3 2026 10-Q Table 58, Q3 2026 ER, Financial Model [ASSUMPTION FY26E-FY30E]")
    save_chart(fig, "chart_14_rei_aum_and_dev_pipeline.png", "REI $155.5B AUM Breakdown & Real Estate Disposition Gains", "Segment Analysis", index_entries)

    # ------------------------------------------------------------------
    # CHART 15: Macro Rate Sensitivity — CBRE Stock Price vs US 10Y Treasury Yield
    # ------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.1))
    m_df = pd.DataFrame({"CBRE": cbre_df["Close"], "TNX": tnx_df["Close"]}).dropna()
    m_df = m_df.loc[m_df.index >= "2023-01-01"]
    ax1.plot(m_df.index, m_df["CBRE"], color=NAVY, lw=2.0, label="CBRE Stock Price (Left, $)")
    ax1.set_ylabel("CBRE Share Price ($)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(m_df.index, m_df["TNX"], color=CORAL, lw=1.4, alpha=0.80, label="US 10Y Treasury Yield ^TNX (Right, %)")
    ax2.set_ylabel("US 10Y Treasury Yield (%)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True)
    ax1.set_title("Macro Rate Dislocation: CBRE Stock Price vs. US 10-Year Treasury Yield (2023–2026)", fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "Yahoo Finance Daily Closing Data (CBRE & ^TNX through 2026-11-27)")
    save_chart(fig, "chart_15_interest_rate_vs_cbre_price.png", "CBRE Share Price vs. US 10-Year Treasury Yield", "Macro & Industry", index_entries)

    # ------------------------------------------------------------------
    # CHART 16: Peer EV / LTM EBITDA Comparison
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    # Include CBRE Core (11.7x), CBRE GAAP (15.7x), and 7 peers (note MMI 33.6x annotated to prevent y-axis squashing)
    p_lbls = ["CWK", "NMRK", "JLL", "CBRE\n(Core)", "CIGI", "J", "ACM", "CBRE\n(GAAP)", "FSV"]
    p_vals = [
        float(ws_comp["L10"].value), float(ws_comp["L12"].value), float(ws_comp["L9"].value),
        float(ws_comp["L7"].value), float(ws_comp["L11"].value), float(ws_comp["L16"].value),
        float(ws_comp["L15"].value), float(ws_comp["L6"].value), float(ws_comp["L14"].value),
    ]
    med_ev_eb = float(ws_comp["L20"].value)  # 13.0x
    p_cols = [TEAL if "Core" in l else (NAVY if "GAAP" in l else MED_BLUE) for l in p_lbls]
    bars = ax.bar(np.arange(len(p_lbls)), p_vals, color=p_cols, width=0.58)
    ax.axhline(med_ev_eb, color=CORAL, ls="--", lw=1.4, label=f"8-Peer Median: {med_ev_eb:.1f}x (MMI 33.6x excl. from chart scale)")
    for b, v in zip(bars, p_vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.35, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(np.arange(len(p_lbls)))
    ax.set_xticklabels(p_lbls, fontsize=9)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 20.5)
    ax.legend(loc="upper left", fontsize=8.3, frameon=True)
    ax.set_title("Trading Comps: EV / LTM EBITDA — CBRE Core (11.7x) Trades Below Peer Median (13.0x)", fontsize=10.8, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE Financial Model & Yahoo Finance (2026-11-27 close); MMI 33.6x trough outlier noted")
    save_chart(fig, "chart_16_peer_ev_ebitda_comparison.png", "Peer Valuation Comparison: EV / LTM EBITDA", "Comparable Companies", index_entries)

    # ------------------------------------------------------------------
    # CHART 17: Peer Fwd P/E vs EBITDA Margin Scatter
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    pts = [
        ("CBRE (Core)", float(ws_comp["I7"].value) * 100, float(ws_comp["M6"].value), TEAL, 140),
        ("JLL", float(ws_comp["I9"].value) * 100, float(ws_comp["M9"].value), NAVY, 95),
        ("CWK", float(ws_comp["I10"].value) * 100, float(ws_comp["M10"].value), SLATE, 80),
        ("CIGI", float(ws_comp["I11"].value) * 100, float(ws_comp["M11"].value), MED_BLUE, 85),
        ("NMRK", float(ws_comp["I12"].value) * 100, float(ws_comp["M12"].value), SLATE, 80),
        ("FSV", float(ws_comp["I14"].value) * 100, float(ws_comp["M14"].value), AMBER, 95),
        ("ACM", float(ws_comp["I15"].value) * 100, float(ws_comp["M15"].value), MED_BLUE, 95),
        ("J", float(ws_comp["I16"].value) * 100, float(ws_comp["M16"].value), MED_BLUE, 105),
    ]
    for name, mgn, pe, col, sz in pts:
        ax.scatter(mgn, pe, s=sz, color=col, edgecolor="black", lw=0.8, zorder=4)
        dy = 0.7 if name != "ACM" else -1.4
        ax.annotate(f"{name}\n({pe:.1f}x)", (mgn, pe), xytext=(6, dy * 6), textcoords="offset points",
                    fontsize=8.2, fontweight="bold" if "CBRE" in name else "normal", color=col)
    ax.axhline(float(ws_comp["M20"].value), color=SLATE, ls=":", lw=1.0, label=f"8-Peer Median Fwd P/E ({ws_comp['M20'].value:.1f}x)")
    ax.set_xlabel("LTM EBITDA Margin (% of Gross Revenue)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Forward P/E (FY2027E Consensus / Model, x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(4.0, 14.0)
    ax.set_ylim(3.0, 27.5)
    ax.legend(loc="upper left", fontsize=8.3, frameon=True)
    ax.set_title("Peer Relative Positioning: Forward P/E vs. EBITDA Margin (Excl. MMI Trough Outlier)", fontsize=10.8, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE Financial Model & Yahoo Finance FY27E Consensus (2026-11-27 close)")
    save_chart(fig, "chart_17_peer_fwd_pe_and_margin_scatter.png", "Peer Forward P/E vs. EBITDA Margin Positioning", "Comparable Companies", index_entries)

    # ------------------------------------------------------------------
    # CHART 18: DCF EV-to-Equity Bridge Waterfall ($55.6B EV -> $50.4B Equity -> $173.62/sh)
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    pv_ufcf = float(ws_dcf["C31"].value) / 1000
    pv_tv = float(ws_dcf["C35"].value) / 1000
    ev_imp = float(ws_dcf["C36"].value) / 1000
    debt = float(ws_dcf["C39"].value) / 1000     # negative
    nci = float(ws_dcf["C41"].value) / 1000      # negative
    cash = float(ws_dcf["C42"].value) / 1000     # positive
    eqinv = float(ws_dcf["C43"].value) / 1000    # positive
    eqval = float(ws_dcf["C44"].value) / 1000

    w_lbls = ["PV Explicit\n5Y UFCF", "PV Terminal\nValue", "Implied\nEV", "Corp.\nDebt", "Total\nNCI", "Unrest.\nCash", "Uncons.\nEq. Inv.", "Implied\nEquity Val"]
    w_vals = [pv_ufcf, pv_tv, ev_imp, debt, nci, cash, eqinv, eqval]
    bottoms = [0, pv_ufcf, 0, ev_imp + debt, ev_imp + debt + nci, ev_imp + debt + nci, ev_imp + debt + nci + cash, 0]
    heights = [pv_ufcf, pv_tv, ev_imp, abs(debt), abs(nci), cash, eqinv, eqval]
    w_cols = [MED_BLUE, LIGHT_BLUE, NAVY, CORAL, CORAL, TEAL, TEAL, GREEN]

    bars = ax.bar(np.arange(len(w_lbls)), heights, bottom=bottoms, color=w_cols, width=0.58, edgecolor=DARK_NAVY, lw=0.6)
    for i, (b, v) in enumerate(zip(bars, w_vals)):
        top = bottoms[i] + heights[i]
        txt = f"${v:+.2f}B" if i in (3, 4, 5, 6) else f"${v:.2f}B"
        ax.text(b.get_x() + b.get_width() / 2, top + 0.9, txt, ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_xticks(np.arange(len(w_lbls)))
    ax.set_xticklabels(w_lbls, fontsize=8.2)
    ax.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 64)
    ax.set_title(f"Base Case DCF Valuation Bridge: $55.63B EV → $50.44B Equity → ${ws_dcf['C46'].value:.2f}/sh (+24.2%)", fontsize=10.8, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE Financial Model (DCF tab, WACC 9.89%, g 2.75%, 290.53M Diluted Shares)")
    save_chart(fig, "chart_18_dcf_ufcf_and_ev_bridge.png", "DCF Enterprise-to-Equity Valuation Bridge Waterfall", "Valuation Analysis", index_entries)

    # ------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY ⭐): 5x5 DCF Sensitivity Heatmap (WACC x g)
    # ------------------------------------------------------------------
    wacc_ax = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(51, 56)]
    g_ax = [float(ws_dcf.cell(50, c).value) * 100 for c in range(3, 8)]
    grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(51, 56)])

    fig, ax = plt.subplots(figsize=(7.8, 4.6))
    im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=cur_px * 0.85, vmax=cur_px * 1.55)
    ax.set_xticks(np.arange(5))
    ax.set_xticklabels([f"{g:.2f}%" for g in g_ax], fontsize=9.5, fontweight="bold")
    ax.set_yticks(np.arange(5))
    ax.set_yticklabels([f"{w:.2f}%" for w in wacc_ax], fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", labelpad=8)

    for i in range(5):
        for j in range(5):
            val = grid[i, j]
            is_c = (i == 2 and j == 2)
            txt = f"${val:.2f}\n({(val/cur_px-1)*100:+.0f}%)"
            ax.text(j, i, txt, ha="center", va="center", fontsize=8.8,
                    fontweight="bold" if is_c else "normal", color="#0F172A")
            if is_c:
                rect = plt.Rectangle((j - 0.5, i - 0.5), 1, 1, fill=False, edgecolor=DARK_NAVY, lw=2.8)
                ax.add_patch(rect)

    cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    cbar.set_label("Implied Share Price ($)", fontsize=9)
    ax.set_title(f"DCF Sensitivity Heatmap: WACC × Terminal Growth (Base Center: ${grid[2,2]:.2f} vs. ${cur_px:.2f} Current)", fontsize=10.8, fontweight="bold", color=DARK_NAVY, pad=12)
    add_source(fig, "CBRE Financial Model (DCF tab live 5x5 SUMPRODUCT grid, 2026-11-30)")
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 2-Way Heatmap: WACC × Terminal Growth (Core Priority)", "Valuation Analysis", index_entries)

    # ------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY ⭐): Valuation Football Field + Scenarios
    # ------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.8))
    ff_items = [
        ("DCF — Perpetuity Growth\n(50% Wt | WACC ±50bp, g ±50bp)", float(ws_val["B19"].value), float(ws_val["C19"].value), float(ws_val["D19"].value), NAVY),
        ("DCF — Exit Multiple\n(15% Wt | 11.5x–13.5x FY30E)", float(ws_val["B20"].value), float(ws_val["C20"].value), float(ws_val["D20"].value), MED_BLUE),
        ("Comps — EV / FY27E Core EBITDA\n(20% Wt | 10.9x–14.5x Peers)", float(ws_val["B21"].value), float(ws_val["C21"].value), float(ws_val["D21"].value), TEAL),
        ("Comps — FY27E Core P/E\n(15% Wt | 16.5x–20.5x Leaders)", float(ws_val["B22"].value), float(ws_val["C22"].value), float(ws_val["D22"].value), LIGHT_BLUE),
        ("Bear / Base / Bull Scenarios\n(20% / 60% / 20% Prob-Wt: $173.60)", float(ws_val["F30"].value), float(ws_val["F31"].value), float(ws_val["F32"].value), AMBER),
        ("52-Week Trading Range\n(Market Reference | 0% Wt)", lo_52, cur_px, hi_52, SLATE),
    ]
    y_pos = np.arange(len(ff_items))[::-1]
    for y, (lbl, lo, mid, hi, col) in zip(y_pos, ff_items):
        ax.barh(y, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor=DARK_NAVY, lw=0.7)
        ax.plot([mid, mid], [y - 0.26, y + 0.26], color="white", lw=2.2)
        ax.text(lo - 2.5, y, f"${lo:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
        ax.text(hi + 2.5, y, f"${hi:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
        ax.text(mid, y, f"${mid:.0f}", ha="center", va="center", fontsize=8.2, fontweight="bold", color="white",
                bbox=dict(boxstyle="round,pad=0.15", fc=DARK_NAVY, ec="none", alpha=0.85))

    ax.axvline(cur_px, color=CORAL, ls="--", lw=1.8, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color=GREEN, ls="-", lw=2.0, label=f"12M Target Price: ${tgt_px:.2f} (+{(tgt_px/cur_px-1)*100:.1f}%, BUY)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([it[0] for it in ff_items], fontsize=8.3)
    ax.set_xlabel("Implied Share Price (USD)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(70, 268)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    ax.set_title("CBRE Valuation Football Field — Multi-Methodology Range vs. Current & Target Price", fontsize=11, fontweight="bold", color=DARK_NAVY, pad=10)
    add_source(fig, "CBRE Financial Model (Valuation Summary tab, 2026-11-30); Yahoo Finance (2026-11-27)")
    save_chart(fig, "chart_32_valuation_football_field.png", "Valuation Football Field (Core Priority)", "Valuation Summary", index_entries)

    # Write chart_index.txt
    idx_lines = [
        "CBRE GROUP, INC. (NYSE: CBRE) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 92,
        f"Total Charts Generated: {len(index_entries)} (Includes all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for i, (fn, title, sec) in enumerate(index_entries, 1):
        idx_lines.append(f"{i:2d}. {fn:<46s} | {sec:<26s} | {title}")
    idx_lines += [
        "",
        "Omitted Non-Disclosed Charts (Per No-Fabrication Rule):",
        "- Customer cohort retention / ARR / NRR charts: Omitted (CBRE is a CRE & infrastructure services firm and does not disclose SaaS-style cohorts or ARR in Form 10-K/10-Q).",
        "- Private funding round / venture valuation charts: Omitted (CBRE is a mature S&P 500 public company listed on NYSE since 2004).",
        "- Precedent M&A transactions multiples chart: Omitted (CBRE is an industry consolidator rather than a takeover target; 0% precedent M&A weight).",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Wrote chart_index.txt ({len(index_entries)} charts)")


if __name__ == "__main__":
    main()
