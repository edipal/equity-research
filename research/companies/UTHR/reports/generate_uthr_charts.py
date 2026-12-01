#!/usr/bin/env python3
"""
United Therapeutics Corporation (NASDAQ: UTHR) — Institutional 300-DPI Chart Generator (24 Charts)
Reads reconciled cached values directly from UTHR_Financial_Model_2026-11-30.xlsx (data_only=True)
and market_data.json. Writes 24 PNGs + chart_index.txt into research/companies/UTHR/reports/charts/.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[4]
MODEL_XLSX = REPO_ROOT / "research" / "companies" / "UTHR" / "models" / "UTHR_Financial_Model_2026-11-30.xlsx"
MARKET_JSON = REPO_ROOT / "research" / "companies" / "UTHR" / "data" / "market_data.json"
OUT_DIR = REPO_ROOT / "research" / "companies" / "UTHR" / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2A9D8F"
GREEN = "#4E9A06"
AMBER = "#E68A00"
RED = "#C00000"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"
PURPLE = "#6C4F8C"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def finish_fig(fig, out_name: str, source_text: str) -> Path:
    fig.text(0.06, 0.012, f"Source: {source_text}", fontsize=8.0, style="italic", color=SLATE)
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0.01, 0.04, 0.99, 0.98))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def clean_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_dc = wb["DCF"]
    ws_co = wb["Comparable Companies"]
    ws_va = wb["Valuation Summary"]

    with open(MARKET_JSON, "r", encoding="utf-8") as f:
        md = json.load(f)

    # Annual columns (exclude LTM stub col F=6 for continuous annual time series FY22A..FY31E!)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(5, c).value for c in ann_cols]  # FY2022A..FY2025A, FY2026E..FY2031E
    last_actual_idx = 3  # FY2025A is index 3

    def row_vals(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    chart_log: list[tuple[str, str, str, str]] = []

    def record(fname: str, section: str, title: str, src: str):
        chart_log.append((fname, section, title, src))

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Indexed Stock Performance vs. S&P 500, IBB, XBI
    # -------------------------------------------------------------------------
    def get_series(sym):
        df = pd.DataFrame(md["benchmarks"][sym]["history"])
        df["date"] = pd.to_datetime(df["date"])
        df = df[(df["date"] >= "2024-11-27") & (df["date"] <= "2026-11-27")].sort_values("date")
        df["idx"] = df["close"] / df["close"].iloc[0] * 100.0
        return df

    df_u = get_series("UTHR")
    df_sp = get_series("^GSPC")
    df_ibb = get_series("IBB")
    df_xbi = get_series("XBI")

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(df_u["date"], df_u["idx"], color=NAVY, lw=2.3, label=f"UTHR ({df_u['idx'].iloc[-1]-100:+.1f}%)")
    ax.plot(df_sp["date"], df_sp["idx"], color=SLATE, lw=1.4, ls="--", label=f"S&P 500 ({df_sp['idx'].iloc[-1]-100:+.1f}%)")
    ax.plot(df_ibb["date"], df_ibb["idx"], color=TEAL, lw=1.4, label=f"IBB Biotech ({df_ibb['idx'].iloc[-1]-100:+.1f}%)")
    ax.plot(df_xbi["date"], df_xbi["idx"], color=AMBER, lw=1.2, alpha=0.85, label=f"XBI Biotech ({df_xbi['idx'].iloc[-1]-100:+.1f}%)")
    ax.axhline(100, color="#999999", lw=0.8, ls=":")

    # Event callouts on UTHR price curve
    events = [
        ("2025-09-02", "TETON-2\nSuccess", (0, 22)),
        ("2026-03-10", "TETON-1 &\nRalinepag Ph3", (-15, 22)),
        ("2026-10-13", "Liquidia PH-ILD\nSettlement", (-45, -36)),
    ]
    for dt_s, lbl, offset in events:
        sub = df_u[df_u["date"] >= dt_s]
        if len(sub):
            pt = sub.iloc[0]
            ax.scatter([pt["date"]], [pt["idx"]], color=RED, s=28, zorder=5)
            ax.annotate(lbl, xy=(pt["date"], pt["idx"]), xytext=offset,
                        textcoords="offset points", fontsize=8, fontweight="bold", color=RED,
                        arrowprops=dict(arrowstyle="->", color=RED, lw=0.8))

    ax.set_ylabel("Indexed Price (Nov 27, 2024 = 100)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 1 - UTHR 24-Month Indexed Performance vs. Benchmarks (Spot: $597.72)", fontsize=12, fontweight="bold", pad=12)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_axes(ax)
    src = "Yahoo Finance (market_data.json), daily closing prices 2024-11-27 to 2026-11-27; UTHR SEC filings."
    finish_fig(fig, "chart_01_stock_price_performance.png", src)
    record("chart_01_stock_price_performance.png", "Page 1 Summary", "Figure 1 - UTHR 24-Month Stock Price Performance vs. Benchmarks", src)

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY2022A-FY2031E)
    # -------------------------------------------------------------------------
    revs = row_vals(ws_is, 7)
    yoy = [None] + [(revs[i] / revs[i - 1] - 1.0) * 100 for i in range(1, len(revs))]
    x = np.arange(len(ann_lbls))
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    bar_colors = [NAVY if i <= last_actual_idx else SKY for i in range(len(ann_lbls))]
    bars = ax1.bar(x, revs, width=0.58, color=bar_colors, alpha=0.92, label="Consolidated Revenue ($M)")
    ax1.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    ax1.text(last_actual_idx + 0.65, max(revs) * 1.03, "Projected [ASSUMPTION] ->", fontsize=8.5, color=SLATE, fontweight="bold")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 95, f"${revs[i]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#222222")

    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=RED, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
    for i in range(1, len(x)):
        ax2.annotate(f"{yoy[i]:+.1f}%", (x[i], yoy[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=7.5, color=RED, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(-5, 34)
    ax2.spines["top"].set_visible(False)

    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax1.set_ylabel("Consolidated Revenue ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_title("Figure 2 - UTHR Consolidated Revenue ($M) & YoY Growth (FY2022A-FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=8.5)
    src = "UTHR FY2023 & FY2025 10-K, Q3 2026 10-Q; internal Base Case model [ASSUMPTION]."
    finish_fig(fig, "chart_02_revenue_and_growth.png", src)
    record("chart_02_revenue_and_growth.png", "Financial Analysis", "Figure 2 - Consolidated Revenue & YoY Growth", src)

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Product / Commercial Franchise (Stacked Area)
    # -------------------------------------------------------------------------
    prod_series = {
        "Tyvaso DPI": row_vals(ws_rev, 6),
        "Nebulized Tyvaso (incl. IPF/PPF)": row_vals(ws_rev, 7),
        "Remodulin (incl. Remunity)": row_vals(ws_rev, 9),
        "Orenitram": row_vals(ws_rev, 10),
        "Unituxin": row_vals(ws_rev, 11),
        "Ralinepag (Risk-Adj.)": row_vals(ws_rev, 12),
        "Adcirca & Other": [a + b for a, b in zip(row_vals(ws_rev, 13), row_vals(ws_rev, 14))],
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    pal = [NAVY, BLUE, TEAL, SKY, AMBER, PURPLE, "#A5A5A5"]
    ax.stackplot(x, *prod_series.values(), labels=list(prod_series.keys()), colors=pal, alpha=0.90)
    ax.axvline(last_actual_idx + 0.5, color="#222222", ls="--", lw=1.2)
    ax.text(last_actual_idx + 0.65, max(revs) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.8, fontweight="bold", color="#222222")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(revs) * 1.12)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 - Revenue by Commercial Product Franchise (FY2022A-FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.2, ncol=2)
    clean_axes(ax)
    src = "UTHR FY2023 & FY2025 10-K (Note 13), Q3 2026 10-Q (Note 11); Base Case Revenue Model [ASSUMPTION]."
    finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", src)
    record("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis", "Figure 3 - Revenue by Product Franchise (Stacked Area)", src)

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (Stacked Bar: U.S. vs. ROW)
    # -------------------------------------------------------------------------
    us_rev = row_vals(ws_rev, 30)
    row_rev = row_vals(ws_rev, 31)
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x, us_rev, width=0.58, label="United States", color=NAVY)
    ax.bar(x, row_rev, width=0.58, bottom=us_rev, label="Rest of World (ROW)", color=AMBER)
    ax.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    ax.text(last_actual_idx + 0.65, max(revs) * 1.02, "Projected (EMA IPF Launch) ->", fontsize=8.5, color=SLATE, fontweight="bold")
    for i in range(len(x)):
        pct_row = row_rev[i] / revs[i] * 100
        ax.text(x[i], revs[i] + 90, f"ROW {pct_row:.1f}%", ha="center", va="bottom", fontsize=7.6, color="#333333", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(revs) * 1.15)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 - Revenue by Geography: United States vs. Rest of World (FY2022A-FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_axes(ax)
    src = "UTHR FY2023 & FY2025 10-K (Note 13), Q3 2026 10-Q (Note 11); Base Case Revenue Model [ASSUMPTION]."
    finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", src)
    record("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis", "Figure 4 - Revenue by Geography (Stacked Bar)", src)

    # -------------------------------------------------------------------------
    # CHART 05: Tyvaso Franchise Evolution (DPI vs. Nebulized IPF/PPF)
    # -------------------------------------------------------------------------
    dpi_v = row_vals(ws_rev, 6)
    neb_v = row_vals(ws_rev, 7)
    tot_tyv = [a + b for a, b in zip(dpi_v, neb_v)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.bar(x, dpi_v, width=0.58, label="Tyvaso DPI (PH-ILD Monopoly to 2042 + PAH)", color=NAVY)
    ax.bar(x, neb_v, width=0.58, bottom=dpi_v, label="Nebulized Tyvaso (PAH/PH-ILD + TETON IPF/PPF)", color=TEAL)
    ax.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(x[i], tot_tyv[i] + 75, f"${tot_tyv[i]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Tyvaso Franchise Revenue ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(tot_tyv) * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 5 - Total Tyvaso Franchise Trajectory: DPI + Nebulized IPF/PPF Ramp", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    clean_axes(ax)
    src = "UTHR FY2023 & FY2025 10-K, Q3 2026 10-Q; Base Case projections [ASSUMPTION]."
    finish_fig(fig, "chart_05_tyvaso_franchise_evolution.png", src)
    record("chart_05_tyvaso_franchise_evolution.png", "Products & Commercial", "Figure 5 - Tyvaso Franchise Trajectory (DPI vs. Nebulized)", src)

    # -------------------------------------------------------------------------
    # CHART 06: FY2025A Product-Level Gross Margins (Disclosed Note 13)
    # -------------------------------------------------------------------------
    p_names = ["Nebulized\nTyvaso", "Orenitram", "Unituxin", "Remodulin", "Consolidated\nFY2025A", "Tyvaso DPI", "Adcirca\n(Expiring '26)"]
    p_gms = [95.4, 94.2, 92.3, 90.6, 87.9, 83.7, 56.3]
    p_cols = [TEAL, NAVY, NAVY, NAVY, SLATE, BLUE, AMBER]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    bars = ax.bar(np.arange(len(p_names)), p_gms, width=0.58, color=p_cols)
    for b, v in zip(bars, p_gms):
        ax.text(b.get_x() + b.get_width() / 2, v + 1.4, f"{v:.1f}%", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax.set_xticks(np.arange(len(p_names)))
    ax.set_xticklabels(p_names, fontsize=8.8)
    ax.set_ylabel("FY2025A Product Gross Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 108)
    ax.set_title("Figure 6 - Disclosed Product Gross Margins: Nebulized Tyvaso IPF Mix-Shift Tailwind", fontsize=11.5, fontweight="bold", pad=12)
    clean_axes(ax)
    src = "UTHR FY2025 Form 10-K (Note 13, filed 2026-02-25). Adcirca license expires Dec 31, 2026."
    finish_fig(fig, "chart_06_product_gross_margins.png", src)
    record("chart_06_product_gross_margins.png", "Products & Commercial", "Figure 6 - Disclosed FY2025A Product-Level Gross Margins", src)

    # -------------------------------------------------------------------------
    # CHART 07: Corporate & Regulatory Milestones Timeline (1996-2027E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.5, 4.4))
    milestones = [
        (1996, "Founded by\nM. Rothblatt", 1.0),
        (2002, "Remodulin\nFDA Approval", -1.0),
        (2009, "Nebulized Tyvaso\n& Adcirca Launch", 1.0),
        (2013, "Orenitram\nApproval", -1.0),
        (2015, "Unituxin\nApproval", 1.0),
        (2018, "Ralinepag\nLicense ($800M)", -1.0),
        (2021, "PBC Conversion &\nPH-ILD Approval", 1.0),
        (2022, "Tyvaso DPI\nApproval", -1.0),
        (2024, "1st VA DPF\nFacility & $1B ASR", 1.0),
        (2025, "TETON-2 Win &\nUKidney EXPAND", -1.0),
        (2026, "TETON-1, Ralinepag,\nLiquidia Win, $525M Arena", 1.0),
        (2027, "IPF (Apr 26) &\nRalinepag PDUFAs", -1.0),
    ]
    xs = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, lw=2.2)
    for i, (yr, desc, side) in enumerate(milestones):
        col = TEAL if yr >= 2026 else NAVY
        ax.scatter([i], [0], color=col, s=55, zorder=5)
        ax.plot([i, i], [0, side * 0.55], color=col, lw=1.2)
        va = "bottom" if side > 0 else "top"
        ax.text(i, side * 0.62, f"{yr}\n{desc}", ha="center", va=va, fontsize=7.6, fontweight="bold",
                color=col, bbox=dict(boxstyle="round,pad=0.25", fc="#F5F8FC", ec=col, lw=0.7))
    ax.set_ylim(-1.45, 1.45)
    ax.set_xlim(-0.8, len(milestones) - 0.2)
    ax.axis("off")
    ax.set_title("Figure 7 - United Therapeutics Corporate, Regulatory & Organ Manufacturing Timeline (1996-2027E)", fontsize=11.5, fontweight="bold", pad=10)
    src = "UTHR FY2025 Form 10-K (Item 1) & Q3 2026 Form 10-Q (filed 2026-11-04)."
    finish_fig(fig, "chart_07_company_milestones_timeline.png", src)
    record("chart_07_company_milestones_timeline.png", "Company 101", "Figure 7 - Corporate & Regulatory Milestones Timeline", src)

    # -------------------------------------------------------------------------
    # CHART 08: Gross Margin, GAAP EBIT Margin & EBITDA Margin Evolution
    # -------------------------------------------------------------------------
    gm_s = [v * 100 for v in row_vals(ws_is, 11)]
    ebit_m = [v * 100 for v in row_vals(ws_is, 19)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 21)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, gm_s, color=NAVY, marker="s", lw=2.2, label="Gross Margin (%)")
    ax.plot(x, ebitda_m, color=TEAL, marker="o", lw=2.2, label="EBITDA Margin (%, SBC Expensed)")
    ax.plot(x, ebit_m, color=BLUE, marker="^", lw=1.8, ls="--", label="GAAP EBIT Margin (%)")
    ax.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    # Annotate FY26E dip due to $658.6M one-time Thymmune + Arena R&D
    ax.annotate("FY26E includes $658.6M\none-time Thymmune + Arena\nroyalty buyout in GAAP R&D",
                xy=(4, ebit_m[4]), xytext=(4.3, 14), fontsize=8.0, color=RED, fontweight="bold",
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    for i in [0, 3, 5, 9]:
        ax.text(x[i], gm_s[i] + 2.0, f"{gm_s[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(x[i], ebitda_m[i] + 2.2, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8, color=TEAL, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
    ax.set_ylim(10, 102)
    ax.set_title("Figure 8 - Margin Trajectory: Gross, EBITDA & GAAP EBIT Margins (FY2022A-FY2031E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax)
    src = "UTHR SEC Filings (FY2023-FY2025 10-K, Q3 2026 10-Q); Base Case Income Statement [ASSUMPTION]."
    finish_fig(fig, "chart_08_gross_and_ebit_margin_trajectory.png", src)
    record("chart_08_gross_and_ebit_margin_trajectory.png", "Financial Analysis", "Figure 8 - Gross, EBITDA & GAAP EBIT Margin Trajectory", src)

    # -------------------------------------------------------------------------
    # CHART 09: GAAP EBITDA vs. GAAP Net Income ($M)
    # -------------------------------------------------------------------------
    ebitda_v = row_vals(ws_is, 20)
    ni_v = row_vals(ws_is, 31)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    w = 0.38
    b1 = ax.bar(x - w / 2, ebitda_v, width=w, color=NAVY, label="GAAP EBITDA ($M, SBC Expensed)")
    b2 = ax.bar(x + w / 2, ni_v, width=w, color=TEAL, label="GAAP Net Income ($M)")
    ax.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(x[i] - w / 2, ebitda_v[i] + 45, f"${ebitda_v[i]:,.0f}", ha="center", fontsize=7.0, fontweight="bold", color=NAVY)
        ax.text(x[i] + w / 2, ni_v[i] + 45, f"${ni_v[i]:,.0f}", ha="center", fontsize=7.0, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(ebitda_v) * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 9 - Profitability Expansion: GAAP EBITDA & Net Income (FY2022A-FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    clean_axes(ax)
    src = "UTHR SEC Filings; Base Case Income Statement [ASSUMPTION]. FY26E NI includes +$330.4M Liquidia gain & -$658.6M IPR&D/Arena."
    finish_fig(fig, "chart_09_ebitda_and_net_income.png", src)
    record("chart_09_ebitda_and_net_income.png", "Financial Analysis", "Figure 9 - GAAP EBITDA vs. GAAP Net Income", src)

    # -------------------------------------------------------------------------
    # CHART 10: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    cfo_v = row_vals(ws_cf, 15)
    capex_v = [-v for v in row_vals(ws_cf, 16)]  # positive magnitude
    fcf_v = row_vals(ws_cf, 29)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 30)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    w = 0.27
    ax1.bar(x - w, cfo_v, width=w, color=NAVY, label="Cash from Operations (CFO)")
    ax1.bar(x, capex_v, width=w, color=AMBER, label="CapEx (incl. DPF Organ Facilities)")
    ax1.bar(x + w, fcf_v, width=w, color=TEAL, label="Levered Free Cash Flow (CFO - CapEx)")
    ax1.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=RED, marker="o", lw=1.8, markersize=4.5, label="FCF Margin (%)")
    ax2.set_ylabel("Levered FCF Margin (%)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(0, 58)
    ax2.spines["top"].set_visible(False)

    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax1.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, max(cfo_v) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Figure 10 - Cash Flow Generation: CFO, CapEx & Levered FCF (FY2022A-FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    src = "UTHR SEC Filings; Base Case Cash Flow Statement [ASSUMPTION]."
    finish_fig(fig, "chart_10_fcf_and_capex_intensity.png", src)
    record("chart_10_fcf_and_capex_intensity.png", "Financial Analysis", "Figure 10 - Cash Flow Generation (CFO, CapEx & FCF)", src)

    # -------------------------------------------------------------------------
    # CHART 11: R&D (Core vs. One-Time) & SG&A Operating Leverage (% Rev)
    # -------------------------------------------------------------------------
    rd_tot = row_vals(ws_is, 12)
    rd_1x = row_vals(ws_is, 13)
    rd_core_pct = [(t - o) / r * 100 for t, o, r in zip(rd_tot, rd_1x, revs)]
    rd_1x_pct = [o / r * 100 for o, r in zip(rd_1x, revs)]
    sga_pct = [v * 100 for v in row_vals(ws_is, 16)]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    w = 0.38
    ax.bar(x - w / 2, rd_core_pct, width=w, color=NAVY, label="Core R&D % of Rev (incl. Organ Mfg)")
    ax.bar(x - w / 2, rd_1x_pct, width=w, bottom=rd_core_pct, color=RED, label="One-Time IPR&D / Arena Royalty Buyout")
    ax.bar(x + w / 2, sga_pct, width=w, color=SKY, label="SG&A % of Rev (incl. Embedded SBC)")
    ax.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("% of Consolidated Revenue", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 48)
    ax.set_title("Figure 11 - Operating Expense Intensity & Leverage: R&D and SG&A (% of Revenue)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    clean_axes(ax)
    src = "UTHR SEC Filings; Base Case Income Statement [ASSUMPTION]. SBC strictly expensed in OpEx."
    finish_fig(fig, "chart_11_rd_and_sga_intensity.png", src)
    record("chart_11_rd_and_sga_intensity.png", "Financial Analysis", "Figure 11 - R&D and SG&A Operating Expense Intensity", src)

    # -------------------------------------------------------------------------
    # CHART 12: Cash & Marketable Securities Fortress vs. Total Gross Debt
    # -------------------------------------------------------------------------
    cash_eq = row_vals(ws_bs, 7)
    mkt_cur = row_vals(ws_bs, 8)
    mkt_nc = row_vals(ws_bs, 13)
    tot_debt = row_vals(ws_bs, 38)
    tot_liq = [a + b + c for a, b, c in zip(cash_eq, mkt_cur, mkt_nc)]
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.bar(x, cash_eq, width=0.55, color=NAVY, label="Cash & Cash Equivalents")
    ax.bar(x, mkt_cur, width=0.55, bottom=cash_eq, color=BLUE, label="Current Marketable Investments")
    ax.bar(x, mkt_nc, width=0.55, bottom=[a + b for a, b in zip(cash_eq, mkt_cur)], color=SKY, label="Non-Current Marketable Debt Securities")
    ax.plot(x, tot_debt, color=RED, marker="D", lw=2.0, markersize=6, label="Total Gross Debt ($0 from FY25A+)")
    ax.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(x[i], tot_liq[i] + 130, f"${tot_liq[i]:,.0f}", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(tot_liq) * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 12 - Balance Sheet Fortress: Total Liquidity vs. Gross Debt (FY2022A-FY2031E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    clean_axes(ax)
    src = "UTHR FY2023 & FY2025 10-K, Q3 2026 10-Q; Base Case Balance Sheet [ASSUMPTION]."
    finish_fig(fig, "chart_12_cash_fortress_and_liquidity.png", src)
    record("chart_12_cash_fortress_and_liquidity.png", "Financial Analysis", "Figure 12 - Balance Sheet Liquidity Fortress vs. Gross Debt", src)

    # -------------------------------------------------------------------------
    # CHART 13: Share Repurchases ($M) & Weighted-Average Diluted Shares (M)
    # -------------------------------------------------------------------------
    buybacks = [-v for v in row_vals(ws_cf, 21)]
    dil_sh = row_vals(ws_is, 34)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    bars = ax1.bar(x, buybacks, width=0.55, color=BLUE, alpha=0.88, label="Annual Share Repurchases ($M)")
    ax1.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    for i, b in enumerate(bars):
        if buybacks[i] > 0:
            ax1.text(b.get_x() + b.get_width() / 2, buybacks[i] + 45, f"${buybacks[i]:,.0f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="o", lw=2.2, markersize=5.5, label="Weighted-Avg Diluted Shares (M)")
    for i in range(len(x)):
        ax2.annotate(f"{dil_sh[i]:.1f}M", (x[i], dil_sh[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=7.6, color=RED, fontweight="bold")
    ax2.set_ylabel("Diluted Shares (Millions)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(34, 54)
    ax2.spines["top"].set_visible(False)

    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax1.set_ylabel("Annual Share Repurchases ($M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 2450)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Figure 13 - Capital Allocation: Aggressive ASRs & Diluted Share Count Contraction", fontsize=11.8, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    src = "UTHR FY2025 10-K, Q3 2026 10-Q (Note 9), Oct 22, 2026 Form 8-K ($2B Auth); Base Case [ASSUMPTION]."
    finish_fig(fig, "chart_13_buybacks_and_diluted_shares.png", src)
    record("chart_13_buybacks_and_diluted_shares.png", "Financial Analysis", "Figure 13 - Share Repurchases & Diluted Share Count", src)

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Consolidated Revenue Trajectories
    # -------------------------------------------------------------------------
    f_cols = [7, 8, 9, 10, 11, 12]
    f_lbls = [ws_rev.cell(5, c).value for c in f_cols]
    bear_r = [float(ws_rev.cell(52, c).value) for c in f_cols]
    base_r = [float(ws_rev.cell(64, c).value) for c in f_cols]
    bull_r = [float(ws_rev.cell(76, c).value) for c in f_cols]
    xf = np.arange(len(f_lbls))
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.fill_between(xf, bear_r, bull_r, color=SKY, alpha=0.18, label="Bear-to-Bull Range")
    ax.plot(xf, bull_r, color=TEAL, marker="^", lw=2.2, label=f"Bull Case (5Y CAGR 16.9% -> ${bull_r[-1]:,.0f}M)")
    ax.plot(xf, base_r, color=NAVY, marker="o", lw=2.5, label=f"Base Case (5Y CAGR 11.3% -> ${base_r[-1]:,.0f}M)")
    ax.plot(xf, bear_r, color=RED, marker="v", lw=2.0, ls="--", label=f"Bear Case (5Y CAGR 3.6% -> ${bear_r[-1]:,.0f}M)")
    for i in [0, 2, 5]:
        ax.text(xf[i], bull_r[i] + 130, f"${bull_r[i]:,.0f}", ha="center", fontsize=8.0, color=TEAL, fontweight="bold")
        ax.text(xf[i], base_r[i] + 120, f"${base_r[i]:,.0f}", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(xf[i], bear_r[i] - 250, f"${bear_r[i]:,.0f}", ha="center", fontsize=8.0, color=RED, fontweight="bold")
    ax.set_xticks(xf)
    ax.set_xticklabels(f_lbls, fontsize=9)
    ax.set_ylabel("Consolidated Revenue ($M)", fontsize=10, fontweight="bold")
    ax.set_ylim(2500, 7800)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 14 - Scenario Analysis: Bear / Base / Bull Revenue Projections (FY2026E-FY2031E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    clean_axes(ax)
    src = "UTHR_Financial_Model_2026-11-30.xlsx (Revenue Model & Scenarios tabs) [ASSUMPTION]."
    finish_fig(fig, "chart_14_bear_base_bull_revenue.png", src)
    record("chart_14_bear_base_bull_revenue.png", "Scenarios", "Figure 14 - Bear / Base / Bull Revenue Trajectories", src)

    # -------------------------------------------------------------------------
    # CHART 15: U.S. Addressable Patient Population Expansion (TAM)
    # -------------------------------------------------------------------------
    ind_lbls = ["Group 1 PAH\n(Commercial +\nRalinepag)", "Group 3 PH-ILD\n(Re-Monopolized\nto 2042)", "IPF\n(TETON PDUFA\nApr 26, 2027)", "PPF\n(TETON-PPF\n2H 2027)", "PH-COPD\n(SUMMIT Ph2\nOption)"]
    pats_k = [47.5, 30.0, 100.0, 200.0, 600.0]
    p_cols = [NAVY, BLUE, TEAL, SKY, LIGHT_GREY]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    bars = ax.bar(np.arange(len(ind_lbls)), pats_k, width=0.56, color=p_cols, edgecolor="#555555", lw=0.6)
    ann_txt = ["~45K-50K", ">=30K", "~100K", "~200K", "~400K-800K\n(Unrisked Option)"]
    for b, t in zip(bars, ann_txt):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 14, t, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
    ax.set_xticks(np.arange(len(ind_lbls)))
    ax.set_xticklabels(ind_lbls, fontsize=8.6)
    ax.set_ylabel("Estimated U.S. Patient Population (Thousands)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 720)
    ax.set_title("Figure 15 - Order-of-Magnitude U.S. Addressable Patient Expansion Across Indications", fontsize=11.8, fontweight="bold", pad=12)
    clean_axes(ax)
    src = "UTHR FY2025 Form 10-K (Item 1) & Q3 2026 Form 10-Q (pp. 28-30); PAH midpoint estimate [ASSUMPTION]."
    finish_fig(fig, "chart_15_tam_patient_expansion.png", src)
    record("chart_15_tam_patient_expansion.png", "Industry & Market", "Figure 15 - U.S. Addressable Patient Population Expansion", src)

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Positioning Matrix (Cardiopulmonary & IPF)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    # Qualitative analyst positioning framework [ASSUMPTION] across Breadth of Indications vs. Clinical Differentiation / Convenience
    comp_pts = [
        ("UTHR Tyvaso DPI\n(PH-ILD Monopoly + PAH)", 8.6, 8.4, 420, NAVY),
        ("UTHR Neb. Tyvaso\n(PAH/PH-ILD + IPF/PPF)", 9.2, 6.2, 340, TEAL),
        ("UTHR Ralinepag\n(Once-Daily Oral PAH)", 6.4, 8.7, 260, BLUE),
        ("Merck Winrevair\n(PAH 4th Pathway)", 5.8, 9.1, 360, RED),
        ("Liquidia Yutrepia\n(PAH Only Post-Sett.)", 4.2, 7.6, 180, AMBER),
        ("J&J Uptravi\n(BID Oral PAH)", 5.2, 6.8, 300, SLATE),
        ("Boehringer Ofev /\nJascayd (IPF/PPF)", 7.2, 7.2, 320, PURPLE),
        ("Insmed TPIP\n(Ph3 Once-Daily Inh.)", 6.8, 8.2, 170, "#8C564B"),
    ]
    for name, cx, cy, sz, col in comp_pts:
        ax.scatter([cx], [cy], s=sz, color=col, alpha=0.82, edgecolors="white", lw=1.2, zorder=4)
        dx, dy = (0.18, 0.18)
        if "Winrevair" in name: dx, dy = (-1.6, 0.25)
        if "Neb. Tyvaso" in name: dx, dy = (-1.8, -0.65)
        if "Tyvaso DPI" in name: dx, dy = (-1.9, 0.28)
        if "TPIP" in name: dx, dy = (0.2, -0.55)
        ax.text(cx + dx, cy + dy, name, fontsize=8.0, fontweight="bold", color=col)
    ax.axvline(6.5, color="#BBBBBB", ls="--", lw=0.9)
    ax.axhline(7.5, color="#BBBBBB", ls="--", lw=0.9)
    ax.set_xlim(3.0, 10.2)
    ax.set_ylim(5.0, 10.0)
    ax.set_xlabel("Indication Breadth & Legal/IP Exclusivity Score (1-10) [ASSUMPTION]", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Clinical Differentiation & Patient Convenience Score (1-10) [ASSUMPTION]", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 16 - Cardiopulmonary & IPF Competitive Positioning Matrix", fontsize=12, fontweight="bold", pad=12)
    clean_axes(ax)
    src = "Internal qualitative competitive assessment based on UTHR FY2025 10-K, Q3 2026 10-Q, and competitor disclosures [ASSUMPTION]."
    finish_fig(fig, "chart_16_competitive_positioning_matrix.png", src)
    record("chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Figure 16 - Cardiopulmonary & IPF Competitive Positioning Matrix", src)

    # -------------------------------------------------------------------------
    # CHART 17: Clinical Pipeline & Regulatory Stage Progress
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    pipe_items = [
        ("Nebulized Tyvaso — IPF (TETON-1/2)", 4.6, NAVY, "sNDA Accepted | PDUFA Apr 26, 2027"),
        ("Ralinepag XR Tablets — PAH (ADVANCE)", 4.5, BLUE, "NDA Accepted | PDUFA Jun 24, 2027*"),
        ("Nebulized Tyvaso — PPF (TETON-PPF)", 3.7, TEAL, "Ph3 Enrolled (n=754) | Data 2H 2027"),
        ("Treprostinil SMI — PAH / PH-ILD", 3.3, SKY, "Pivotal PK Ongoing (505(b)(1))"),
        ("UKidney (10-Gene) — ESRD (EXPAND)", 2.8, PURPLE, "Phaseless Ph1/2/3 Ongoing (1st Tx Q4 '25)"),
        ("UThymoKidney / UHeart — EXTEND / EXPRESS", 2.4, PURPLE, "FDA INDs Cleared (Aug '25 / May '26)"),
        ("miroliverELAP — Acute Liver Failure", 2.3, GREEN, "Ph1 Met Endpoint (Jan '26) | RMAT"),
        ("Treprostinil SMI — PH-COPD (SUMMIT)", 1.9, AMBER, "Ph2 IND Cleared (Oct '26)"),
        ("Tyvaso DPI — IPF / PPF", 1.5, SLATE, "Ph3 IND Preparation"),
    ]
    y_p = np.arange(len(pipe_items))[::-1]
    for yi, (lbl, stg, col, note) in zip(y_p, pipe_items):
        ax.barh(yi, stg, height=0.58, color=col, alpha=0.88)
        ax.text(stg + 0.08, yi, note, va="center", ha="left", fontsize=8.0, fontweight="bold", color="#222222")
    ax.set_yticks(y_p)
    ax.set_yticklabels([p[0] for p in pipe_items], fontsize=8.5, fontweight="bold")
    ax.set_xticks([1, 2, 3, 4, 5])
    ax.set_xticklabels(["Pre-IND", "Phase 1/2", "Phase 3 / Pivotal", "NDA / sNDA Review", "Approved"], fontsize=8.5)
    ax.set_xlim(0, 7.1)
    ax.set_title("Figure 17 - United Therapeutics Cardiopulmonary & Organ Manufacturing Pipeline Status", fontsize=11.8, fontweight="bold", pad=12)
    clean_axes(ax)
    src = "UTHR Q3 2026 Form 10-Q (pp. 28-32, filed 2026-11-04). *Ralinepag subject to ScinoPharm cGMP OAI review."
    finish_fig(fig, "chart_17_clinical_pipeline_catalysts.png", src)
    record("chart_17_clinical_pipeline_catalysts.png", "Products & Pipeline", "Figure 17 - Cardiopulmonary & Organ Manufacturing Pipeline Status", src)

    # -------------------------------------------------------------------------
    # CHART 18: Distributor Concentration & Major Beneficial Ownership (2-Panel)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    # Panel A: FY2025 Distributor Concentration (10-K Note 13)
    d_lbls = ["Accredo Health\n(Cigna/Evernorth)", "CVS Specialty\n(Caremark)", "All Other U.S.\n& ROW"]
    d_vals = [51, 36, 13]
    ax1.pie(d_vals, labels=d_lbls, autopct="%1.0f%%", startangle=140, colors=[NAVY, BLUE, LIGHT_GREY],
            textprops={"fontsize": 8.5, "fontweight": "bold"}, wedgeprops={"edgecolor": "white", "lw": 1.2})
    ax1.set_title("FY2025 Revenue by Distributor", fontsize=10.5, fontweight="bold")

    # Panel B: Beneficial Ownership (2026 DEF 14A, April 10, 2026)
    o_lbls = ["BlackRock", "Avoro Capital", "M. Rothblatt\n(CEO/Founder)", "Wellington", "Other Insiders\n(15 Execs/Dir.)"]
    o_vals = [12.5, 6.8, 6.5, 5.8, 2.1]
    bars = ax2.barh(np.arange(len(o_lbls))[::-1], o_vals, height=0.55, color=[NAVY, BLUE, TEAL, SKY, AMBER])
    for b, v in zip(bars, o_vals):
        ax2.text(v + 0.3, b.get_y() + b.get_height() / 2, f"{v:.1f}%", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(np.arange(len(o_lbls))[::-1])
    ax2.set_yticklabels(o_lbls, fontsize=8.5)
    ax2.set_xlim(0, 15.5)
    ax2.set_xlabel("% of Outstanding Shares", fontsize=9, fontweight="bold")
    ax2.set_title("Major Holders & Insider Ownership", fontsize=10.5, fontweight="bold")
    clean_axes(ax2)
    fig.suptitle("Figure 18 - Channel Concentration (FY2025 10-K) & Ownership Structure (2026 DEF 14A)", fontsize=11.5, fontweight="bold", y=0.98)
    src = "UTHR FY2025 Form 10-K (Note 13) & 2026 DEF 14A Proxy Statement (as of April 10, 2026)."
    finish_fig(fig, "chart_18_distributor_and_ownership.png", src)
    record("chart_18_distributor_and_ownership.png", "Company 101 & Governance", "Figure 18 - Distributor Concentration & Beneficial Ownership", src)

    # -------------------------------------------------------------------------
    # CHART 19: GAAP Diluted EPS Trajectory (FY2022A-FY2031E) + Bear/Bull Ends
    # -------------------------------------------------------------------------
    eps_v = row_vals(ws_is, 36)
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    bars = ax.bar(x, eps_v, width=0.56, color=[NAVY if i <= last_actual_idx else TEAL for i in range(len(x))])
    ax.axvline(last_actual_idx + 0.5, color=SLATE, ls="--", lw=1.1)
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width() / 2, eps_v[i] + 1.1, f"${eps_v[i]:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.annotate("FY26E GAAP EPS reflects\n-$658.6M IPR&D/Arena &\n+$330.4M Liquidia gain",
                xy=(4, eps_v[4]), xytext=(2.6, 44), fontsize=7.8, color=RED, fontweight="bold",
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right", fontsize=8.5)
    ax.set_ylabel("GAAP Diluted EPS ($/share)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(eps_v) * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 19 - GAAP Diluted EPS Compounding Driven by IPF Ramp & Share Buybacks", fontsize=11.8, fontweight="bold", pad=12)
    clean_axes(ax)
    src = "UTHR SEC Filings; Base Case Income Statement [ASSUMPTION]. SBC strictly expensed."
    finish_fig(fig, "chart_19_diluted_eps_trajectory.png", src)
    record("chart_19_diluted_eps_trajectory.png", "Financial Analysis", "Figure 19 - GAAP Diluted EPS Trajectory (FY2022A-FY2031E)", src)

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth g)
    # -------------------------------------------------------------------------
    wacc_ax = [float(ws_dc.cell(r, 2).value) * 100 for r in range(73, 78)]
    g_ax = [float(ws_dc.cell(72, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dc.cell(r, c).value) for c in range(3, 8)] for r in range(73, 78)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])

    fig, ax = plt.subplots(figsize=(8.0, 5.2))
    sns.heatmap(
        df_hm,
        annot=True,
        fmt=".2f",  # float-safe formatting (NEVER fmt='d'!)
        cmap="RdYlGn",
        center=597.72,  # color neutral centered on spot price $597.72!
        cbar_kws={"label": "Implied Share Price ($/sh)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"size": 9.5, "weight": "bold"},
        ax=ax,
    )
    # Highlight Base center cell (row 2, col 2) with crisp dark navy box
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 - DCF Sensitivity Analysis: Implied Share Price ($/sh) [Base: $705.21]", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    src = "UTHR_Financial_Model_2026-11-30.xlsx (DCF tab, live SUMPRODUCT 5x5 grid); color pivot at spot $597.72 [ASSUMPTION]."
    finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", src)
    record("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis", "Figure 20 - DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth)", src)

    # -------------------------------------------------------------------------
    # CHART 29: DCF Value Bridge Waterfall (PV UFCF -> PV TV -> EV -> Equity)
    # -------------------------------------------------------------------------
    pv_u = float(ws_dc["C47"].value)
    pv_t = float(ws_dc["C48"].value)
    ev_v = float(ws_dc["C49"].value)
    cash_v = float(ws_dc["C53"].value)
    eq_v = float(ws_dc["C55"].value)
    sh_d = float(ws_dc["C56"].value)
    px_d = float(ws_dc["C57"].value)

    wf_lbls = ["PV of Explicit\nUFCFs (FY27-31E)", "PV of Terminal\nValue (79.6% EV)", "Implied\nEnterprise Value", "Plus: Net Cash &\nMkt Securities", "Implied\nEquity Value"]
    wf_vals = [pv_u, pv_t, ev_v, cash_v, eq_v]
    wf_bots = [0, pv_u, 0, ev_v, 0]
    wf_cols = [BLUE, SKY, NAVY, TEAL, GREEN]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    for i in range(len(wf_lbls)):
        ax.bar(i, wf_vals[i], bottom=wf_bots[i], width=0.56, color=wf_cols[i], edgecolor="white", lw=1.0)
        top = wf_bots[i] + wf_vals[i]
        per_sh = wf_vals[i] / sh_d
        ax.text(i, top + 550, f"${wf_vals[i]:,.0f}M\n(${per_sh:.2f}/sh)", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#222222")
    ax.set_xticks(np.arange(len(wf_lbls)))
    ax.set_xticklabels(wf_lbls, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("Valuation ($ Millions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, eq_v * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title(f"Figure 21 - Base Case DCF Enterprise-to-Equity Value Bridge (${px_d:.2f}/sh on {sh_d:.2f}M Shares)", fontsize=11.5, fontweight="bold", pad=12)
    clean_axes(ax)
    src = "UTHR_Financial_Model_2026-11-30.xlsx (DCF tab); Q3 2026 10-Q cash & shares [ASSUMPTION]."
    finish_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", src)
    record("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "Figure 21 - DCF Enterprise-to-Equity Value Bridge Waterfall", src)

    # -------------------------------------------------------------------------
    # CHART 30: Comparable Companies Scatter (EBITDA Margin vs. EV/EBITDA)
    # -------------------------------------------------------------------------
    p_tks, p_ebm, p_ev_eb = [], [], []
    for r in range(6, 15):
        nm = ws_co.cell(r, 1).value
        tk = nm.split("(")[-1].replace(")", "")
        p_tks.append(tk)
        p_ebm.append(float(ws_co.cell(r, 12).value) * 100)
        p_ev_eb.append(float(ws_co.cell(r, 14).value))
    uthr_ebm_ltm = float(ws_co["L22"].value) * 100
    uthr_ev_ltm = float(ws_co["N22"].value)
    uthr_ebm_27 = float(ws_co["L23"].value) * 100
    uthr_ev_27 = float(ws_co["N23"].value)

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.scatter(p_ebm, p_ev_eb, s=90, color=BLUE, alpha=0.85, label="Biopharma Peers (LTM)", zorder=4)
    for tk, xm, ym in zip(p_tks, p_ebm, p_ev_eb):
        ax.annotate(tk, (xm, ym), textcoords="offset points", xytext=(6, 4), fontsize=8.5, fontweight="bold", color="#333333")
    ax.scatter([uthr_ebm_ltm], [uthr_ev_ltm], s=140, color=AMBER, marker="D", zorder=5, label=f"UTHR LTM Q3 26A ({uthr_ev_ltm:.1f}x)")
    ax.scatter([uthr_ebm_27], [uthr_ev_27], s=180, color=RED, marker="*", zorder=6, label=f"UTHR FY2027E Base ({uthr_ev_27:.1f}x)")
    ax.annotate("UTHR (LTM)", (uthr_ebm_ltm, uthr_ev_ltm), textcoords="offset points", xytext=(-45, 9), fontsize=8.5, fontweight="bold", color=AMBER)
    ax.annotate("UTHR (FY27E)\nUndervalued!", (uthr_ebm_27, uthr_ev_27), textcoords="offset points", xytext=(-45, -24), fontsize=8.5, fontweight="bold", color=RED)

    med_eb = float(ws_co["N18"].value)
    ax.axhline(med_eb, color=SLATE, ls="--", lw=1.0, label=f"Peer Median EV/EBITDA ({med_eb:.1f}x)")
    ax.set_xlabel("EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_xlim(16, 54)
    ax.set_ylim(8, 30)
    ax.set_title("Figure 22 - Peer Valuation Positioning: EBITDA Margin vs. EV/EBITDA Multiple", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    clean_axes(ax)
    src = "UTHR_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance 2026-11-27 close."
    finish_fig(fig, "chart_30_comps_margin_vs_multiple_scatter.png", src)
    record("chart_30_comps_margin_vs_multiple_scatter.png", "Valuation Analysis", "Figure 22 - Comps Scatter: EBITDA Margin vs. EV/EBITDA", src)

    # -------------------------------------------------------------------------
    # CHART 31: Peer Group Valuation Multiples Comparison (EV/EBITDA & Fwd P/E)
    # -------------------------------------------------------------------------
    p_fpe = [float(ws_co.cell(r, 15).value) for r in range(6, 15)]
    all_tks = p_tks + ["UTHR\n(FY27E)"]
    all_ev_eb = p_ev_eb + [uthr_ev_27]
    all_fpe = p_fpe + [float(ws_co["O23"].value)]
    # Sort by EV/EBITDA descending
    order = np.argsort(all_ev_eb)[::-1]
    s_tks = [all_tks[i] for i in order]
    s_ev = [all_ev_eb[i] for i in order]
    s_pe = [all_fpe[i] for i in order]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xp = np.arange(len(s_tks))
    w = 0.38
    c_ev = [RED if "UTHR" in t else NAVY for t in s_tks]
    c_pe = [AMBER if "UTHR" in t else SKY for t in s_tks]
    ax.bar(xp - w / 2, s_ev, width=w, color=c_ev, label="EV / EBITDA (x)")
    ax.bar(xp + w / 2, s_pe, width=w, color=c_pe, label="Forward P/E (x)")
    ax.axhline(med_eb, color=NAVY, ls="--", lw=1.0, label=f"Peer Median EV/EBITDA ({med_eb:.1f}x)")
    ax.axhline(float(ws_co["O18"].value), color=SKY, ls=":", lw=1.2, label=f"Peer Median Fwd P/E ({float(ws_co['O18'].value):.1f}x)")
    for i in range(len(xp)):
        ax.text(xp[i] - w / 2, s_ev[i] + 0.4, f"{s_ev[i]:.1f}x", ha="center", fontsize=7.4, fontweight="bold")
        ax.text(xp[i] + w / 2, s_pe[i] + 0.4, f"{s_pe[i]:.1f}x", ha="center", fontsize=7.4, fontweight="bold")
    ax.set_xticks(xp)
    ax.set_xticklabels(s_tks, fontsize=8.5, fontweight="bold")
    ax.set_ylabel("Valuation Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 31)
    ax.set_title("Figure 23 - Biopharmaceutical Peer Multiples: EV/EBITDA & Forward P/E vs. UTHR", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    clean_axes(ax)
    src = "UTHR_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance 2026-11-27 close."
    finish_fig(fig, "chart_31_peer_multiples_comparison.png", src)
    record("chart_31_peer_multiples_comparison.png", "Valuation Analysis", "Figure 23 - Peer Valuation Multiples Comparison", src)

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field (Horizontal Range Bars)
    # -------------------------------------------------------------------------
    spot_px = float(ws_va["B7"].value)
    tgt_px = float(ws_va["B18"].value)
    ff_rows = [
        ("DCF — Perpetuity Growth\n(60% Wt | ±50bps WACC & g)", float(ws_va["B24"].value), float(ws_va["C24"].value), float(ws_va["D24"].value), NAVY),
        ("Trading Comps — FY27E EV/EBITDA\n(40% Wt | 15.3x–19.4x)", float(ws_va["B25"].value), float(ws_va["C25"].value), float(ws_va["D25"].value), TEAL),
        ("DCF — Exit Multiple Cross-Check\n(0% Wt | 12.5x–14.5x FY31E)", float(ws_va["B26"].value), float(ws_va["C26"].value), float(ws_va["D26"].value), BLUE),
        ("Comps — Forward P/E Ex-Cash\n(0% Wt | Cross-Check)", float(ws_va["B27"].value), float(ws_va["C27"].value), float(ws_va["D27"].value), SKY),
        ("Scenario Range (Bear – Bull)\n(Prob-Wtd EV: $712.97)", 425.79, 705.21, 1023.44, PURPLE),
        ("52-Week Trading Range\n(Ref. as of 2026-11-27)", float(ws_va["B28"].value), spot_px, float(ws_va["D28"].value), SLATE),
    ]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    y_pos = np.arange(len(ff_rows))[::-1]
    for yi, (lbl, lo, mid, hi, col) in zip(y_pos, ff_rows):
        ax.barh(yi, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor="white", lw=0.8)
        ax.plot([mid], [yi], marker="D", color="white", markeredgecolor="#111111", markersize=6, zorder=5)
        ax.text(lo - 10, yi, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#222222")
        ax.text(hi + 10, yi, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#222222")

    ax.axvline(spot_px, color=RED, ls="--", lw=1.9, label=f"Spot Price (2026-11-27): ${spot_px:.2f}", zorder=6)
    ax.axvline(tgt_px, color="#000000", ls="-", lw=2.1, label=f"12M Target Price (BUY): ${tgt_px:.2f} (+17.9%)", zorder=6)
    ax.set_xlim(330, 1140)
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($/share)", fontsize=10, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 24 - United Therapeutics (UTHR) Valuation Football Field Summary", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    src = "UTHR_Financial_Model_2026-11-30.xlsx (Valuation Summary, DCF, Comps, Scenarios); Yahoo Finance 2026-11-27."
    finish_fig(fig, "chart_32_valuation_football_field.png", src)
    record("chart_32_valuation_football_field.png", "Valuation Analysis", "Figure 24 - Valuation Football Field Summary", src)

    # -------------------------------------------------------------------------
    # WRITE chart_index.txt & VERIFY ALL 24 PNGs
    # -------------------------------------------------------------------------
    idx_lines = [
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — CHART INDEX",
        "Date Stamp: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Generated Charts: {len(chart_log)}",
        "=" * 90,
        "",
    ]
    for i, (fname, sec, title, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fname
        im = Image.open(p)
        kb = p.stat().st_size / 1024.0
        assert im.size[0] >= 1200 and kb >= 35.0, f"Chart {fname} failed QA: {im.size}, {kb:.1f}KB"
        idx_lines.append(f"{i:02d}. {fname}")
        idx_lines.append(f"    Title:   {title}")
        idx_lines.append(f"    Section: {sec}")
        idx_lines.append(f"    Size:    {im.size[0]}x{im.size[1]} px ({kb:.1f} KB)")
        idx_lines.append(f"    Source:  {src}")
        idx_lines.append("")

    idx_lines += [
        "=" * 90,
        "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Customer Acquisition / SaaS Cohort Retention (chart_19/20): Not applicable; UTHR is a specialty rare-disease biopharma selling via two specialty pharmacy distributors (Accredo 51%, CVS Specialty 36%) and does not disclose patient-cohort LTV/CAC.",
        "- Debt Maturity Schedule (chart_26): Not applicable; UTHR carries $0.0M total gross debt as of Q3 2026 (its $2.5B 2025 Credit Agreement extended to April 2031 is completely undrawn).",
        "- Precedent M&A Transactions Chart: Omitted as standalone chart; M&A is not an active thesis catalyst under UTHR's Delaware PBC structure.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"Successfully generated and verified {len(chart_log)} institutional 300-DPI PNG charts + chart_index.txt!")


if __name__ == "__main__":
    main()
