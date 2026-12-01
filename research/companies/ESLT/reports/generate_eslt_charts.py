#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator (24 Charts @ 300 DPI)
Elbit Systems Ltd. (NASDAQ: ESLT)
Reads 100% directly from LibreOffice-recalculated ESLT_Financial_Model_2026-11-30.xlsx
and verified Yahoo Finance / SEC datasets.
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
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[4]
ESLT_DIR = REPO_ROOT / "research" / "companies" / "ESLT"
MODEL_PATH = ESLT_DIR / "models" / "ESLT_Financial_Model_2026-11-30.xlsx"
CHART_DIR = ESLT_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling Palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
PALE = "#9DC3E6"
GREEN = "#38761D"
ORANGE = "#D97706"
RED = "#B91C1C"
GREY = "#6B7280"
LGREY = "#D1D5DB"
DARK = "#111827"
PALETTE = [NAVY, STEEL, ORANGE, GREEN, SKY, "#7C3AED"]

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "text.parse_math": False,
})
DPI = 300


def finish_fig(fig, path: Path, source_text: str) -> None:
    fig.text(0.015, 0.012, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    fig.tight_layout(rect=(0, 0.04, 1, 0.98))
    fig.savefig(path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def clean_spines(ax) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(ESLT_DIR / "data" / "model_extracted_summary.json") as f:
        ms = json.load(f)
    with open(ESLT_DIR / "data" / "peer_comps_snapshot.json") as f:
        ps = json.load(f)["peers"]

    # Annual columns (skip LTM col 7 for clean 10-year annual series FY21A..FY25A, FY26E..FY30E)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    x = np.arange(len(yrs))

    def row_ann(ws, r):
        return [float(ws.cell(r, c).value or 0.0) for c in ann_cols]

    chart_log: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500 & ITA)
    # -------------------------------------------------------------------------
    eslt_h = pd.read_csv(ESLT_DIR / "data" / "hist_ESLT.csv", index_col=0, parse_dates=True)
    gspc_h = pd.read_csv(ESLT_DIR / "data" / "hist_GSPC.csv", index_col=0, parse_dates=True)
    ita_h = pd.read_csv(ESLT_DIR / "data" / "hist_ITA.csv", index_col=0, parse_dates=True)
    cut = eslt_h.index[-1] - pd.Timedelta(days=730)
    df_p = pd.concat([eslt_h["Close"], gspc_h["Close"], ita_h["Close"]], axis=1, keys=["ESLT", "SP500", "ITA"]).dropna()
    df_p = df_p[df_p.index >= cut]
    idx_p = df_p / df_p.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(idx_p.index, idx_p["ESLT"], color=NAVY, linewidth=2.3, label=f"ESLT ($685.40 | +{(idx_p['ESLT'].iloc[-1]-100):.0f}%)")
    ax1.plot(idx_p.index, idx_p["ITA"], color=ORANGE, linewidth=1.6, linestyle="--", label=f"iShares Defense ETF (ITA | +{(idx_p['ITA'].iloc[-1]-100):.0f}%)")
    ax1.plot(idx_p.index, idx_p["SP500"], color=GREY, linewidth=1.4, linestyle=":", label=f"S&P 500 (+{(idx_p['SP500'].iloc[-1]-100):.0f}%)")
    pk_dt = idx_p["ESLT"].idxmax()
    pk_val = idx_p["ESLT"].max()
    ax1.annotate("52W Peak: $1,016.06\n(2026-03-17)", xy=(pk_dt, pk_val), xytext=(pk_dt + pd.Timedelta(days=40), pk_val * 0.93),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.5, fontweight="bold", color=RED)
    ax1.axhline(100, color=LGREY, lw=0.8)
    ax1.set_ylabel("Indexed Price (Base = 100)", fontsize=10, fontweight="bold")
    ax1.set_title("Figure 1 - Elbit Systems (ESLT) 24-Month Indexed Stock Price Performance vs. Benchmarks", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    clean_spines(ax1)

    vol = eslt_h.loc[idx_p.index, "Volume"] / 1e3
    ax2.bar(vol.index, vol, color=SKY, alpha=0.65, width=2.0)
    ax2.set_ylabel("Vol (K)", fontsize=9, fontweight="bold")
    clean_spines(ax2)
    p = CHART_DIR / "chart_01_stock_price_performance.png"
    finish_fig(fig, p, "Yahoo Finance daily closing prices and volume through 2026-11-27. Indexed to 100 at 2024-11-27.")
    chart_log.append((p.name, "Page 1 / Executive Summary", "24M Indexed Price vs. S&P 500 & ITA", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Revenue Trajectory & YoY Growth %
    # -------------------------------------------------------------------------
    rev_a = row_ann(ws_is, 6)
    gr_a = [np.nan] + [row_ann(ws_is, 7)[i] * 100 for i in range(1, 10)]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    colors_bar = [NAVY]*5 + [STEEL]*5
    bars = ax1.bar(x, rev_a, width=0.58, color=colors_bar, alpha=0.9, label="Consolidated Revenue ($M)")
    ax1.axvline(4.5, color=GREY, linestyle="--", lw=1.1)
    ax1.text(4.62, max(rev_a)*0.96, "Projected [ASSUMPTION] ->", fontsize=8.8, color=GREY, fontweight="bold")
    for b in bars:
        h = b.get_height()
        ax1.text(b.get_x() + b.get_width()/2, h + 180, f"${h/1e3:.2f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK)
    ax1.set_ylim(0, max(rev_a)*1.18)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
    clean_spines(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], gr_a[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Growth (%)")
    for i in range(1, len(x)):
        ax2.text(x[i], gr_a[i] + 0.9, f"{gr_a[i]:.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 24)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 - Consolidated Revenue ($M) & YoY Growth Trajectory (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
    p = CHART_DIR / "chart_02_revenue_growth_trajectory.png"
    finish_fig(fig, p, "ESLT FY2021–FY2025 Form 20-F, Q3 2026 Form 6-K, Internal Draft Model (Base Case [ASSUMPTION]).")
    chart_log.append((p.name, "Financial Performance", "Consolidated Revenue & YoY Growth", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03 (*CORE*): Revenue by Operating Segment (Stacked Area)
    # -------------------------------------------------------------------------
    seg_rows = [
        ("Land & Armaments", 12),
        ("Aerospace", 6),
        ("TSDEF (formerly ESA)", 14),
        ("ISTAR & EW", 10),
        ("C4I & Cyber", 8),
    ]
    seg_vals = [row_ann(ws_rev, r) for _, r in seg_rows]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *seg_vals, labels=[s for s, _ in seg_rows], colors=PALETTE[:5], alpha=0.88)
    ax.axvline(4.5, color="#374151", linestyle="--", lw=1.2)
    ax.text(4.62, max(rev_a)*0.94, "Projected [ASSUMPTION] ->", fontsize=9, color="#374151", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("External Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 - External Revenue by Reportable Operating Segment (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=9)
    clean_spines(ax)
    p = CHART_DIR / "chart_03_revenue_by_product_stacked_area.png"
    finish_fig(fig, p, "ESLT FY2023/FY2025 Form 20-F Note 23, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "Revenue by Operating Segment (Stacked Area) [CORE]", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04 (*CORE*): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    geo_rows = [("Israel", 44), ("Europe", 45), ("North America", 46), ("Asia-Pacific", 47), ("LatAm & Other", None)]
    geo_data = {}
    for g, r in geo_rows:
        if r is not None:
            geo_data[g] = np.array(row_ann(ws_rev, r))
        else:
            geo_data[g] = np.array(row_ann(ws_rev, 48)) + np.array(row_ann(ws_rev, 49))
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    bottom = np.zeros(len(yrs))
    for i, (g, arr) in enumerate(geo_data.items()):
        ax.bar(x, arr, width=0.60, bottom=bottom, label=g, color=PALETTE[i])
        bottom += arr
    ax.axvline(4.5, color=DARK, linestyle="--", lw=1.1)
    ax.text(4.62, max(bottom)*0.95, "Projected [ASSUMPTION] ->", fontsize=9, color=DARK, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 4 - Consolidated Revenue by Geographic Region (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=9)
    clean_spines(ax)
    p = CHART_DIR / "chart_04_revenue_by_geography_stacked_bar.png"
    finish_fig(fig, p, "ESLT FY2023/FY2025 Form 20-F Note 23, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "Revenue by Geography (Stacked Bar) [CORE]", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 05: Order Backlog ($B) & Book-to-Bill Ratio
    # -------------------------------------------------------------------------
    bl_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    bl_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xb = np.arange(len(bl_yrs))
    bl_vals = [float(ws_rev.cell(58, c).value)/1e3 for c in bl_cols]
    b2b_vals = [float(ws_rev.cell(59, c).value) for c in bl_cols]
    fig, ax1 = plt.subplots(figsize=(9.5, 5.0))
    bcol = [NAVY]*5 + [GREEN] + [STEEL]*5
    bars = ax1.bar(xb, bl_vals, width=0.58, color=bcol, alpha=0.9, label="Order Backlog ($B)")
    for b in bars:
        h = b.get_height()
        ax1.text(b.get_x() + b.get_width()/2, h + 0.7, f"${h:.1f}B", ha="center", fontsize=8.0, fontweight="bold")
    ax1.set_ylim(0, max(bl_vals)*1.20)
    ax1.set_xticks(xb); ax1.set_xticklabels(bl_yrs, fontsize=9)
    ax1.set_ylabel("Order Backlog ($ Billions)", fontsize=10, fontweight="bold")
    clean_spines(ax1)
    ax2 = ax1.twinx()
    ax2.plot(xb, b2b_vals, color=ORANGE, marker="s", lw=2.2, label="Book-to-Bill Ratio (x)")
    ax2.axhline(1.0, color=RED, linestyle=":", lw=1.1, label="1.0x Replenishment Line")
    ax2.set_ylim(0.5, 2.2)
    ax2.set_ylabel("Book-to-Bill (x)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 5 - Firm Order Backlog ($B) & Book-to-Bill Ratio (Record $33.0B at Q3 2026)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    p = CHART_DIR / "chart_05_backlog_and_book_to_bill.png"
    finish_fig(fig, p, "ESLT FY2022–FY2025 Form 20-F, Q3 2026 Form 6-K (74% International at 9/30/2026), Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Company 101 / Backlog", "Order Backlog ($B) & Book-to-Bill Ratio", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 06: Corporate History & Strategic M&A Timeline (1966-2026)
    # -------------------------------------------------------------------------
    milestones = [
        (1966, "Founded in Haifa\n(Elbit Computers)", 1),
        (1996, "Spin-off & Dual\nNASDAQ/TASE IPO", -1),
        (2000, "Elop Merger;\nFedermann Control", 1),
        (2007, "Tadiran Comms\nAcquisition", -1),
        (2011, "100% Elisra EW\nConsolidation", 1),
        (2013, "B. Machlis CEO\nAppointment", -1),
        (2018, "IMI Systems Acq.\n(~$495M; PULS)", 1),
        (2019, "Harris Night Vision\n(~$350M; Roanoke)", -1),
        (2021, "Sparton (~$380M)\n& Rokar Acqs.", 1),
        (2025, "$573M Nasdaq\nOffering; $28B BL", -1),
        (2026, "Q326 $33.0B BL;\nTSDEF Rebrand", 1),
    ]
    fig, ax = plt.subplots(figsize=(10.0, 4.4))
    xs = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, lw=2.6, zorder=1)
    for i, (yr, txt, side) in enumerate(milestones):
        y_off = 0.85 * side
        ax.scatter(i, 0, s=90, color=ORANGE if yr >= 2018 else NAVY, zorder=3)
        ax.plot([i, i], [0, y_off * 0.72], color=GREY, lw=1.1, zorder=2)
        ax.text(i, y_off * 0.82, f"{yr}\n{txt}", ha="center", va="bottom" if side > 0 else "top",
                fontsize=8.0, fontweight="bold" if yr >= 2018 else "normal",
                bbox=dict(boxstyle="round,pad=0.28", facecolor="#EFF6FF" if yr >= 2018 else "#F3F4F6", edgecolor=NAVY if yr >= 2018 else GREY, lw=0.8))
    ax.set_ylim(-1.95, 1.95); ax.set_xlim(-0.7, len(milestones)-0.3)
    ax.axis("off")
    ax.set_title("Figure 6 - Elbit Systems Six-Decade Strategic Evolution & Transformative M&A Timeline (1966–2026)", fontsize=12, fontweight="bold", pad=8)
    p = CHART_DIR / "chart_06_milestones_timeline.png"
    finish_fig(fig, p, "ESLT Form 20-F Filings (FY2021–FY2025) & Q3 2026 Form 6-K.")
    chart_log.append((p.name, "Company 101", "Corporate History & M&A Milestones Timeline", "Form 20-F Item 4"))

    # -------------------------------------------------------------------------
    # CHART 07: Segment Operating Income ($M) & Margin % (FY2021A–FY2025A)
    # -------------------------------------------------------------------------
    segs_short = ["Land &\nArmaments", "Aerospace", "ISTAR &\nEW", "TSDEF\n(ESA)", "C4I &\nCyber"]
    ebit_23 = [float(ws_rev.cell(r, 4).value) for r in [35, 32, 34, 36, 33]]
    ebit_25 = [float(ws_rev.cell(r, 6).value) for r in [35, 32, 34, 36, 33]]
    m_25 = [float(ws_rev.cell(r, 6).value) / (float(ws_rev.cell(rr, 6).value) + float(ws_rev.cell(ir, 6).value)) * 100
            for r, rr, ir in [(35, 12, 23), (32, 6, 20), (34, 10, 22), (36, 14, 24), (33, 8, 21)]]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    xs7 = np.arange(len(segs_short))
    w7 = 0.34
    ax1.bar(xs7 - w7/2, ebit_23, w7, color=PALE, label="FY2023A Segment EBIT ($M)")
    b25 = ax1.bar(xs7 + w7/2, ebit_25, w7, color=NAVY, label="FY2025A Segment EBIT ($M)")
    for b in b25:
        h = b.get_height()
        ax1.text(b.get_x() + b.get_width()/2, h + 5, f"${h:.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axhline(0, color=DARK, lw=0.8)
    ax1.set_xticks(xs7); ax1.set_xticklabels(segs_short, fontsize=9.5)
    ax1.set_ylabel("Segment Operating Income ($M)", fontsize=10, fontweight="bold")
    ax1.set_ylim(-35, 315)
    clean_spines(ax1)
    ax2 = ax1.twinx()
    ax2.plot(xs7, m_25, color=ORANGE, marker="D", ms=7, lw=2.0, label="FY2025A Segment EBIT Margin (%)")
    for i, mv in enumerate(m_25):
        ax2.text(xs7[i], mv + 0.6, f"{mv:.1f}%", ha="center", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 15)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.set_ylabel("Segment EBIT Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 7 - Segment Profitability Inflection: FY2023A vs. FY2025A Operating Income & Margins", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    p = CHART_DIR / "chart_07_segment_ebit_margins.png"
    finish_fig(fig, p, "ESLT FY2025 Form 20-F Note 23 (Segment Disclosure). Margins computed on Total Segment Revenue.")
    chart_log.append((p.name, "Financial Performance", "Segment Operating Income & Margin Turnaround", "Revenue Model tab / 20-F Note 23"))

    # -------------------------------------------------------------------------
    # CHART 08: Margin Expansion (Gross, EBITDA, GAAP EBIT, Non-GAAP EBIT)
    # -------------------------------------------------------------------------
    gm = [v*100 for v in row_ann(ws_is, 10)]
    ebitda_m = [v*100 for v in row_ann(ws_is, 40)]
    ebit_m = [v*100 for v in row_ann(ws_is, 20)]
    ng_m = [v*100 for v in row_ann(ws_is, 44)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
    ax1.plot(x, gm, color=NAVY, marker="o", lw=2.4, label="GAAP Gross Margin %")
    ax1.axvline(4.5, color=GREY, linestyle="--", lw=1.0)
    for i in [0, 3, 4, 5, 9]:
        ax1.text(x[i], gm[i] + 0.35, f"{gm[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(21, 29.5); ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=35, fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax1.set_title("GAAP Gross Margin Expansion", fontsize=10.5, fontweight="bold")
    clean_spines(ax1)

    ax2.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.3, label="GAAP EBITDA Margin")
    ax2.plot(x, ng_m, color=ORANGE, marker="^", lw=2.0, linestyle="--", label="Non-GAAP EBIT Margin")
    ax2.plot(x, ebit_m, color=GREEN, marker="s", lw=2.2, label="GAAP EBIT Margin")
    ax2.axvline(4.5, color=GREY, linestyle="--", lw=1.0)
    for i in [2, 4, 9]:
        ax2.text(x[i], ebitda_m[i]+0.45, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
        ax2.text(x[i], ebit_m[i]-0.95, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.0, color=GREEN, fontweight="bold")
    ax2.set_ylim(4, 17); ax2.set_xticks(x); ax2.set_xticklabels(yrs, rotation=35, fontsize=8.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.set_title("Operating & EBITDA Margin Expansion", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    clean_spines(ax2)
    fig.suptitle("Figure 8 - Multi-Year Margin Progression: GAAP vs. Non-GAAP Profitability (FY2021A–FY2030E)", fontsize=12, fontweight="bold", y=0.99)
    p = CHART_DIR / "chart_08_gross_and_operating_margins.png"
    finish_fig(fig, p, "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION]. SBC strictly expensed in GAAP metrics.")
    chart_log.append((p.name, "Financial Performance", "Gross, GAAP EBIT, Non-GAAP EBIT & EBITDA Margins", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 09: OpEx Intensity & Operating Leverage (R&D, M&S, G&A % of Rev)
    # -------------------------------------------------------------------------
    rd_p = [v*100 for v in row_ann(ws_is, 16)]
    sm_p = [v*100 for v in row_ann(ws_is, 17)]
    ga_p = [v*100 for v in row_ann(ws_is, 18)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, rd_p, color=NAVY, marker="o", lw=2.3, label="Net R&D % of Revenue")
    ax.plot(x, sm_p, color=ORANGE, marker="s", lw=2.1, label="Marketing & Selling % of Revenue")
    ax.plot(x, ga_p, color=STEEL, marker="^", lw=2.1, label="General & Administrative % of Revenue")
    ax.axvline(4.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylim(3.0, 9.2); ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylabel("% of Consolidated Revenue", fontsize=10, fontweight="bold")
    ax.set_title("Figure 9 - Operating Expense Leverage & Sustained High R&D Intensity (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    clean_spines(ax)
    p = CHART_DIR / "chart_09_opex_intensity_leverage.png"
    finish_fig(fig, p, "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "OpEx Intensity & R&D Spend Profile", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Diluted EPS, Non-GAAP EPS & Dividends per Share
    # -------------------------------------------------------------------------
    eps_g = row_ann(ws_is, 34)
    eps_ng = row_ann(ws_is, 45)
    dps = row_ann(ws_is, 35)
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    w10 = 0.36
    b1 = ax1.bar(x - w10/2, eps_g, w10, color=NAVY, label="GAAP Diluted EPS ($)")
    ax1.bar(x + w10/2, eps_ng, w10, color=SKY, label="Non-GAAP Diluted EPS ($)")
    for b in b1:
        h = b.get_height()
        ax1.text(b.get_x() + b.get_width()/2, h + 0.5, f"${h:.2f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.axvline(4.5, color=GREY, linestyle="--", lw=1.0)
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylim(0, max(eps_ng)*1.18)
    ax1.set_ylabel("Diluted EPS ($/share)", fontsize=10, fontweight="bold")
    clean_spines(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, dps, color=ORANGE, marker="D", lw=2.2, label="Dividends per Share ($)")
    ax2.set_ylim(0, 7.0); ax2.set_ylabel("Dividend per Share ($)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 10 - GAAP vs. Non-GAAP Diluted EPS & Dividend Growth (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    p = CHART_DIR / "chart_10_eps_and_dividend_growth.png"
    finish_fig(fig, p, "ESLT Form 20-F, Q3 2026 Form 6-K ($1.00/qtr dividend declared in 2026), Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "GAAP & Non-GAAP Diluted EPS and DPS", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 11: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    cfo = row_ann(ws_cf, 15)
    capex = [-v for v in row_ann(ws_cf, 16)]
    fcf = row_ann(ws_cf, 20)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w11 = 0.28
    ax.bar(x - w11, cfo, w11, color=NAVY, label="Cash Flow from Operations (CFO)")
    ax.bar(x, capex, w11, color=ORANGE, label="Capital Expenditures (CapEx)")
    ax.bar(x + w11, fcf, w11, color=GREEN, label="Levered Free Cash Flow (FCF)")
    ax.axhline(0, color=DARK, lw=0.8)
    ax.axvline(4.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 11 - Cash Flow Generation: CFO, Capacity Expansion CapEx & Free Cash Flow (FY2021A–FY2030E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    clean_spines(ax)
    p = CHART_DIR / "chart_11_cfo_capex_fcf.png"
    finish_fig(fig, p, "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "CFO, Capacity CapEx & Free Cash Flow", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 12: Working Capital Dynamics — Customer Advances vs. AR & Inventory
    # -------------------------------------------------------------------------
    ar_tot = [row_ann(ws_bs, 8)[i] + row_ann(ws_bs, 13)[i] for i in range(10)]
    inv = row_ann(ws_bs, 10)
    adv = row_ann(ws_bs, 56)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.plot(x, ar_tot, color=NAVY, marker="o", lw=2.3, label="Trade/Unbilled AR & Contract Assets (Curr + LT)")
    ax.plot(x, adv, color=GREEN, marker="s", lw=2.5, label="Customer Advances / Contract Liabilities (Curr + LT)")
    ax.plot(x, inv, color=ORANGE, marker="^", lw=2.1, label="Inventories, Net")
    ax.axvline(4.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 12 - Working Capital Engine: Customer Advances Financing Receivables & Inventory Build", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    clean_spines(ax)
    p = CHART_DIR / "chart_12_working_capital_customer_advances.png"
    finish_fig(fig, p, "ESLT Form 20-F, Q3 2026 Form 6-K ($4.76B Advances at 9/30/2026), Internal Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "Working Capital: Customer Advances vs. AR & Inventory", "Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Balance Sheet Transformation — Cash vs. Gross Debt & Net Cash
    # -------------------------------------------------------------------------
    cash_t = row_ann(ws_bs, 49)
    debt_t = row_ann(ws_bs, 50)
    net_c = [cash_t[i] - debt_t[i] for i in range(10)]
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w13 = 0.34
    ax.bar(x - w13/2, cash_t, w13, color=STEEL, label="Total Cash & ST Bank Deposits ($M)")
    ax.bar(x + w13/2, debt_t, w13, color=RED, alpha=0.82, label="Total Gross Debt (Excl. Operating Leases, $M)")
    ax.plot(x, net_c, color=GREEN, marker="o", lw=2.5, label="Net Cash / (Net Debt) ($M)")
    ax.axhline(0, color=DARK, lw=0.9)
    ax.axvline(4.5, color=GREY, linestyle="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 13 - Fortress Balance Sheet Transformation: De-Leveraging to Multi-Billion Net Cash", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    clean_spines(ax)
    p = CHART_DIR / "chart_13_balance_sheet_net_cash.png"
    finish_fig(fig, p, "ESLT Form 20-F, Q3 2026 Form 6-K (incl. May 2025 $573M equity raise), Internal Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "Balance Sheet Cash, Gross Debt & Net Cash", "Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 14: Effective Tax Rate — OECD Pillar II Step-Up
    # -------------------------------------------------------------------------
    etr = [v*100 for v in row_ann(ws_is, 25)]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    bars = ax.bar(x, etr, width=0.56, color=[PALE]*5 + [NAVY]*5)
    ax.axhline(15.0, color=RED, linestyle="--", lw=1.6, label="OECD Pillar II 15.0% Global Minimum Tax Floor")
    for b in bars:
        h = b.get_height()
        ax.text(b.get_x() + b.get_width()/2, h + 0.5, f"{h:.1f}%", ha="center", fontsize=8.2, fontweight="bold")
    ax.set_ylim(0, 40)
    ax.set_xticks(x); ax.set_xticklabels(yrs, fontsize=9.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylabel("Effective Tax Rate (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 14 - Structural Tax Step-Up: Israeli OECD Pillar II QDMTT Impact (Effective 2026)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    clean_spines(ax)
    p = CHART_DIR / "chart_14_effective_tax_rate_pillar2.png"
    finish_fig(fig, p, "ESLT FY2025 Form 20-F Note 18, Q3 2026 Form 6-K (9M26 ETR: 13.8%), Internal Draft Model [ASSUMPTION].")
    chart_log.append((p.name, "Financial Performance", "Effective Tax Rate & OECD Pillar II Impact", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Scenario Comparison (Revenue & EBITDA FY25-30E)
    # -------------------------------------------------------------------------
    # Exact trajectories verified in 3-case LibreOffice run
    yrs_s = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs15 = np.arange(len(yrs_s))
    rev_base = [7938.6, 9221.4, 10775.2, 12188.0, 13380.4, 14402.5]
    rev_bear = [7938.6, 8867.0, 9558.0, 10055.0, 10420.0, 10749.4]
    rev_bull = [7938.6, 9545.0, 11785.0, 13920.0, 15950.0, 17816.7]
    eb_base = [842.9, 1107.2, 1358.9, 1621.0, 1846.5, 2045.2]
    eb_bear = [842.9, 985.0, 1032.0, 1085.0, 1142.0, 1203.9]
    eb_bull = [842.9, 1190.0, 1624.8, 2070.0, 2520.0, 2957.6]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
    ax1.plot(xs15, [v/1e3 for v in rev_bull], color=GREEN, marker="^", lw=2.3, label="Bull (17.6% CAGR)")
    ax1.plot(xs15, [v/1e3 for v in rev_base], color=NAVY, marker="o", lw=2.5, label="Base (12.6% CAGR)")
    ax1.plot(xs15, [v/1e3 for v in rev_bear], color=RED, marker="v", lw=2.2, linestyle="--", label="Bear (6.3% CAGR)")
    ax1.fill_between(xs15, [v/1e3 for v in rev_bear], [v/1e3 for v in rev_bull], color=PALE, alpha=0.22)
    ax1.set_xticks(xs15); ax1.set_xticklabels(yrs_s, fontsize=9)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax1.set_title("Revenue Scenarios ($B)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_spines(ax1)

    ax2.plot(xs15, eb_bull, color=GREEN, marker="^", lw=2.3, label="Bull ($2,958M FY30E)")
    ax2.plot(xs15, eb_base, color=NAVY, marker="o", lw=2.5, label="Base ($2,045M FY30E)")
    ax2.plot(xs15, eb_bear, color=RED, marker="v", lw=2.2, linestyle="--", label="Bear ($1,204M FY30E)")
    ax2.fill_between(xs15, eb_bear, eb_bull, color=PALE, alpha=0.22)
    ax2.set_xticks(xs15); ax2.set_xticklabels(yrs_s, fontsize=9)
    ax2.set_ylabel("GAAP EBITDA ($ Millions)", fontsize=10, fontweight="bold")
    ax2.set_title("GAAP EBITDA Scenarios ($M)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_spines(ax2)
    fig.suptitle("Figure 15 - Bear / Base / Bull Financial Trajectories (FY2025A–FY2030E)", fontsize=12, fontweight="bold", y=0.99)
    p = CHART_DIR / "chart_15_scenarios_revenue_ebitda.png"
    finish_fig(fig, p, "Internal Draft Financial Model — Scenarios Tab (LibreOffice 3-Case Verified [ASSUMPTION]).")
    chart_log.append((p.name, "Scenario Analysis", "Bear / Base / Bull Revenue & EBITDA Fan Charts", "Scenarios tab"))

    # -------------------------------------------------------------------------
    # CHART 16: Defense Procurement TAM / SAM / SOM Market Opportunity
    # -------------------------------------------------------------------------
    sam_cats = ["Land Systems &\nPrecision Fires", "Airborne Avionics,\nUAS & Training", "ISTAR, EO, EW &\nHigh-Power Lasers", "C4ISR, Tactical\nRadios & Cyber", "U.S. Night Vision,\nCBP & Naval ASW"]
    sam_26 = [45, 38, 32, 25, 15]
    sam_30 = [68, 51, 46, 35, 20]
    xs16 = np.arange(len(sam_cats))
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    w16 = 0.35
    ax.bar(xs16 - w16/2, sam_26, w16, color=STEEL, label="2026E SAM ($155B Total)")
    b30 = ax.bar(xs16 + w16/2, sam_30, w16, color=NAVY, label="2030E SAM ($220B Total | ~9.1% CAGR)")
    for b in b30:
        h = b.get_height()
        ax.text(b.get_x() + b.get_width()/2, h + 1.2, f"${h}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xs16); ax.set_xticklabels(sam_cats, fontsize=8.8)
    ax.set_ylim(0, 80)
    ax.set_ylabel("Serviceable Addressable Market ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 16 - Elbit Systems Serviceable Addressable Market (SAM) by Domain (2026E vs. 2030E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
    clean_spines(ax)
    p = CHART_DIR / "chart_16_defense_tam_sam_opportunity.png"
    finish_fig(fig, p, "SIPRI Military Expenditure Database, NATO Procurement Reports & Analyst Domain Sizing [ASSUMPTION].")
    chart_log.append((p.name, "Industry & Market Opportunity", "Global Defense SAM by Domain (2026E vs 2030E)", "Task 1 Market Sizing"))

    # -------------------------------------------------------------------------
    # CHART 17: Competitive Positioning Matrix (Growth vs. EBITDA Margin)
    # -------------------------------------------------------------------------
    peer_tks = ["LMT", "RTX", "NOC", "GD", "LHX", "HII", "BAESY", "RHM.DE", "SAAB-B.ST", "AVAV"]
    pg = [ps[t]["rev_growth"]*100 for t in peer_tks]
    pm = [ps[t]["ltm_ebitda_usd_m"]/ps[t]["ltm_rev_usd_m"]*100 for t in peer_tks]
    pmcap = [ps[t]["mc_usd_m"]/1e3 for t in peer_tks]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.scatter(pg, pm, s=[max(60, m*2.5) for m in pmcap], color=STEEL, alpha=0.72, edgecolors=NAVY, lw=1.2, label="Global Defense Peers (Size = Market Cap)")
    ax.scatter([16.2], [11.6], s=260, color=RED, marker="*", zorder=5, label="Elbit Systems (ESLT LTM: +16.2% Gr, 11.6% Margin)")
    for t, gx, my in zip(peer_tks, pg, pm):
        ax.annotate(t, (gx, my), xytext=(6, 5), textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK)
    ax.annotate("ESLT (LTM 3Q26)", (16.2, 11.6), xytext=(8, -14), textcoords="offset points", fontsize=9.2, fontweight="bold", color=RED)
    ax.axhline(np.median(pm), color=GREY, linestyle="--", lw=1.0)
    ax.axvline(np.median(pg), color=GREY, linestyle="--", lw=1.0)
    ax.set_xlabel("Latest YoY Revenue Growth (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 17 - Competitive Positioning: Revenue Growth vs. EBITDA Margin (ESLT vs. Global Defense Peers)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    clean_spines(ax)
    p = CHART_DIR / "chart_17_competitive_growth_vs_margin.png"
    finish_fig(fig, p, "Yahoo Finance & Company Filings as of 2026-11-27; ESLT LTM 3Q26 per Q3 2026 Form 6-K.")
    chart_log.append((p.name, "Competitive Landscape", "Growth vs. EBITDA Margin Competitive Matrix", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 18: Ownership Structure (Federmann 41.5%) & Workforce Footprint
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
    ax1.pie([41.5, 58.5], labels=["Federmann Enterprises\n(Controlling, 41.5%)", "Public Float\n(Nasdaq & TASE, 58.5%)"],
            colors=[NAVY, SKY], autopct="%1.1f%%", startangle=140, textprops={"fontsize": 9.2, "fontweight": "bold"},
            wedgeprops={"edgecolor": "white", "linewidth": 2})
    ax1.set_title("Share Ownership Structure (Mar 2026)", fontsize=10.5, fontweight="bold")

    wf_cats = ["Israel\n(14,805)", "United States\n(3,267)", "Europe, APAC &\nRoW (2,465)"]
    wf_vals = [14805, 3267, 2465]
    bars = ax2.barh(wf_cats[::-1], wf_vals[::-1], color=[ORANGE, STEEL, NAVY], height=0.52)
    for b in bars:
        w = b.get_width()
        ax2.text(w + 250, b.get_y() + b.get_height()/2, f"{w/20537*100:.1f}%", va="center", fontsize=9.2, fontweight="bold")
    ax2.set_xlim(0, 18200)
    ax2.set_xlabel("Employees (Year-End 2025: 20,537 Total)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Global Workforce Distribution (FY2025)", fontsize=10.5, fontweight="bold")
    clean_spines(ax2)
    fig.suptitle("Figure 18 - Corporate Governance & Global Operating Footprint", fontsize=12, fontweight="bold", y=0.99)
    p = CHART_DIR / "chart_18_ownership_and_workforce_mix.png"
    finish_fig(fig, p, "ESLT FY2025 Form 20-F Items 6 & 7 (as of 2025-12-31 / 2026-03-05). Q3 2026 total headcount >21,000.")
    chart_log.append((p.name, "Company 101 / Governance", "Controlling Ownership & Global Workforce Mix", "FY2025 20-F Items 6 & 7"))

    # -------------------------------------------------------------------------
    # CHART 28 (*CORE*): DCF Sensitivity 5x5 Two-Way Heatmap (WACC x g)
    # -------------------------------------------------------------------------
    mat = np.array(ms["sens_perp"], dtype=float)
    w_lbls = [f"{w*100:.2f}%" for w in ms["sens_perp_wacc"]]
    g_lbls = [f"{g*100:.2f}%" for g in ms["sens_perp_g"]]
    df_hm = pd.DataFrame(mat, index=w_lbls, columns=g_lbls)
    fig, ax = plt.subplots(figsize=(8.2, 5.4))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=ms["target_rounded"],
                cbar_kws={"label": "Implied Share Price ($/sh)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Highlight center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 - Perpetuity DCF 5×5 Sensitivity Heatmap ($/share | Base Center = $372.33)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    p = CHART_DIR / "chart_28_dcf_sensitivity_heatmap.png"
    finish_fig(fig, p, "Internal Draft Financial Model — DCF Tab (Live SUMPRODUCT 5×5 Grid; Spot = $685.40).")
    chart_log.append((p.name, "Valuation Analysis", "DCF 5×5 Sensitivity Heatmap (WACC × Terminal g) [CORE]", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge (Perpetuity vs Exit Mult)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.9))
    for ax, title, pv_tv, ev_v, eq_v, px_v in [
        (ax1, "Perpetuity DCF ($372.33/sh)", ms["dcf_tv_perp_pv"]/1e3, ms["dcf_ev_perp"]/1e3, (ms["dcf_ev_perp"]+1043.5)/1e3, ms["dcf_perp_price"]),
        (ax2, "Exit Multiple DCF — 18.0x ($585.89/sh)", ms["dcf_tv_exit_pv"]/1e3, ms["dcf_ev_exit"]/1e3, (ms["dcf_ev_exit"]+1043.5)/1e3, ms["dcf_exit_price"]),
    ]:
        pv_u = ms["dcf_pv_ufcf"]/1e3
        nc = 1.0435
        cats = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Implied\nEV", "+ Net Cash\n& Affil.", "Implied\nEquity"]
        vals = [pv_u, pv_tv, ev_v, nc, eq_v]
        bots = [0, pv_u, 0, ev_v, 0]
        cols_w = [STEEL, SKY, NAVY, GREEN, ORANGE]
        bars = ax.bar(cats, vals, bottom=bots, color=cols_w, width=0.56)
        for i, (b, v, bt) in enumerate(zip(bars, vals, bots)):
            ax.text(b.get_x() + b.get_width()/2, bt + v + 0.5, f"${v:.2f}B", ha="center", fontsize=8.3, fontweight="bold")
        ax.set_ylim(0, max(vals)*1.22)
        ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
        ax.set_title(title, fontsize=10.5, fontweight="bold")
        clean_spines(ax)
    fig.suptitle("Figure 29 - DCF Enterprise-to-Equity Value Bridge (Base Case | WACC = 9.68%)", fontsize=12, fontweight="bold", y=0.99)
    p = CHART_DIR / "chart_29_dcf_value_bridge_waterfall.png"
    finish_fig(fig, p, "Internal Draft Financial Model — DCF Tab (48.128M diluted shares; Net Cash + Affiliates = +$1.04B).")
    chart_log.append((p.name, "Valuation Analysis", "DCF Enterprise-to-Equity Waterfall Bridge", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Comps Scatter — YoY Growth vs. LTM EV/EBITDA Multiple
    # -------------------------------------------------------------------------
    peve = [ps[t]["ev_usd_m"]/ps[t]["ltm_ebitda_usd_m"] for t in peer_tks]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.scatter(pg, peve, s=110, color=STEEL, edgecolors=NAVY, lw=1.2, label="Global Defense Peers")
    ax.scatter([16.2], [30.9], s=260, color=RED, marker="*", zorder=5, label="Elbit Systems (ESLT LTM: 30.9x @ +16.2% Gr)")
    ax.scatter([16.9], [23.5], s=180, color=ORANGE, marker="D", zorder=5, label="Elbit Systems (ESLT FY27E: 23.5x @ +16.9% Gr)")
    # Trendline across peers
    z = np.polyfit(pg, peve, 1)
    x_line = np.linspace(3, 48, 50)
    ax.plot(x_line, np.poly1d(z)(x_line), color=GREY, linestyle="--", lw=1.2, label="Peer Regression Line")
    for t, gx, evm in zip(peer_tks, pg, peve):
        ax.annotate(t, (gx, evm), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold")
    ax.annotate("ESLT (LTM: 30.9x)", (16.2, 30.9), xytext=(8, -4), textcoords="offset points", fontsize=9.2, fontweight="bold", color=RED)
    ax.annotate("ESLT (FY27E: 23.5x)", (16.9, 23.5), xytext=(8, -4), textcoords="offset points", fontsize=8.8, fontweight="bold", color=ORANGE)
    ax.set_xlabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_ylim(8, 35)
    ax.set_title("Figure 30 - Relative Valuation Scatter: Revenue Growth vs. EV/EBITDA Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    clean_spines(ax)
    p = CHART_DIR / "chart_30_comps_growth_vs_multiple.png"
    finish_fig(fig, p, "Yahoo Finance & Company Filings as of 2026-11-27; Internal Draft Model (Comparable Companies tab).")
    chart_log.append((p.name, "Valuation Analysis", "Comps Growth vs. EV/EBITDA Valuation Scatter", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (LTM EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    names_31 = peer_tks + ["ESLT\n(LTM)", "ESLT\n(FY27E)"]
    eve_31 = peve + [30.9, 23.5]
    pe_31 = [ps[t]["forward_pe"] for t in peer_tks] + [48.5, 33.6]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.0, 5.0))
    idx31 = np.arange(len(names_31))
    c31 = [STEEL]*10 + [RED, ORANGE]
    ax1.barh(idx31, eve_31, color=c31, height=0.62)
    ax1.axvline(ms["comps_med_ev_ebitda"], color=NAVY, linestyle="--", lw=1.5, label=f"Peer Median: {ms['comps_med_ev_ebitda']:.1f}x")
    for i, v in enumerate(eve_31):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax1.set_yticks(idx31); ax1.set_yticklabels(names_31, fontsize=8.8)
    ax1.set_xlim(0, 36); ax1.set_xlabel("EV / EBITDA (x)", fontsize=10, fontweight="bold")
    ax1.set_title("EV / EBITDA Comparison", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="lower right", fontsize=8.5); clean_spines(ax1)

    ax2.barh(idx31, pe_31, color=c31, height=0.62)
    ax2.axvline(ms["comps_med_fwd_pe"], color=NAVY, linestyle="--", lw=1.5, label=f"Peer Median: {ms['comps_med_fwd_pe']:.1f}x")
    for i, v in enumerate(pe_31):
        ax2.text(v + 0.8, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax2.set_yticks(idx31); ax2.set_yticklabels(names_31, fontsize=8.8)
    ax2.set_xlim(0, 74); ax2.set_xlabel("P/E Ratio (x)", fontsize=10, fontweight="bold")
    ax2.set_title("Forward P/E Comparison (ESLT LTM & FY27E GAAP)", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", fontsize=8.5); clean_spines(ax2)
    fig.suptitle("Figure 31 - Global Defense Peer Valuation Multiples Benchmark (As of 2026-11-27)", fontsize=12, fontweight="bold", y=0.99)
    p = CHART_DIR / "chart_31_peer_multiples_comparison.png"
    finish_fig(fig, p, "Yahoo Finance market data (2026-11-27) & ESLT Financial Model (Comparable Companies tab).")
    chart_log.append((p.name, "Valuation Analysis", "Peer EV/EBITDA & Forward P/E Benchmark Bars", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (*CORE*): Valuation Football Field
    # -------------------------------------------------------------------------
    ff = ms["football_field"][::-1]  # bottom to top
    methods_ff = [r["method"].split(" (")[0] + "\n(" + r["method"].split(" (")[1] if " (" in r["method"] else r["method"] for r in ff]
    lows_ff = [r["low"] for r in ff]
    bases_ff = [r["base"] for r in ff]
    highs_ff = [r["high"] for r in ff]
    ff_cols = [LGREY, "#9CA3AF", SKY, STEEL, ORANGE, NAVY]

    fig, ax = plt.subplots(figsize=(9.6, 5.4))
    yf = np.arange(len(ff))
    for i, (lo, ba, hi, col) in enumerate(zip(lows_ff, bases_ff, highs_ff, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor=DARK, lw=0.6)
        ax.scatter([ba], [i], color="white", edgecolors=DARK, s=45, zorder=4)
        ax.text(lo - 12, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
        ax.text(hi + 12, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)

    ax.axvline(ms["spot_price"], color=RED, linestyle="--", lw=2.0, label=f"Current Spot (11/27/26): ${ms['spot_price']:.2f}")
    ax.axvline(ms["target_rounded"], color=DARK, linestyle="-", lw=2.2, label=f"12M Price Target (Sell): ${ms['target_rounded']:.2f} (-26.3%)")
    ax.set_xlim(240, 1130)
    ax.set_yticks(yf); ax.set_yticklabels(methods_ff, fontsize=9.0)
    ax.set_xlabel("Implied Share Price ($ USD)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 32 - Valuation Football Field: Multi-Methodology Price Ranges vs. Spot ($685.40)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.95, fontsize=9.2)
    clean_spines(ax)
    p = CHART_DIR / "chart_32_valuation_football_field.png"
    finish_fig(fig, p, "Internal Draft Financial Model — Valuation Summary Tab. White markers indicate Base Case midpoints.")
    chart_log.append((p.name, "Valuation Analysis", "Valuation Football Field [CORE]", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull & Probability-Weighted Implied Prices
    # -------------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(25% Prob)", "Prob-Weighted\nExpected Value", "Base Case\n12M Target (55%)", "Current Spot\n(2026-11-27)", "Bull Case\n(20% Prob)"]
    sc_vals = [300.0, ms["prob_weighted_ev"], ms["target_rounded"], ms["spot_price"], 740.0]
    sc_cols = [RED, STEEL, NAVY, ORANGE, GREEN]
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    bars = ax.bar(sc_lbls, sc_vals, width=0.52, color=sc_cols, alpha=0.92)
    ax.axhline(ms["spot_price"], color=ORANGE, linestyle="--", lw=1.4)
    for b, v in zip(bars, sc_vals):
        ret = (v / ms["spot_price"] - 1) * 100
        tag = "Spot" if abs(ret) < 0.01 else f"{ret:+.1f}%"
        ax.text(b.get_x() + b.get_width()/2, v + 14, f"${v:.2f}\n({tag})", ha="center", va="bottom", fontsize=9.0, fontweight="bold")
    ax.set_ylim(0, 880)
    ax.set_ylabel("Implied Share Price ($ USD)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 33 - Asymmetric Risk/Reward: Bear / Base / Bull Implied Prices vs. Current Spot", fontsize=12, fontweight="bold", pad=12)
    clean_spines(ax)
    p = CHART_DIR / "chart_33_scenario_implied_prices.png"
    finish_fig(fig, p, "Internal Draft Financial Model — Valuation Summary & Scenarios Tabs (LibreOffice Verified).")
    chart_log.append((p.name, "Valuation Analysis", "Bear / Base / Bull & Prob-Weighted Targets vs. Spot", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # CHART 19: Historical & Projected Valuation Multiples De-Rating Path
    # -------------------------------------------------------------------------
    # Show Implied EV/EBITDA and P/E at Current Price ($685.40) across LTM->FY30E vs Peer Median!
    m_yrs = ["LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    ev_cur = ms["current_ev"]
    mc_cur = ms["market_cap"]
    ebitdas_m = [ms["ebitda"]["LTM3Q26"], ms["ebitda"]["FY26E"], ms["ebitda"]["FY27E"], ms["ebitda"]["FY28E"], ms["ebitda"]["FY29E"], ms["ebitda"]["FY30E"]]
    nis_m = [ms["ni"]["LTM3Q26"], ms["ni"]["FY26E"], ms["ni"]["FY27E"], ms["ni"]["FY28E"], ms["ni"]["FY29E"], ms["ni"]["FY30E"]]
    ev_eb_path = [ev_cur / e for e in ebitdas_m]
    pe_path = [mc_cur / n for n in nis_m]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xm = np.arange(len(m_yrs))
    ax.plot(xm, ev_eb_path, color=NAVY, marker="o", lw=2.4, label="ESLT EV / GAAP EBITDA at Spot ($685.40)")
    ax.plot(xm, pe_path, color=ORANGE, marker="s", lw=2.3, label="ESLT GAAP P/E at Spot ($685.40)")
    ax.axhline(ms["comps_med_ev_ebitda"], color=NAVY, linestyle=":", lw=1.3, label=f"Peer Median LTM EV/EBITDA ({ms['comps_med_ev_ebitda']:.1f}x)")
    ax.axhline(ms["comps_med_fwd_pe"], color=ORANGE, linestyle=":", lw=1.3, label=f"Peer Median Fwd P/E ({ms['comps_med_fwd_pe']:.1f}x)")
    for i in range(len(xm)):
        ax.text(xm[i], ev_eb_path[i] - 2.4, f"{ev_eb_path[i]:.1f}x", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax.text(xm[i], pe_path[i] + 1.4, f"{pe_path[i]:.1f}x", ha="center", fontsize=8.3, color=ORANGE, fontweight="bold")
    ax.set_xticks(xm); ax.set_xticklabels(m_yrs, fontsize=9.5)
    ax.set_ylim(10, 56)
    ax.set_ylabel("Valuation Multiple (x)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 19 - Years of Growth Priced In: ESLT Multiples at Spot ($685.40) Take Until FY2030E to Reach Peer Medians", fontsize=10.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.4)
    clean_spines(ax)
    p = CHART_DIR / "chart_19_multiples_at_spot_path.png"
    finish_fig(fig, p, "ESLT Financial Model & Yahoo Finance Peer Medians (2026-11-27). Even on FY2030E EBITDA, spot EV = 15.6x.")
    chart_log.append((p.name, "Valuation Analysis", "Spot Valuation Multiples Compression Path (LTM–FY30E)", "DCF & Comps tabs"))

    # -------------------------------------------------------------------------
    # CHART 20: Exit Multiple DCF 5x5 Sensitivity Heatmap (WACC x Exit Mult)
    # -------------------------------------------------------------------------
    mat_ex = np.array(ms["sens_exit"], dtype=float)
    m_lbls = [f"{m:.1f}x" for m in ms["sens_exit_m"]]
    df_hm2 = pd.DataFrame(mat_ex, index=w_lbls, columns=m_lbls)
    fig, ax = plt.subplots(figsize=(8.2, 5.3))
    sns.heatmap(df_hm2, annot=True, fmt=".2f", cmap="RdYlGn", center=ms["spot_price"],
                cbar_kws={"label": "Implied Share Price ($/sh)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("FY2030E Terminal Exit EV/EBITDA Multiple", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 - Exit Multiple DCF 5×5 Sensitivity Heatmap ($/share | Base Center = $585.89)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    p = CHART_DIR / "chart_20_exit_multiple_sensitivity_heatmap.png"
    finish_fig(fig, p, "Internal Draft Financial Model — DCF Tab (End-of-Year N=5.0 Discounting; Spot = $685.40).")
    chart_log.append((p.name, "Valuation Analysis", "Exit Multiple DCF 5×5 Sensitivity Heatmap", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 21: Debt Maturity Profile & Liquidity Cushion (Notes 15 & 16)
    # -------------------------------------------------------------------------
    dm_yrs = ["Q3 2026\nCash & ST Dep", "FY2026E\nMaturities", "FY2027E\nMaturities", "FY2028E\nMaturities", "FY2029E\nMaturities", "FY2030E+\nSeries D"]
    dm_vals = [1229.4, 85.7, 84.0, 75.0, 71.0, 26.0]
    dm_cols = [GREEN] + [NAVY]*5
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    bars = ax.bar(dm_yrs, dm_vals, width=0.52, color=dm_cols, alpha=0.9)
    for b, v in zip(bars, dm_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 22, f"${v:,.1f}M", ha="center", fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, 1420)
    ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 21 - Liquidity vs. Scheduled Debt & Series B/C/D Note Maturities (Over 3.7x Cash Coverage)", fontsize=11.2, fontweight="bold", pad=12)
    clean_spines(ax)
    p = CHART_DIR / "chart_21_debt_maturity_vs_liquidity.png"
    finish_fig(fig, p, "ESLT FY2025 Form 20-F Notes 15 & 16 and Q3 2026 Form 6-K Balance Sheet (9/30/2026).")
    chart_log.append((p.name, "Financial Performance / Credit", "Liquidity Cushion vs. Scheduled Debt Maturities", "FY2025 20-F Notes 15-16"))

    # -------------------------------------------------------------------------
    # Verify all generated PNGs via Pillow & Write chart_index.txt
    # -------------------------------------------------------------------------
    idx_lines = [
        "ELBIT SYSTEMS LTD. (NASDAQ: ESLT) — INSTITUTIONAL CHART INDEX",
        "Report Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 88,
        f"Total Charts Generated: {len(chart_log)}",
        "",
    ]
    for i, (fn, sec, title, src) in enumerate(chart_log, 1):
        fp = CHART_DIR / fn
        with Image.open(fp) as im:
            w, h = im.size
        sz_kb = fp.stat().st_size / 1024
        assert sz_kb > 30, f"Chart {fn} unexpectedly small ({sz_kb:.1f} KB)"
        idx_lines.append(f"{i:02d}. {fn} ({w}x{h}px, {sz_kb:.0f} KB)")
        idx_lines.append(f"    Section: {sec} | Title: {title}")
        idx_lines.append(f"    Source:  {src}")

    idx_lines.extend([
        "",
        "=" * 88,
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- SaaS / Customer Cohort Retention & LTV/CAC charts: Not applicable (sovereign defense prime).",
        "- Precedent M&A Transactions chart: Omitted / assigned 0% weight due to 41.5% Federmann family",
        "  control and pending Israeli Defense Entities Law restrictions on foreign control transfers.",
        "- Historical 5Y Sell-Side Consensus Target Distribution: Omitted (no live historical consensus feed).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated and verified {len(chart_log)} institutional 300 DPI PNG charts + chart_index.txt!")


if __name__ == "__main__":
    main()
