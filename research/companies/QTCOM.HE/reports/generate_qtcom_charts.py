#!/usr/bin/env python3
"""
Qt Group Oyj (QTCOM.HE) — Institutional 300 DPI Chart Suite Generator (Task 4)
Reads reconciled cached values directly from QTCOM.HE_Financial_Model_2026-11-30.xlsx,
model_scenarios_audit.json, and verified yfinance CSVs. Outputs 24 PNGs + chart_index.txt.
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
COMP_DIR = REPO_ROOT / "research" / "companies" / "QTCOM.HE"
DATA_DIR = COMP_DIR / "data"
MODEL_PATH = COMP_DIR / "models" / "QTCOM.HE_Financial_Model_2026-11-30.xlsx"
OUT_DIR = COMP_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.alpha": 0.35,
    "grid.linestyle": "--",
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2A9D8F"
GREEN = "#2E8B57"
ORANGE = "#D97706"
RED = "#C0392B"
SLATE = "#64748B"
LIGHT_BG = "#EDF2F8"


def save_fig(fig, filename: str, source_text: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8, style="italic", color="#555555")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 0.98))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def style_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    scenarios = json.loads((DATA_DIR / "model_scenarios_audit.json").read_text(encoding="utf-8"))

    # Column helpers (exclude LTM col H for clean annual series FY21A..FY30E)
    ann_cols = ["C", "D", "E", "F", "G", "I", "J", "K", "L", "M"]
    ann_lbls = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    proj_lbls = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def get_row(ws, r, cols=ann_cols):
        return [float(ws[f"{c}{r}"].value or 0.0) for c in cols]

    rev_tot = get_row(ws_is, 5)
    rev_gr = [0.525] + [float(ws_is[f"{c}6"].value or 0.0) for c in ann_cols[1:]]
    dev_rev = get_row(ws_rev, 6)
    dist_rev = get_row(ws_rev, 8)
    maint_rev = get_row(ws_rev, 11)

    ebita = get_row(ws_is, 18)
    ebita_m = [x * 100 for x in get_row(ws_is, 19)]
    adj_ebita = get_row(ws_is, 38)
    adj_ebita_m = [x * 100 for x in get_row(ws_is, 39)]
    ebit = get_row(ws_is, 21)
    ebit_m = [x * 100 for x in get_row(ws_is, 22)]
    ebitda = get_row(ws_is, 15)
    ebitda_m = [x * 100 for x in get_row(ws_is, 16)]
    ni = get_row(ws_is, 29)
    eps = get_row(ws_is, 34)
    fcf = get_row(ws_cf, 18)
    fcf_m = [x * 100 for x in get_row(ws_cf, 19)]
    cash = get_row(ws_bs, 14)
    debt = get_row(ws_bs, 38)
    net_debt = get_row(ws_bs, 39)
    nd_ebitda = get_row(ws_bs, 40)

    spot_px = float(ws_val["C6"].value)
    tgt_px = float(ws_val["C8"].value)
    tgt_raw = float(ws_val["C7"].value)

    chart_log: list[tuple[str, str, str, str]] = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs OMXH25 & STOXX50E) — Page 1 Fig 1
    # -------------------------------------------------------------------------
    df_q = pd.read_csv(DATA_DIR / "yf_hist_QTCOM.HE.csv", parse_dates=["Date"], index_col="Date")["Close"].dropna()
    df_q.index = pd.to_datetime(df_q.index, utc=True).tz_localize(None)
    df_q = df_q[df_q.index <= "2026-11-27"].loc["2024-11-27":]

    df_omx = pd.read_csv(DATA_DIR / "yf_hist_OMXH25.csv", parse_dates=["Date"], index_col="Date")["Close"].dropna()
    df_omx.index = pd.to_datetime(df_omx.index, utc=True).tz_localize(None)
    df_omx = df_omx[df_omx.index <= "2026-11-27"].reindex(df_q.index, method="ffill").dropna()

    df_sx = pd.read_csv(DATA_DIR / "yf_hist_STOXX50E.csv", parse_dates=["Date"], index_col="Date")["Close"].dropna()
    df_sx.index = pd.to_datetime(df_sx.index, utc=True).tz_localize(None)
    df_sx = df_sx[df_sx.index <= "2026-11-27"].reindex(df_q.index, method="ffill").dropna()

    common_idx = df_q.index.intersection(df_omx.index).intersection(df_sx.index)
    q_s = df_q.loc[common_idx]
    omx_rebased = df_omx.loc[common_idx] / df_omx.loc[common_idx].iloc[0] * q_s.iloc[0]
    sx_rebased = df_sx.loc[common_idx] / df_sx.loc[common_idx].iloc[0] * q_s.iloc[0]

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.plot(q_s.index, q_s.values, color=NAVY, lw=2.2, label=f"Qt Group (QTCOM.HE) — Last: €{spot_px:.2f}")
    ax.plot(omx_rebased.index, omx_rebased.values, color=TEAL, lw=1.4, ls="--", label="OMXH25 (Rebased)")
    ax.plot(sx_rebased.index, sx_rebased.values, color=SLATE, lw=1.2, ls=":", label="EURO STOXX 50 (Rebased)")
    ax.axhline(tgt_px, color=GREEN, lw=1.3, ls="-.", label=f"12M Price Target: €{tgt_px:.2f} (+45.2%)")
    ax.annotate("Feb 2025 Peak\n€92.10", xy=(pd.Timestamp("2025-02-21"), q_s.max()), xytext=(pd.Timestamp("2025-04-15"), q_s.max() * 0.94),
                arrowprops=dict(arrowstyle="->", color=SLATE), fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("IAR Acquisition\nClosed (Oct 25)", xy=(pd.Timestamp("2025-10-17"), q_s.asof(pd.Timestamp("2025-10-17"))),
                xytext=(pd.Timestamp("2025-11-20"), 58), arrowprops=dict(arrowstyle="->", color=ORANGE), fontsize=8, color=ORANGE, fontweight="bold")
    ax.annotate("Q3 26 Beat\n+27% Rev", xy=(pd.Timestamp("2026-10-29"), q_s.asof(pd.Timestamp("2026-10-29"))),
                xytext=(pd.Timestamp("2026-06-15"), 14), arrowprops=dict(arrowstyle="->", color=GREEN), fontsize=8, color=GREEN, fontweight="bold")
    ax.set_ylabel("Share Price (EUR)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 1 — Qt Group (QTCOM.HE) 24-Month Share Price Performance vs. Benchmarks", fontsize=11.5, fontweight="bold", pad=10)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    style_axes(ax)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (QTCOM.HE, ^OMXH25, ^STOXX50E) daily closes through November 27, 2026; internal draft target.")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "24M Stock Price vs. OMXH25 & EURO STOXX 50", "Yahoo Finance (2026-11-27)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY21A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(ann_lbls))
    colors = [NAVY] * 5 + [BLUE] * 5
    bars = ax1.bar(x, rev_tot, width=0.58, color=colors, alpha=0.9, label="Net Sales (EUR M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 6, f"€{rev_tot[i]:.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax1.text(4.65, max(rev_tot) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color=SLATE, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Net Sales (EUR Millions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_tot) * 1.18)
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, [g * 100 for g in rev_gr], color=ORANGE, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
    for i, g in enumerate(rev_gr):
        ax2.text(x[i], g * 100 + 2.5, f"{g*100:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Net Sales Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-5, 68)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 2 — Qt Group Consolidated Net Sales & YoY Growth Trajectory (FY2021A–FY2030E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Qt Group FY2022–FY2025 Audited Annual Reports; internal draft model FY2026E–FY2030E [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Consolidated Revenue & YoY Growth", "Qt Group Annual Reports & Draft Model"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY ⭐): Revenue by Product/Type Stacked Area
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.stackplot(
        x, dev_rev, dist_rev, maint_rev,
        labels=["Developer Licenses, QA, IAR & Consulting", "Distribution Licenses (Embedded Runtimes)", "Maintenance Revenue (Support & Upgrades)"],
        colors=[NAVY, TEAL, SKY], alpha=0.88
    )
    ax.axvline(4.5, color="#333333", ls="--", lw=1.2)
    ax.text(4.65, max(rev_tot) * 0.94, "Projected [ASSUMPTION] ->", fontsize=8.8, color="#333333", fontweight="bold")
    for idx_lbl in (0, 4, 5, 9):
        ax.text(idx_lbl, rev_tot[idx_lbl] + 7, f"€{rev_tot[idx_lbl]:.1f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Net Sales (EUR Millions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(rev_tot) * 1.15)
    ax.set_title("Figure 3 — Revenue by Monetization Type (FY2021A–FY2030E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    style_axes(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Qt Group Note 2 Audited Filings (FY2021A–FY2025A); internal draft Revenue Model (FY2026E–FY2030E) [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (CORE)", "Revenue by Product/Monetization Type (Stacked Area)", "Qt Group Note 2 & Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY ⭐): Revenue by Geography Stacked Bar (FY23A–FY30E)
    # -------------------------------------------------------------------------
    geo_cols = ["E", "F", "G", "I", "J", "K", "L", "M"]
    geo_lbls = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    g_roe = np.array(get_row(ws_rev, 22, geo_cols))
    g_fin = np.array(get_row(ws_rev, 23, geo_cols))
    g_nam = np.array(get_row(ws_rev, 24, geo_cols))
    g_apac = np.array(get_row(ws_rev, 25, geo_cols))
    g_tot = g_roe + g_fin + g_nam + g_apac

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    xg = np.arange(len(geo_lbls))
    ax.bar(xg, g_roe + g_fin, width=0.58, color=NAVY, label="EMEA (Rest of Europe & Finland)")
    ax.bar(xg, g_nam, width=0.58, bottom=g_roe + g_fin, color=BLUE, label="North America")
    ax.bar(xg, g_apac, width=0.58, bottom=g_roe + g_fin + g_nam, color=TEAL, label="Asia-Pacific (APAC)")
    ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
    ax.text(2.65, max(g_tot) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#333333", fontweight="bold")
    for i in range(len(geo_lbls)):
        ax.text(xg[i], g_tot[i] + 5, f"€{g_tot[i]:.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xg)
    ax.set_xticklabels(geo_lbls, fontsize=9)
    ax.set_ylabel("Net Sales (EUR Millions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(g_tot) * 1.15)
    ax.set_title("Figure 4 — Revenue by Geographic Region (FY2023A–FY2030E; 4-Region Statutory Split)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_axes(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Qt Group FY2023–FY2025 Audited Note 2 (4-region split began FY23); internal draft Revenue Model FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (CORE)", "Revenue by Geography (Stacked Bar)", "Qt Group Note 2 & Revenue Model"))

    # -------------------------------------------------------------------------
    # CHART 05: ARR Progression (Quarterly Actuals + Annual Projections)
    # -------------------------------------------------------------------------
    arr_lbls = ["Q1 25A", "Q2 25A", "Q3 25A", "Q4 25A\n(IAR)", "Q1 26A", "Q2 26A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    arr_vals = [122.1, 119.9, 122.0, 150.6, 155.9, 160.4, 164.1] + [float(ws_rev[f"{c}36"].value) for c in ["I", "J", "K", "L", "M"]]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    xa = np.arange(len(arr_lbls))
    c_arr = [SLATE]*3 + [NAVY]*4 + [TEAL]*5
    bars = ax.bar(xa, arr_vals, width=0.60, color=c_arr, alpha=0.9)
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 4, f"€{arr_vals[i]:.1f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.axvline(6.5, color="#333333", ls="--", lw=1.1)
    ax.text(6.65, max(arr_vals)*0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#333333", fontweight="bold")
    ax.set_xticks(xa)
    ax.set_xticklabels(arr_lbls, fontsize=8.3)
    ax.set_ylabel("Ending ARR (EUR Millions)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(arr_vals)*1.16)
    ax.set_title("Figure 5 — Annual Recurring Revenue (ARR) Compounding Across Qt, SQS & IAR", fontsize=11.5, fontweight="bold", pad=12)
    style_axes(ax)
    save_fig(fig, "chart_05_arr_progression_quarterly.png", "Qt Group Q1–Q3 2026 Interim Reports (p. 10 ARR reconciliations); internal draft model FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_05_arr_progression_quarterly.png", "Company & KPIs", "ARR Progression (Quarterly Actuals & Forecast)", "Q1–Q3 2026 Reports & Model"))

    # -------------------------------------------------------------------------
    # CHART 06: Quarterly Revenue & EBITA Seasonality (Q1 25A – Q3 26A)
    # -------------------------------------------------------------------------
    q_lbls = ["Q1 25A", "Q2 25A", "Q3 25A", "Q4 25A\n(+IAR)", "Q1 26A", "Q2 26A", "Q3 26A"]
    q_rev = [47.24, 51.22, 40.72, 77.10, 52.73, 61.26, 51.73]
    q_ebita_m = [17.9, 22.7, 10.5, 35.6, 9.6, 15.1, 11.0]
    q_adj_m = [17.9, 22.7, 10.5, 43.1, 9.6, 22.3, 21.4]  # Q4 25 ex-5.8M M&A; Q2 26 ex-4.4M & Q3 26 ex-5.3M restructuring
    fig, ax1 = plt.subplots(figsize=(8.6, 4.6))
    xq = np.arange(len(q_lbls))
    ax1.bar(xq, q_rev, width=0.52, color=[SLATE]*3 + [NAVY] + [BLUE]*3, alpha=0.88, label="Quarterly Net Sales (EUR M)")
    for i, v in enumerate(q_rev):
        ax1.text(xq[i], v + 1.5, f"€{v:.1f}M", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(xq)
    ax1.set_xticklabels(q_lbls, fontsize=8.8)
    ax1.set_ylabel("Quarterly Net Sales (EUR M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 92)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(xq, q_ebita_m, color=RED, marker="s", lw=1.8, label="Reported EBITA Margin (%)")
    ax2.plot(xq, q_adj_m, color=GREEN, marker="o", lw=2.0, ls="--", label="Adjusted EBITA Margin ex-One-Offs (%)")
    ax2.set_ylabel("EBITA Margin (%)", fontsize=10, fontweight="bold")
    ax2.set_ylim(0, 52)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 6 — Quarterly Revenue Seasonality & Underlying Margin Inflection (Q1 2025–Q3 2026)", fontsize=11.3, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    save_fig(fig, "chart_06_quarterly_seasonality_cadence.png", "Qt Group FY2025 Financial Statements Bulletin & Q1–Q3 2026 Interim Reports (EUR 9.7M 9M26 restructuring; EUR 5.8M Q4 25 IAR fees).")
    chart_log.append(("chart_06_quarterly_seasonality_cadence.png", "Financial Analysis", "Quarterly Seasonality & Adjusted EBITA Inflection", "Q1 25–Q3 26 Filings"))

    # -------------------------------------------------------------------------
    # CHART 07: Corporate Milestones Timeline (1995–2026)
    # -------------------------------------------------------------------------
    milestones = [
        (1995, "Qt 1.0 Released\n(Trolltech)", 1),
        (2008, "Nokia Acquires\nTrolltech", -1),
        (2012, "Digia Acquires\nQt Tech (€4M)", 1),
        (2016, "Nasdaq Helsinki\nDemerger / IPO", -1),
        (2020, "Subscription Shift\n& Qt for MCUs", 1),
        (2021, "froglogic M&A\n(Squish/Coco)", -1),
        (2022, "Axivion M&A\n(€37.4M Static QA)", 1),
        (2025, "IAR Systems M&A\n(€205.1M Compilers)", -1),
        (2026, "€20M Reorg &\nClate AI UX Launch", 1),
    ]
    fig, ax = plt.subplots(figsize=(9.2, 4.0))
    xs = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
    for i, (yr, desc, side) in enumerate(milestones):
        col_pt = GREEN if yr >= 2025 else (BLUE if yr >= 2016 else SLATE)
        ax.scatter(i, 0, s=110, color=col_pt, zorder=3, edgecolors="white", lw=1.5)
        ax.plot([i, i], [0, side * 0.52], color=col_pt, lw=1.3, zorder=2)
        ax.text(i, side * 0.62, f"{yr}\n{desc}", ha="center", va="bottom" if side > 0 else "top",
                fontsize=8.2, fontweight="bold" if yr >= 2021 else "normal",
                bbox=dict(boxstyle="round,pad=0.3", facecolor=LIGHT_BG if yr >= 2021 else "#F8FAFC", edgecolor=col_pt, lw=0.9))
    ax.set_xlim(-0.7, len(milestones) - 0.3)
    ax.set_ylim(-1.45, 1.45)
    ax.axis("off")
    ax.set_title("Figure 7 — Qt Group Corporate History & Strategic M&A Evolution (1995–2026)", fontsize=11.5, fontweight="bold", pad=10)
    save_fig(fig, "chart_07_company_milestones_timeline.png", "Qt Group Corporate History (qt.io/group) and FY2022–FY2025 Annual Reports (Notes 1 & Board Reports).")
    chart_log.append(("chart_07_company_milestones_timeline.png", "Company 101", "Corporate History & M&A Timeline (1995–2026)", "Qt Group IR & Annual Reports"))

    # -------------------------------------------------------------------------
    # CHART 08: Integrated Product Platform Architecture (Silicon-to-Screen)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 4.4))
    pillars = [
        ("1. UX DESIGN\n(AI-Native)", "Clate (Oct 2026)\nQt Design Studio\nFigma/3D Bridge", SKY),
        ("2. UI & APP\nFRAMEWORK", "Qt 6 (MPU Linux/QNX)\nQt for MCUs\nQt Safe Renderer", NAVY),
        ("3. EMBEDDED\nCOMPILERS (IAR)", "IAR Embedded Workbench\n15,000+ MCUs (Arm/RISC-V)\nISO 26262 Certified", TEAL),
        ("4. QUALITY &\nCOMPLIANCE (SQS)", "Squish GUI Testing\nCoco Code Coverage\nAxivion / NVIDIA Halos", BLUE),
        ("5. MASS-PRODUCTION\nDEPLOYMENT", "Distribution Licenses\nPer-Unit Runtimes\n70+ OEM Verticals", GREEN),
    ]
    for i, (hdr, body, col) in enumerate(pillars):
        x0 = i * 1.95
        rect = plt.Rectangle((x0, 0.25), 1.72, 1.55, facecolor=col, alpha=0.14, edgecolor=col, lw=1.8)
        ax.add_patch(rect)
        hdr_rect = plt.Rectangle((x0, 1.32), 1.72, 0.48, facecolor=col, edgecolor=col, lw=1.2)
        ax.add_patch(hdr_rect)
        ax.text(x0 + 0.86, 1.56, hdr, ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
        ax.text(x0 + 0.86, 0.78, body, ha="center", va="center", color="#1E293B", fontsize=8.0, linespacing=1.45)
        if i < len(pillars) - 1:
            ax.annotate("", xy=(x0 + 1.93, 1.02), xytext=(x0 + 1.74, 1.02),
                        arrowprops=dict(arrowstyle="->", color=NAVY, lw=2.0))
    ax.text(4.75, 0.06, "Unified Commercial Relationship • Architecture-Neutral Silicon Support • Dual-Licensing Funnel (1.5M+ Developers)",
            ha="center", va="center", fontsize=8.8, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.35", facecolor=LIGHT_BG, edgecolor=NAVY, lw=0.8))
    ax.set_xlim(-0.2, 9.75)
    ax.set_ylim(-0.12, 1.98)
    ax.axis("off")
    ax.set_title("Figure 8 — Qt Group End-to-End Embedded Toolchain: Silicon-to-Screen-to-Certification", fontsize=11.5, fontweight="bold", pad=8)
    save_fig(fig, "chart_08_product_platform_architecture.png", "Qt Group FY2025 Annual Report, Q1–Q3 2026 Interim Reports, and Oct 2026 Clate product release.")
    chart_log.append(("chart_08_product_platform_architecture.png", "Company 101", "End-to-End Embedded Product Architecture", "Qt Group IR & 2026 Releases"))

    # -------------------------------------------------------------------------
    # CHART 09: Global Headcount Evolution & Reorganization Footprint
    # -------------------------------------------------------------------------
    hc_lbls = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A\n(Avg)", "YE25A\n(Post-IAR)", "Q3 26A\n(EoP)"]
    hc_vals = [445, 603, 732, 834, 958, 1136, 1002]
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    xh = np.arange(len(hc_lbls))
    c_hc = [BLUE]*4 + [NAVY, ORANGE, TEAL]
    bars = ax.bar(xh, hc_vals, width=0.56, color=c_hc, alpha=0.9)
    for i, b in enumerate(bars):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 18, f"{hc_vals[i]:,}", ha="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.annotate("-134 FTEs by Q3 26\n(€20M Reorg Underway)", xy=(6, 1002), xytext=(4.2, 1180),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.4), fontsize=8.5, fontweight="bold", color=RED)
    ax.set_xticks(xh)
    ax.set_xticklabels(hc_lbls, fontsize=8.8)
    ax.set_ylabel("Personnel (FTEs)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 1300)
    ax.set_title("Figure 9 — Workforce Expansion Through M&A & FY2026 Reorganization Right-Sizing", fontsize=11.3, fontweight="bold", pad=12)
    style_axes(ax)
    save_fig(fig, "chart_09_headcount_by_geography.png", "Qt Group FY2022–FY2025 Annual Reports (Note 5) and Q3 2026 Interim Report (p. 6; EoP headcount 1,002).")
    chart_log.append(("chart_09_headcount_by_geography.png", "Company 101", "Workforce Trajectory & Reorganization", "Qt Group Note 5 & Q3 2026"))

    # -------------------------------------------------------------------------
    # CHART 10: EBITA vs. Adjusted EBITA vs. IFRS EBIT Margins (FY21A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, adj_ebita_m, color=GREEN, marker="^", lw=2.2, ls="--", label="Adjusted EBITA Margin % (Ex-One-Off M&A/Reorg)")
    ax.plot(x, ebita_m, color=NAVY, marker="o", lw=2.4, label="Reported EBITA Margin % (Headline KPI)")
    ax.plot(x, ebit_m, color=SKY, marker="s", lw=2.0, label="IFRS Statutory EBIT Margin % (Post-PPA)")
    ax.axhline(25.0, color=RED, ls=":", lw=1.3, label="25.0% LTI Performance Share Plan Hurdle Gate")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    for i in (3, 4, 5, 6, 9):
        ax.text(x[i], ebita_m[i] + 1.3, f"{ebita_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Margin (% of Net Sales)", fontsize=10, fontweight="bold")
    ax.set_ylim(5, 42)
    ax.set_title("Figure 10 — Margin Inflection: Adjusted EBITA, Reported EBITA & IFRS EBIT (FY2021A–FY2030E)", fontsize=11.2, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    style_axes(ax)
    save_fig(fig, "chart_10_ebita_vs_ifrs_ebit_bridge.png", "Qt Group Audited Annual Reports (FY21A–FY25A); internal draft Income Statement FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_10_ebita_vs_ifrs_ebit_bridge.png", "Financial Analysis", "Adjusted EBITA vs. EBITA vs. IFRS EBIT Margins", "Qt Group Filings & Model"))

    # -------------------------------------------------------------------------
    # CHART 11: Operating Cost Structure (% of Sales) — Showing €20M Reorg Leverage
    # -------------------------------------------------------------------------
    mat_pct = [-float(ws_is[f"{c}8"].value) / float(ws_is[f"{c}5"].value) * 100 for c in ann_cols]
    pers_pct = [-float(ws_is[f"{c}11"].value) / float(ws_is[f"{c}5"].value) * 100 for c in ann_cols]
    oth_pct = [-float(ws_is[f"{c}14"].value) / float(ws_is[f"{c}5"].value) * 100 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.bar(x, pers_pct, width=0.58, color=NAVY, label="Personnel Expenses (% Sales, incl. SBC & FY26 Reorg)")
    ax.bar(x, oth_pct, width=0.58, bottom=pers_pct, color=BLUE, label="Other Operating Expenses (% Sales)")
    ax.bar(x, mat_pct, width=0.58, bottom=np.array(pers_pct) + np.array(oth_pct), color=SLATE, label="Materials & Services (% Sales)")
    tot_op = np.array(pers_pct) + np.array(oth_pct) + np.array(mat_pct)
    for i in range(len(ann_lbls)):
        ax.text(x[i], tot_op[i] + 1.2, f"{tot_op[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.axvline(4.5, color="#333333", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Operating Costs (% of Net Sales)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 96)
    ax.set_title("Figure 11 — Operating Cost Ratio Compression From EUR 20M Reorganization (FY2021A–FY2030E)", fontsize=11.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    style_axes(ax)
    save_fig(fig, "chart_11_opex_structure_and_reorg.png", "Qt Group Audited Annual Reports (FY21A–FY25A); internal draft Income Statement FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_11_opex_structure_and_reorg.png", "Financial Analysis", "Operating Expense Ratios & Reorg Leverage", "Qt Group Filings & Model"))

    # -------------------------------------------------------------------------
    # CHART 12: Levered Free Cash Flow & FCF Margin (FY21A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    c_fcf = [RED if v < 0 else (NAVY if i < 5 else TEAL) for i, v in enumerate(fcf)]
    bars = ax1.bar(x, fcf, width=0.58, color=c_fcf, alpha=0.9, label="Levered FCF (EUR M)")
    for i, b in enumerate(bars):
        y_off = 2.5 if fcf[i] >= 0 else -5.5
        ax1.text(b.get_x() + b.get_width()/2, fcf[i] + y_off, f"€{fcf[i]:.1f}", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axhline(0, color="#333333", lw=0.8)
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Levered Free Cash Flow (EUR M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(-15, max(fcf) * 1.22)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", lw=2.0, label="FCF Margin (%)")
    ax2.set_ylabel("FCF Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-10, 38)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 12 — Levered Free Cash Flow Generation & Margin Profile (FY2021A–FY2030E)", fontsize=11.3, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_12_free_cash_flow_and_conversion.png", "Qt Group Audited Cash Flow Statements (FY22 depressed by €23.3M LTI cash settlement); draft model FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_12_free_cash_flow_and_conversion.png", "Financial Analysis", "Levered Free Cash Flow & Margin", "Cash Flow Statement Tab"))

    # -------------------------------------------------------------------------
    # CHART 13: IFRS Net Income & Diluted EPS Trajectory (FY21A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
    bars = ax1.bar(x, ni, width=0.56, color=[NAVY]*5 + [BLUE]*5, alpha=0.88, label="IFRS Net Income (EUR M)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("IFRS Net Income (EUR M)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(ni) * 1.2)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, eps, color=GREEN, marker="D", lw=2.2, label="IFRS Diluted EPS (EUR)")
    for i, e in enumerate(eps):
        ax2.text(x[i], e + 0.12, f"€{e:.2f}", ha="center", fontsize=8.0, fontweight="bold", color=GREEN)
    ax2.set_ylabel("IFRS Diluted EPS (EUR / Share)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, max(eps) * 1.25)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 13 — IFRS Net Income & Diluted EPS Compounding (FY2021A–FY2030E)", fontsize=11.3, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_13_eps_and_net_income.png", "Qt Group Audited Annual Reports (Note 11); internal draft Income Statement FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_13_eps_and_net_income.png", "Financial Analysis", "IFRS Net Income & Diluted EPS", "Income Statement Tab"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Financial Scenarios (Revenue & EBITA Margin)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
    xp = np.arange(len(proj_lbls))
    for sc_name, col_s, ls_s in [("Bull", GREEN, "-"), ("Base", NAVY, "-"), ("Bear", RED, "--")]:
        ax1.plot(xp, scenarios[sc_name]["rev_proj"], marker="o", lw=2.2, color=col_s, ls=ls_s, label=f"{sc_name} ({scenarios[sc_name]['cagr_25_30']*100:.1f}% CAGR)")
        ax2.plot(xp, scenarios[sc_name]["ebita_margin_pct"], marker="s", lw=2.2, color=col_s, ls=ls_s, label=f"{sc_name} (FY30E: {scenarios[sc_name]['ebita_margin_pct'][-1]:.1f}%)")
    ax1.set_xticks(xp); ax1.set_xticklabels(proj_lbls, fontsize=8.8)
    ax1.set_ylabel("Net Sales (EUR M)", fontsize=9.5, fontweight="bold")
    ax1.set_title("Projected Net Sales by Scenario", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    style_axes(ax1)
    ax2.axhline(25.0, color=SLATE, ls=":", lw=1.2)
    ax2.set_xticks(xp); ax2.set_xticklabels(proj_lbls, fontsize=8.8)
    ax2.set_ylabel("EBITA Margin (%)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Projected EBITA Margin by Scenario", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    style_axes(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating Pathways (FY2026E–FY2030E)", fontsize=11.5, fontweight="bold", y=0.99)
    save_fig(fig, "chart_14_scenario_comparison_rev_ebita.png", "Internal draft Scenarios tab audited across Case=1 (Bear), Case=2 (Base), and Case=3 (Bull) [ASSUMPTION].")
    chart_log.append(("chart_14_scenario_comparison_rev_ebita.png", "Scenario Analysis", "Bear/Base/Bull Revenue & EBITA Margin Comparison", "Scenarios Tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Addressable Market Sizing (TAM / SAM / SOM) [ASSUMPTION]
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    cats = ["Global Embedded Tools\n& QA TAM (2028E)", "Commercial Embedded UI,\nMCU Compiler & QA SAM", "Qt Group LTM Q3 26A\nRevenue (SOM ~6% SAM)"]
    vals_m = [11.0, 4.0, 0.243]
    cols_m = [SKY, BLUE, NAVY]
    y_m = np.arange(len(cats))
    bars = ax.barh(y_m, vals_m, height=0.52, color=cols_m, alpha=0.9)
    lbls_m = ["~€11.0B (~9–11% CAGR)", "~€4.0B (UI €1.2B | MCU €0.9B | QA €1.6B)", "€0.243B (€242.8M; ~6.1% Commercial SAM)"]
    for i, b in enumerate(bars):
        ax.text(b.get_width() + 0.2, b.get_y() + b.get_height()/2, lbls_m[i], va="center", fontsize=9.0, fontweight="bold", color=NAVY)
    ax.set_yticks(y_m)
    ax.set_yticklabels(cats, fontsize=9.2, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, 15.8)
    ax.set_xlabel("Market Size (EUR Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 15 — Addressable Embedded Software & QA Market Opportunity [ASSUMPTION]", fontsize=11.3, fontweight="bold", pad=12)
    style_axes(ax)
    save_fig(fig, "chart_15_tam_sam_som_opportunity.png", "Synthesized from Mordor Intelligence / IDC embedded software benchmarks cited in Qt IR & analyst estimates [ASSUMPTION].")
    chart_log.append(("chart_15_tam_sam_som_opportunity.png", "Industry & Market", "TAM / SAM / SOM Market Opportunity", "Qt IR & Analyst Estimates [ASSUMPTION]"))

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Positioning Matrix (Platform Breadth vs. Safety/MCU)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    comp_pts = [
        ("Qt Group + IAR", 9.0, 8.8, 340, NAVY, True),
        ("Green Hills", 4.5, 9.0, 140, SLATE, False),
        ("Elektrobit / Vector", 5.5, 8.2, 180, SLATE, False),
        ("Rightware (Kanzi)", 3.5, 6.2, 130, ORANGE, False),
        ("LVGL / TouchGFX", 3.0, 5.2, 130, ORANGE, False),
        ("Perforce / Coverity", 4.2, 7.4, 150, BLUE, False),
        ("SmartBear / Tricentis", 5.2, 3.8, 160, BLUE, False),
        ("Flutter / Electron", 6.5, 2.2, 180, RED, False),
        ("Android Auto (AAOS)", 4.8, 3.0, 170, RED, False),
    ]
    for name, cx, cy, sz, col_c, is_qt in comp_pts:
        ax.scatter(cx, cy, s=sz, color=col_c, alpha=0.88, edgecolors="white", lw=1.5, zorder=3)
        dy = -0.55 if name in ("Qt Group + IAR", "Green Hills") else 0.35
        ax.text(cx, cy + dy, name, ha="center", va="center", fontsize=8.5, fontweight="bold" if is_qt else "normal", color=NAVY if is_qt else "#333333")
    ax.axvline(5.5, color="#CBD5E1", ls="--", lw=1.0)
    ax.axhline(5.5, color="#CBD5E1", ls="--", lw=1.0)
    ax.set_xlim(1.5, 10.2); ax.set_ylim(1.0, 10.0)
    ax.set_xlabel("End-to-End Platform Breadth (Design -> UI -> Compiler -> Automated QA)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Embedded Safety Certification & Multi-Silicon MCU Depth", fontsize=9.5, fontweight="bold")
    ax.set_title("Figure 16 — Competitive Positioning Matrix: Embedded Software Toolchain Landscape", fontsize=11.3, fontweight="bold", pad=12)
    style_axes(ax)
    save_fig(fig, "chart_16_competitive_positioning_matrix.png", "Analyst competitive assessment based on Qt Group FY2025 Annual Report, IAR product scope, and peer disclosures [ASSUMPTION].")
    chart_log.append(("chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Competitive Positioning Matrix", "Analyst Assessment [ASSUMPTION]"))

    # -------------------------------------------------------------------------
    # CHART 17: Post-IAR Balance Sheet Deleveraging Pathway (FY21A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
    w = 0.36
    ax1.bar(x - w/2, debt, width=w, color=RED, alpha=0.82, label="Total Gross Debt incl. Leases (EUR M)")
    ax1.bar(x + w/2, cash, width=w, color=GREEN, alpha=0.85, label="Cash & Cash Equivalents (EUR M)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Balance Sheet Cash / Debt (EUR M)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, max(cash) * 1.18)
    style_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, nd_ebitda, color=NAVY, marker="o", lw=2.2, label="Net Debt / IFRS EBITDA (x)")
    ax2.axhline(0, color="#333333", ls=":", lw=1.0)
    for i in (3, 4, 5, 6, 7):
        ax2.text(x[i], nd_ebitda[i] + 0.18, f"{nd_ebitda[i]:.1f}x", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Net Debt / EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.set_ylim(-3.0, 2.6)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 17 — Post-IAR Deleveraging Pathway: Return to Net Cash by FY2027E–FY2028E", fontsize=11.3, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    save_fig(fig, "chart_17_deleveraging_and_debt_maturity.png", "Qt Group Audited Balance Sheets (FY21A–FY25A, Note 20 maturity); internal draft Balance Sheet FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_17_deleveraging_and_debt_maturity.png", "Balance Sheet & Credit", "Post-IAR Deleveraging & Net Debt/EBITDA", "Balance Sheet Tab"))

    # -------------------------------------------------------------------------
    # CHART 18: Top Shareholders & Ownership Structure (June 30, 2026)
    # -------------------------------------------------------------------------
    sh_lbls = ["Ingman Group\n(Board Chair Anchor)", "SEB (Nominee /\nForeign Inst.)", "Ilmarinen\nPension", "Varma\nPension", "Elo\nPension", "Juha Varelius\n(CEO)", "Other Top 10\n(Uhari/VER/Citi/Evli)", "Free Float /\n48k+ Retail & Inst."]
    sh_pcts = [21.6, 11.1, 5.4, 3.0, 1.6, 1.6, 4.7, 51.0]
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    y_sh = np.arange(len(sh_lbls))
    c_sh = [NAVY, BLUE, TEAL, TEAL, TEAL, GREEN, SKY, SLATE]
    bars = ax.barh(y_sh, sh_pcts, height=0.6, color=c_sh, alpha=0.9)
    for i, b in enumerate(bars):
        ax.text(b.get_width() + 0.8, b.get_y() + b.get_height()/2, f"{sh_pcts[i]:.1f}%", va="center", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.set_yticks(y_sh); ax.set_yticklabels(sh_lbls, fontsize=8.6)
    ax.invert_yaxis()
    ax.set_xlim(0, 60)
    ax.set_xlabel("Share of Votes & Outstanding Shares (%)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 18 — Qt Group Shareholder Base & Governance Alignment (As of June 30, 2026)", fontsize=11.3, fontweight="bold", pad=12)
    style_axes(ax)
    save_fig(fig, "chart_18_ownership_structure.png", "Qt Group Half-Year Report Jan–Jun 2026 (p. 17, Euroclear Finland Oy register; 48,405 shareholders).")
    chart_log.append(("chart_18_ownership_structure.png", "Governance", "Top Shareholders & Ownership Structure", "Q2 2026 Half-Year Report"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY ⭐): DCF Sensitivity 5x5 Heatmap (Float-safe fmt='.2f')
    # -------------------------------------------------------------------------
    wacc_ax = [float(ws_dcf[f"B{r}"].value) * 100 for r in range(71, 76)]
    tg_ax = [float(ws_dcf[f"{c}70"].value) * 100 for c in ["C", "D", "E", "F", "G"]]
    mat_px = np.array([[float(ws_dcf[f"{c}{r}"].value) for c in ["C", "D", "E", "F", "G"]] for r in range(71, 76)], dtype=float)
    df_sens = pd.DataFrame(mat_px, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in tg_ax])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_sens, annot=True, fmt=".2f", cmap="RdYlGn", center=spot_px * 1.35,
                cbar_kws={"label": "Implied Share Price (EUR)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Highlight center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold", labelpad=8)
    ax.set_title("Figure 28 — DCF Sensitivity Matrix: Implied Share Price (EUR / Share; Spot = €29.62)", fontsize=11.3, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF tab (live 5x5 SUMPRODUCT grid; Base WACC 9.12%, Base g 2.50% -> €45.45/sh highlighted).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation (CORE)", "DCF 5x5 Sensitivity Heatmap (WACC x g)", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C48"].value)
    pv_tv = float(ws_dcf["C47"].value)
    ev_dcf = float(ws_dcf["C49"].value)
    g_debt = float(ws_dcf["C15"].value)
    g_cash = float(ws_dcf["C18"].value)
    eq_dcf = float(ws_dcf["C55"].value)
    dcf_px = float(ws_dcf["C56"].value)

    wf_lbls = ["PV of 5Y\nExplicit UFCF", "PV of Terminal\nValue (77.8%)", "Implied\nEnterprise Value", "Less: Gross\nDebt (Q3 26)", "Plus: Cash &\nEquiv. (Q3 26)", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, ev_dcf, -g_debt, g_cash, eq_dcf]
    wf_bots = [0, pv_ufcf, 0, ev_dcf - g_debt, ev_dcf - g_debt, 0]
    wf_h = [pv_ufcf, pv_tv, ev_dcf, g_debt, g_cash, eq_dcf]
    wf_cols = [BLUE, TEAL, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, wf_h, bottom=wf_bots, width=0.56, color=wf_cols, alpha=0.9)
    for i in range(len(wf_lbls)):
        top_y = wf_bots[i] + wf_h[i]
        sign = "-" if wf_vals[i] < 0 else ("+" if i in (1, 4) else "")
        extra = f"\n(€{dcf_px:.2f}/sh)" if i == 5 else ""
        ax.text(xw[i], top_y + 22, f"{sign}€{abs(wf_vals[i]):,.1f}M{extra}", ha="center", va="bottom", fontsize=8.4, fontweight="bold", color=NAVY)
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.6)
    ax.set_ylabel("EUR Millions", fontsize=10, fontweight="bold")
    ax.set_ylim(0, ev_dcf * 1.18)
    ax.set_title("Figure 29 — Base Case Perpetuity DCF Enterprise-to-Equity Valuation Bridge (EUR M)", fontsize=11.3, fontweight="bold", pad=12)
    style_axes(ax)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal draft DCF tab (WACC 9.12%, g 2.50%, Q3 2026 Balance Sheet cash €50.2M & gross debt €126.7M; 25.498M diluted shares).")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation", "DCF Enterprise-to-Equity Value Bridge Waterfall", "DCF Tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Comparable Companies — Rule of 40 vs. EV/EBITDA Scatter
    # -------------------------------------------------------------------------
    p_names, p_r40, p_eveb = [], [], []
    for r in range(6, 16):
        nm = str(ws_comps[f"B{r}"].value).split("(")[-1].replace(")", "")
        p_names.append(nm)
        p_r40.append(float(ws_comps[f"N{r}"].value) * 100)
        p_eveb.append(float(ws_comps[f"L{r}"].value))
    qt_r40_27 = float(ws_comps["N25"].value) * 100
    qt_eveb_27 = float(ws_comps["L25"].value)

    fig, ax = plt.subplots(figsize=(8.6, 4.9))
    ax.scatter(p_r40, p_eveb, s=95, color=BLUE, alpha=0.85, edgecolors="white", lw=1.2, label="10 Software Peers (LTM)")
    for nm, rx, ry in zip(p_names, p_r40, p_eveb):
        ax.text(rx + 0.9, ry + 0.5, nm, fontsize=8.2, color="#333333")
    ax.scatter([qt_r40_27], [qt_eveb_27], s=200, color=RED, marker="*", zorder=5, label=f"Qt Group FY27E ({qt_r40_27:.1f}% R40, {qt_eveb_27:.1f}x)")
    ax.annotate("Qt Group (FY27E)\nDeep Discount to Peers", xy=(qt_r40_27, qt_eveb_27), xytext=(qt_r40_27 - 14, qt_eveb_27 - 4),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.4), fontsize=8.5, fontweight="bold", color=RED)
    # Trendline
    m_sl, b_int = np.polyfit(p_r40, p_eveb, 1)
    xs_fit = np.linspace(min(p_r40) - 2, max(p_r40) + 2, 50)
    ax.plot(xs_fit, m_sl * xs_fit + b_int, color=SLATE, ls="--", lw=1.2, alpha=0.7, label="Peer Trendline")
    ax.set_xlabel("Rule of 40 (YoY Revenue Growth % + EBITDA Margin %)", fontsize=9.8, fontweight="bold")
    ax.set_ylabel("EV / EBITDA Multiple (x)", fontsize=9.8, fontweight="bold")
    ax.set_title("Figure 30 — Peer Valuation Regression: Rule of 40 vs. EV / EBITDA", fontsize=11.3, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_axes(ax)
    save_fig(fig, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance (2026-11-27) & Comparable Companies tab; Qt Group shown on FY2027E post-reorg normalized basis.")
    chart_log.append(("chart_30_comps_growth_vs_multiple.png", "Valuation", "Comps Rule of 40 vs. EV/EBITDA Regression", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & EV/Revenue)
    # -------------------------------------------------------------------------
    p_evrev = [float(ws_comps[f"K{r}"].value) for r in range(6, 16)]
    qt_evrev_27 = float(ws_comps["K25"].value)
    all_lbls = p_names + ["QTCOM\n(FY27E)"]
    all_eveb = p_eveb + [qt_eveb_27]
    all_evr = p_evrev + [qt_evrev_27]
    euro_med_eb = float(ws_comps["L22"].value)
    euro_med_r = float(ws_comps["K22"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5))
    xp_c = np.arange(len(all_lbls))
    c_bar = [BLUE]*6 + [SKY]*4 + [RED]
    ax1.bar(xp_c, all_eveb, color=c_bar, width=0.62, alpha=0.9)
    ax1.axhline(euro_med_eb, color=NAVY, ls="--", lw=1.4, label=f"Euro/Nordic Median: {euro_med_eb:.1f}x")
    ax1.set_xticks(xp_c); ax1.set_xticklabels(all_lbls, rotation=40, ha="right", fontsize=7.8)
    ax1.set_ylabel("EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax1.set_title("EV / EBITDA Comparison", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    style_axes(ax1)

    ax2.bar(xp_c, all_evr, color=c_bar, width=0.62, alpha=0.9)
    ax2.axhline(euro_med_r, color=NAVY, ls="--", lw=1.4, label=f"Euro/Nordic Median: {euro_med_r:.1f}x")
    ax2.set_xticks(xp_c); ax2.set_xticklabels(all_lbls, rotation=40, ha="right", fontsize=7.8)
    ax2.set_ylabel("EV / Revenue (x)", fontsize=9.5, fontweight="bold")
    ax2.set_title("EV / Revenue Comparison", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    style_axes(ax2)
    fig.suptitle("Figure 31 — Trading Multiples Benchmark: Qt Group (FY27E) vs. European/Nordic & Global Peers", fontsize=11.3, fontweight="bold", y=0.99)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (2026-11-27) & Comparable Companies tab (Blue=Euro/Nordic 6 peers; Sky=Global 4 peers; Red=QTCOM.HE FY27E).")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation", "Peer EV/EBITDA & EV/Revenue Multiples Bar", "Comparable Companies Tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY ⭐): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "DCF Perpetuity (50% Wt)\n[8.6%–9.6% WACC | 2.0%–3.0% g]",
        "Trading Comps EV/EBITDA (50% Wt)\n[12.0x–16.0x FY27E EBITDA]",
        "DCF Exit Multiple (Cross-Check)\n[13.0x–15.0x FY30E EBITDA]",
        "Trading Comps EV/Rev (Cross-Check)\n[3.6x–4.8x FY27E Revenue]",
        "Trading Comps Fwd P/E (Cross-Check)\n[18.0x–24.0x FY27E EPS]",
        "Precedent Software M&A (0% Wt)*\n[16.0x–20.0x FY27E EBITDA]",
        "52-Week Trading Range\n[Nasdaq Helsinki]",
    ]
    ff_lows = [float(ws_val[f"C{r}"].value) for r in range(20, 26)] + [18.04]
    ff_highs = [float(ws_val[f"E{r}"].value) for r in range(20, 26)] + [37.74]
    ff_mids = [float(ws_val[f"D{r}"].value) for r in range(20, 26)] + [spot_px]
    ff_cols = [NAVY, BLUE, TEAL, SKY, SKY, ORANGE, SLATE]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    yf_pos = np.arange(len(ff_methods))
    for i in range(len(ff_methods)):
        ax.barh(i, ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], alpha=0.85)
        ax.scatter(ff_mids[i], i, color="white", edgecolors="#111111", s=45, zorder=4)
        ax.text(ff_lows[i] - 0.8, i, f"€{ff_lows[i]:.2f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color="#222222")
        ax.text(ff_highs[i] + 0.8, i, f"€{ff_highs[i]:.2f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color="#222222")
    ax.axvline(spot_px, color=RED, ls="--", lw=1.9, label=f"Spot Price (2026-11-27): €{spot_px:.2f}")
    ax.axvline(tgt_px, color=GREEN, ls="-", lw=2.1, label=f"12M Target Price: €{tgt_px:.2f} (+45.2%)")
    ax.set_yticks(yf_pos)
    ax.set_yticklabels(ff_methods, fontsize=8.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(11, 66)
    ax.set_xlabel("Implied Equity Value Per Share (EUR)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 32 — Qt Group (QTCOM.HE) Valuation Football Field Summary", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    style_axes(ax)
    save_fig(fig, "chart_32_valuation_football_field.png", "Internal draft Valuation Summary tab & Yahoo Finance 52W range (*Precedent M&A 0% weight cross-check only).")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation (CORE)", "Valuation Football Field", "Valuation Summary Tab"))

    # -------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Share Prices & Prob-Weighted EV
    # -------------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(20% Prob)", "Current Spot\n(2026-11-27)", "Prob-Weighted\nExpected Value", "Base Case Target\n(60% Prob; Rounded €43)", "Bull Case\n(20% Prob)"]
    sc_vals = [float(ws_val["F31"].value), spot_px, float(ws_val["G34"].value), tgt_raw, float(ws_val["F33"].value)]
    sc_cols = [RED, SLATE, TEAL, NAVY, GREEN]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xs_p = np.arange(len(sc_lbls))
    bars = ax.bar(xs_p, sc_vals, width=0.52, color=sc_cols, alpha=0.9)
    ax.axhline(spot_px, color=RED, ls="--", lw=1.2, alpha=0.7)
    for i, b in enumerate(bars):
        pct = (sc_vals[i] / spot_px - 1) * 100
        pct_s = f"\n({pct:+.1f}%)" if i != 1 else "\n(Anchor)"
        ax.text(b.get_x() + b.get_width()/2, sc_vals[i] + 1.2, f"€{sc_vals[i]:.2f}{pct_s}", ha="center", va="bottom", fontsize=8.6, fontweight="bold", color=NAVY)
    ax.set_xticks(xs_p); ax.set_xticklabels(sc_lbls, fontsize=8.6)
    ax.set_ylabel("Implied Share Price (EUR)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(sc_vals) * 1.22)
    ax.set_title("Figure 33 — Risk/Reward Skew: Bear, Base, Bull & Probability-Weighted Target Prices", fontsize=11.3, fontweight="bold", pad=12)
    style_axes(ax)
    save_fig(fig, "chart_33_scenario_implied_prices.png", "Internal draft Valuation Summary & Scenarios tabs (20% Bear €23.47 / 60% Base €42.56 / 20% Bull €60.40 -> €42.31 PWV).")
    chart_log.append(("chart_33_scenario_implied_prices.png", "Valuation", "Bear / Base / Bull Implied Share Prices", "Valuation Summary Tab"))

    # -------------------------------------------------------------------------
    # Verify all generated PNGs & write chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "QT GROUP OYJ (QTCOM.HE) — INITIATING COVERAGE CHART INDEX",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Charts Generated: {len(chart_log)}",
        "=" * 88,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, sec, desc, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname} | Section: {sec} | {desc} | Source: {src} | {w_px}x{h_px}px ({kb:.1f} KB)")

    lines += [
        "",
        "=" * 88,
        "INTENTIONALLY OMITTED CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Cohort / Net Dollar Retention (NDR) Waterfall: Qt Group does not disclose cohort-level NDR/GRR or CAC payback in statutory IFRS filings.",
        "- Vertical End-Market Revenue Time Series: Qt Group reports a single operating segment without audited annual vertical splits (Auto/Medical shares are cited qualitatively in prose only).",
        "- Quarterly Historical Valuation Multiples (5Y Forward P/E series): Historical street consensus time-series feeds (FactSet/Bloomberg) require paid subscriptions and are not fabricated.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(chart_log)} institutional 300 DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
