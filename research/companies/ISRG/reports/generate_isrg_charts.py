#!/usr/bin/env python3
"""
Intuitive Surgical, Inc. (NASDAQ: ISRG) — Task 4 Publication-Grade Chart Generator (20 Charts, 300 DPI)
Reads verified cached values directly from recalculated ISRG_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified historical price CSVs (ISRG_price_history.csv, SPY_price_history.csv).
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

BASE_DIR = Path("research/companies/ISRG")
MODEL_PATH = BASE_DIR / "models/ISRG_Financial_Model_2026-11-28.xlsx"
DATA_DIR = BASE_DIR / "data"
OUT_DIR = BASE_DIR / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Color Palette
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.color"] = "#E6E6E6"
plt.rcParams["grid.linestyle"] = "--"
plt.rcParams["grid.alpha"] = 0.8

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2B8C8C"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
LTGRAY = "#BFBFBF"
GOLD = "#D9A441"
DPI = 300


def save_fig(fig, filename, source_text):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cc = wb["Comparable Companies"]
    ws_vs = wb["Valuation Summary"]

    # Annual columns (skip LTM col 7 for clean annual time series FY21A..FY25A + FY26E..FY31E)
    ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ANN_YRS = [ws_is.cell(4, c).value for c in ANN_COLS]  # 11 annual periods; index 4 = FY2025A
    LAST_ACT = 4

    def get_row(ws, row, cols=ANN_COLS):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    # Core extracted series
    rev_tot = get_row(ws_is, 7)
    rev_ia = get_row(ws_rev, 6)
    rev_sys = get_row(ws_rev, 9)
    rev_svc = get_row(ws_rev, 13)
    rev_us = get_row(ws_rev, 23)
    rev_ous = get_row(ws_rev, 25)
    rev_rec = get_row(ws_rev, 19)
    rev_rec_pct = [r / t * 100 for r, t in zip(rev_rec, rev_tot)]

    rev_gr = [None] + [(rev_tot[i] / rev_tot[i - 1] - 1) * 100 for i in range(1, len(rev_tot))]
    gm_pct = [v * 100 for v in get_row(ws_is, 13)]
    ebit_pct = [v * 100 for v in get_row(ws_is, 21)]
    ng_ebit_pct = [v * 100 for v in get_row(ws_is, 42)]
    ebitda = get_row(ws_is, 36)
    gaap_eps = get_row(ws_is, 33)
    ng_eps = get_row(ws_is, 44)
    sga_pct = [v * 100 for v in get_row(ws_is, 18)]
    rd_pct = [v * 100 for v in get_row(ws_is, 19)]

    fcf = get_row(ws_cf, 34)
    ec_fcf = get_row(ws_cf, 36)
    fcf_m = [v * 100 for v in get_row(ws_cf, 35)]
    ec_fcf_m = [v * 100 for v in get_row(ws_cf, 37)]
    tot_cash = get_row(ws_bs, 39)
    buybacks = [-v for v in get_row(ws_cf, 26)]

    dv_ib = get_row(ws_rev, 31)
    ion_ib = get_row(ws_rev, 34)
    dv_proc = get_row(ws_rev, 33)
    ion_proc = get_row(ws_rev, 35)

    curr_px = float(ws_dcf["C8"].value)
    target_px = float(ws_vs["C12"].value)
    blended_px = float(ws_vs["C11"].value)

    chart_log = []

    def log_chart(fname, title, section, source):
        chart_log.append((fname, title, section, source))

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M ISRG vs SPY + 50/200 DMA + Target)
    # -------------------------------------------------------------------------
    isrg_df = pd.read_csv(DATA_DIR / "ISRG_price_history.csv", index_col=0, parse_dates=True)
    spy_df = pd.read_csv(DATA_DIR / "SPY_price_history.csv", index_col=0, parse_dates=True)
    isrg_df.index = pd.to_datetime(isrg_df.index, utc=True).tz_localize(None)
    spy_df.index = pd.to_datetime(spy_df.index, utc=True).tz_localize(None)
    cutoff = isrg_df.index.max() - pd.DateOffset(months=24)
    i24 = isrg_df.loc[isrg_df.index >= cutoff].copy()
    s24 = spy_df.reindex(i24.index).ffill()
    i24["DMA50"] = isrg_df["Close"].rolling(50).mean().reindex(i24.index)
    i24["DMA200"] = isrg_df["Close"].rolling(200).mean().reindex(i24.index)
    spy_rebased = s24["Close"] / s24["Close"].iloc[0] * i24["Close"].iloc[0]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [3.5, 1]}, sharex=True)
    ax1.plot(i24.index, i24["Close"], color=NAVY, lw=2.0, label=f"ISRG Close (${curr_px:.2f})")
    ax1.plot(i24.index, i24["DMA50"], color=ORANGE, lw=1.1, ls="--", label="50-Day MA")
    ax1.plot(i24.index, i24["DMA200"], color=TEAL, lw=1.1, ls="-.", label="200-Day MA")
    ax1.plot(i24.index, spy_rebased, color=GRAY, lw=1.2, alpha=0.75, label="S&P 500 (SPY, Rebased)")
    ax1.axhline(target_px, color=RED, lw=1.3, ls=":", label=f"12M Target Price (${target_px:.0f} — HOLD)")
    ax1.set_ylabel("Share Price ($)", fontsize=10, fontweight="bold")
    ax1.set_title("Figure 1 — ISRG 24-Month Stock Price Performance vs. S&P 500 (Rebased)", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.3, ncol=2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2.bar(i24.index, i24["Volume"] / 1e6, color=LTBLUE, alpha=0.7, width=1.5)
    ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily historical prices through 2026-11-27; Target Price [ASSUMPTION].")
    log_chart("chart_01_stock_price_performance.png", "Figure 1 — 24-Month Stock Price Performance vs. S&P 500", "Page 1 / Executive Summary", "Yahoo Finance (2026-11-27)")

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth % (FY2021A–FY2031E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    x = np.arange(len(ANN_YRS))
    bar_colors = [NAVY if i <= LAST_ACT else BLUE for i in range(len(ANN_YRS))]
    bars = ax1.bar(x, [v / 1000 for v in rev_tot], color=bar_colors, width=0.62, alpha=0.92, label="Total Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.35, f"${rev_tot[i]/1000:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.text(LAST_ACT + 0.65, max(rev_tot) / 1000 * 1.07, "Projected (Base Case) →", fontsize=8.8, color="#595959", fontweight="bold")
    ax1.set_ylim(0, max(rev_tot) / 1000 * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    valid_x = x[1:]
    valid_g = rev_gr[1:]
    ax2.plot(valid_x, valid_g, color=ORANGE, marker="o", lw=2.0, markersize=5.5, label="YoY Growth %")
    for xi, gi in zip(valid_x, valid_g):
        ax2.text(xi, gi + 1.0, f"{gi:.1f}%", ha="center", va="bottom", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(0, 32)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 2 — Total Revenue ($B) & YoY Growth Trajectory (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=9)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_02_revenue_and_growth.png", "FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION].")
    log_chart("chart_02_revenue_and_growth.png", "Figure 2 — Total Revenue & YoY Growth Trajectory", "Financial Performance", "10-K / Model Base Case")

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Product / Service Line (Stacked Area)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(
        x,
        [v / 1000 for v in rev_ia],
        [v / 1000 for v in rev_sys],
        [v / 1000 for v in rev_svc],
        labels=["Instruments & Accessories (59% LTM)", "Systems incl. Op. Leases (25% LTM)", "Services (16% LTM)"],
        colors=[NAVY, BLUE, TEAL],
        alpha=0.88,
    )
    ax.axvline(LAST_ACT, color="#333333", ls="--", lw=1.2)
    ax.text(LAST_ACT + 0.15, max(rev_tot) / 1000 * 0.96, "Projected (Base Case) →", fontsize=9, fontweight="bold", color="#333333")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Figure 3 — Revenue by Product & Service Line (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2023 & FY2025 Form 10-K (ASC 280 disaggregation); FY2026E–FY2031E Base Case [ASSUMPTION].")
    log_chart("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Product & Service Line (Stacked Area)", "Financial Performance (Core)", "10-K / Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (Stacked Bar + OUS % Share)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    w = 0.62
    us_b = np.array(rev_us) / 1000
    ous_b = np.array(rev_ous) / 1000
    ous_pct = ous_b / (us_b + ous_b) * 100
    ax1.bar(x, us_b, w, color=NAVY, label="United States (U.S.)")
    ax1.bar(x, ous_b, w, bottom=us_b, color=LTBLUE, label="Outside of the U.S. (OUS)")
    ax1.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, ous_pct, color=ORANGE, marker="s", lw=2.0, markersize=5, label="OUS Share of Revenue (%)")
    for xi, op in zip(x, ous_pct):
        ax2.text(xi, op + 0.9, f"{op:.1f}%", ha="center", va="bottom", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylim(20, 48)
    ax2.set_ylabel("OUS Mix (% of Total Revenue)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 4 — Revenue by Geography: U.S. vs. OUS Mix Expansion (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION].")
    log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography (Stacked Bar)", "Financial Performance (Core)", "10-K / Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 05: Recurring Revenue Durability (Recurring vs. Capital Systems)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    rec_b = np.array(rev_rec) / 1000
    cap_b = (np.array(rev_tot) - np.array(rev_rec)) / 1000
    ax1.bar(x, rec_b, w, color=TEAL, label="Recurring Revenue (I&A + Services + Op. Leases)")
    ax1.bar(x, cap_b, w, bottom=rec_b, color=LTGRAY, label="Non-Recurring Outright System Sales")
    ax1.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, rev_rec_pct, color=NAVY, marker="o", lw=2.2, label="Recurring Revenue %")
    for xi, rp in zip(x, rev_rec_pct):
        ax2.text(xi, rp + 1.1, f"{rp:.0f}%", ha="center", va="bottom", fontsize=8.2, color=NAVY, fontweight="bold")
    ax2.set_ylim(60, 96)
    ax2.set_ylabel("Recurring % of Total Revenue", fontsize=10, fontweight="bold", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 5 — Razor-and-Razorblade Durability: Recurring Revenue Mix (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_05_recurring_revenue_mix.png", "FY2023 & FY2025 Form 10-K (Recurring Revenue disclosure); FY2026E–FY2031E [ASSUMPTION].")
    log_chart("chart_05_recurring_revenue_mix.png", "Figure 5 — Recurring Revenue Mix", "Business Model", "10-K / Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 06: Global Installed Base Expansion (da Vinci & Ion)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(x - 0.18, dv_ib, width=0.36, color=NAVY, label="da Vinci Installed Base (Left Axis)")
    ax1.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax1.set_ylabel("da Vinci Systems (Ending Fleet)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.bar(x + 0.18, ion_ib, width=0.36, color=GREEN, alpha=0.88, label="Ion Endoluminal Installed Base (Right Axis)")
    ax2.set_ylabel("Ion Systems (Ending Fleet)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 6 — Global Robotic Installed Base: da Vinci & Ion Fleet Expansion (FY2021A–FY2031E)", fontsize=12.2, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_06_installed_base_trajectory.png", "FY2023 & FY2025 Form 10-K, Q3 2026 Form 8-K (12,094 da Vinci & 1,152 Ion at Q3'26); projections [ASSUMPTION].")
    log_chart("chart_06_installed_base_trajectory.png", "Figure 6 — Global Robotic Installed Base (da Vinci & Ion)", "Company & Operations", "10-K / 8-K / Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 07: Procedure Volumes (da Vinci & Ion)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.plot(x, np.array(dv_proc) / 1000, color=NAVY, marker="o", lw=2.4, markersize=6, label="da Vinci Procedures (Millions, Left)")
    for i in [0, 2, 4, 5, 7, 10]:
        ax1.text(x[i], dv_proc[i] / 1000 + 0.25, f"{dv_proc[i]/1000:.2f}M", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax1.set_ylabel("da Vinci Procedures (Millions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 7.8)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.bar(x, ion_proc, width=0.45, color=GREEN, alpha=0.45, label="Ion Biopsy Procedures (Thousands, Right)")
    ax2.set_ylabel("Ion Biopsy Procedures (Thousands)", fontsize=10, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 620)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 7 — Global Robotic Procedure Growth: da Vinci (M) & Ion (K) (FY2021A–FY2031E)", fontsize=12.2, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_07_procedure_volumes.png", "FY2023 & FY2025 Form 10-K, Q3 2026 guidance (+14-15% FY26E); FY2026E–FY2031E [ASSUMPTION].")
    log_chart("chart_07_procedure_volumes.png", "Figure 7 — Global Procedure Volumes (da Vinci & Ion)", "Company & Operations", "10-K / Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 08: FY2025 da Vinci Procedures by Specialty & Geography (Exact 10-K)
    # -------------------------------------------------------------------------
    specs = ["General Surgery", "Gynecology", "Urology", "Other\n(Thoracic/Cardiac/TORS)"]
    us_25 = [1250, 468, 201, 93]
    ous_25 = [334, 181, 507, 119]
    us_gr = [18, 11, 8, 11]
    ous_gr = [31, 28, 16, 27]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.5))
    ys = np.arange(len(specs))
    ax1.barh(ys - 0.18, us_25, height=0.35, color=NAVY, label="U.S. (2,012K Total)")
    ax1.barh(ys + 0.18, ous_25, height=0.35, color=LTBLUE, label="OUS (1,141K Total)")
    for i, (u, o) in enumerate(zip(us_25, ous_25)):
        ax1.text(u + 20, i - 0.18, f"{u:,}K", va="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax1.text(o + 20, i + 0.18, f"{o:,}K", va="center", fontsize=8.3, color=BLUE, fontweight="bold")
    ax1.set_yticks(ys)
    ax1.set_yticklabels(specs, fontsize=9)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 1500)
    ax1.set_xlabel("FY2025 Procedures (Thousands)", fontsize=9.5, fontweight="bold")
    ax1.set_title("FY2025 Volume by Specialty & Region", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.barh(ys - 0.18, us_gr, height=0.35, color=NAVY, label="U.S. YoY Growth %")
    ax2.barh(ys + 0.18, ous_gr, height=0.35, color=ORANGE, label="OUS YoY Growth %")
    for i, (ug, og) in enumerate(zip(us_gr, ous_gr)):
        ax2.text(ug + 0.6, i - 0.18, f"+{ug}%", va="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax2.text(og + 0.6, i + 0.18, f"+{og}%", va="center", fontsize=8.3, color=ORANGE, fontweight="bold")
    ax2.set_yticks(ys)
    ax2.set_yticklabels([""] * len(specs))
    ax2.invert_yaxis()
    ax2.set_xlim(0, 39)
    ax2.set_xlabel("FY2025 YoY Procedure Growth (%)", fontsize=9.5, fontweight="bold")
    ax2.set_title("FY2025 Growth Rate: OUS Outpaces U.S.", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 8 — FY2025 da Vinci Procedure Disaggregation (3,153K Total, +18% YoY)", fontsize=12.5, fontweight="bold", y=1.01)
    fig.tight_layout(rect=(0, 0.04, 1, 0.97))
    save_fig(fig, "chart_08_procedure_specialty_mix.png", "Intuitive Surgical FY2025 Form 10-K (filed 2026-02-03), Item 7 MD&A.")
    log_chart("chart_08_procedure_specialty_mix.png", "Figure 8 — FY2025 da Vinci Procedures by Specialty & Region", "Company & Operations", "FY2025 Form 10-K")

    # -------------------------------------------------------------------------
    # CHART 10: Gross Margin & GAAP vs. Non-GAAP Operating Margin Trajectory
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.plot(x, gm_pct, color=NAVY, marker="o", lw=2.3, label="GAAP Gross Margin %")
    ax.plot(x, ng_ebit_pct, color=GREEN, marker="s", lw=2.1, ls="--", label="Non-GAAP Operating Margin % (Ex-SBC & Litigation)")
    ax.plot(x, ebit_pct, color=ORANGE, marker="^", lw=2.3, label="GAAP Operating (EBIT) Margin % (SBC Expensed)")
    for i in [0, 4, 5, 6, 10]:
        ax.text(x[i], gm_pct[i] + 1.3, f"{gm_pct[i]:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
        ax.text(x[i], ng_ebit_pct[i] + 1.2, f"{ng_ebit_pct[i]:.1f}%", ha="center", fontsize=8.0, color=GREEN, fontweight="bold")
        ax.text(x[i], ebit_pct[i] - 3.0, f"{ebit_pct[i]:.1f}%", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
    ax.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax.annotate("FY26E GAAP EBIT depressed\n384 bps by $461M litigation", xy=(5, ebit_pct[5]), xytext=(3.1, 18.5),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1), fontsize=8.2, color=RED, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax.set_ylim(15, 76)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 10 — Margin Architecture: GAAP Gross Margin & GAAP vs. Non-GAAP Operating Margins", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.6)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_10_gross_and_operating_margins.png", "FY2023 & FY2025 Form 10-K, Q3 2026 8-K; FY2026E–FY2031E Base Case [ASSUMPTION].")
    log_chart("chart_10_gross_and_operating_margins.png", "Figure 10 — Gross Margin & Operating Margin Trajectory", "Financial Performance", "Income Statement")

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBITDA & GAAP vs. Non-GAAP Diluted EPS
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x, np.array(ebitda) / 1000, width=0.58, color=LTBLUE, alpha=0.82, label="GAAP EBITDA ($B, Left Axis)")
    ax1.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax1.set_ylabel("GAAP EBITDA ($ Billions)", fontsize=10, fontweight="bold", color=BLUE)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_ylim(0, 11.2)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, gaap_eps, color=NAVY, marker="o", lw=2.2, label="GAAP Diluted EPS ($, Right)")
    ax2.plot(x, ng_eps, color=ORANGE, marker="s", lw=2.0, ls="--", label="Non-GAAP Diluted EPS ($, Right)")
    for i in [0, 4, 5, 6, 10]:
        ax2.text(x[i], ng_eps[i] + 0.7, f"${ng_eps[i]:.2f}", ha="center", fontsize=8.0, color=ORANGE, fontweight="bold")
        ax2.text(x[i], gaap_eps[i] - 1.5, f"${gaap_eps[i]:.2f}", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
    ax2.set_ylabel("Diluted EPS ($/share)", fontsize=10, fontweight="bold", color=NAVY)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, 27)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 11 — GAAP EBITDA ($B) & GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2021A–FY2031E)", fontsize=11.8, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.6)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_11_ebitda_and_eps_trajectory.png", "FY2023 & FY2025 Form 10-K, Q3 2026 8-K; FY2026E–FY2031E Base Case [ASSUMPTION].")
    log_chart("chart_11_ebitda_and_eps_trajectory.png", "Figure 11 — GAAP EBITDA & Diluted EPS Trajectory", "Financial Performance", "Income Statement")

    # -------------------------------------------------------------------------
    # CHART 12: Free Cash Flow — GAAP Levered FCF vs. Economic FCF (Ex-SBC)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x - 0.18, np.array(fcf) / 1000, width=0.35, color=NAVY, label="GAAP Levered FCF (CFO - CapEx)")
    ax1.bar(x + 0.18, np.array(ec_fcf) / 1000, width=0.35, color=TEAL, label="Economic FCF Excl. SBC (CFO - CapEx - SBC)")
    ax1.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax1.set_ylabel("Free Cash Flow ($ Billions)", fontsize=10, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
    ax1.set_ylim(0, 8.8)
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", lw=1.9, label="GAAP FCF Margin %")
    ax2.plot(x, ec_fcf_m, color=RED, marker="^", lw=1.8, ls="--", label="Economic FCF Margin % (Ex-SBC)")
    ax2.set_ylabel("FCF Margin (% of Revenue)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 44)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 12 — Cash Generation Quality: GAAP FCF vs. Economic FCF After SBC (FY2021A–FY2031E)", fontsize=11.8, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.3, ncol=2)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_12_free_cash_flow_and_sbc.png", "FY2023 & FY2025 Form 10-K, Cash Flow Statement model; FY27E reflects $450M antitrust payout [ASSUMPTION].")
    log_chart("chart_12_free_cash_flow_and_sbc.png", "Figure 12 — GAAP vs. Economic Free Cash Flow (After SBC)", "Cash Flow Quality", "Cash Flow Statement")

    # -------------------------------------------------------------------------
    # CHART 13: Fortress Balance Sheet — Total Cash & Investments vs. Buybacks
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(x, np.array(buybacks) / 1000, width=0.55, color=ORANGE, alpha=0.85, label="Annual Share Repurchases ($B)")
    ax1.plot(x, np.array(tot_cash) / 1000, color=NAVY, marker="o", lw=2.4, markersize=6, label="Total Cash & Marketable Investments ($B)")
    for i in [0, 4, 5, 10]:
        ax1.text(x[i], tot_cash[i] / 1000 + 0.6, f"${tot_cash[i]/1000:.1f}B", ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
    ax1.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax1.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_ylim(0, 23.5)
    ax1.set_title("Figure 13 — Debt-Free Balance Sheet: Cash & Investments vs. Capital Return ($B)", fontsize=12.2, fontweight="bold", pad=12)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_13_balance_sheet_cash_and_buybacks.png", "FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q ($4.42B 9M26 buybacks); projections [ASSUMPTION].")
    log_chart("chart_13_balance_sheet_cash_and_buybacks.png", "Figure 13 — Cash & Investments vs. Share Repurchases", "Balance Sheet & Capital Allocation", "Balance Sheet / CF")

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue Trajectory (FY25A–FY31E)
    # -------------------------------------------------------------------------
    yrs_sc = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    # Exact verified paths from our Scenarios driver rates
    def sim_rev(ia_g, sy_g, sv_g):
        ia, sy, sv = 6018.9, 2473.7, 1572.1
        out = [(ia + sy + sv) / 1000]
        for a, b, c in zip(ia_g, sy_g, sv_g):
            ia *= (1 + a); sy *= (1 + b); sv *= (1 + c)
            out.append((ia + sy + sv) / 1000)
        return out

    bear_r = sim_rev([0.17, 0.075, 0.095, 0.09, 0.08, 0.075], [0.20, 0.05, 0.04, 0.03, 0.025, 0.02], [0.185, 0.11, 0.10, 0.095, 0.085, 0.08])
    base_r = [v / 1000 for v in rev_tot[4:]]
    bull_r = sim_rev([0.19, 0.155, 0.185, 0.18, 0.17, 0.16], [0.245, 0.18, 0.16, 0.14, 0.12, 0.105], [0.205, 0.165, 0.16, 0.15, 0.14, 0.13])

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xs = np.arange(len(yrs_sc))
    ax.fill_between(xs, bear_r, bull_r, color=LTBLUE, alpha=0.18, label="Bear–Bull Forecast Corridor")
    ax.plot(xs, bull_r, color=GREEN, marker="^", lw=2.2, label=f"Bull Case (FY31E: ${bull_r[-1]:.1f}B | 16.0% CAGR)")
    ax.plot(xs, base_r, color=NAVY, marker="o", lw=2.6, label=f"Base Case (FY31E: ${base_r[-1]:.1f}B | 12.1% CAGR)")
    ax.plot(xs, bear_r, color=RED, marker="v", lw=2.2, ls="--", label=f"Bear Case (FY31E: ${bear_r[-1]:.1f}B | 7.3% CAGR)")
    for arr, col, dy in [(bull_r, GREEN, 0.6), (base_r, NAVY, 0.6), (bear_r, RED, -1.2)]:
        ax.text(xs[-1], arr[-1] + dy, f"${arr[-1]:.1f}B", ha="center", fontsize=9, fontweight="bold", color=col)
    ax.set_xticks(xs)
    ax.set_xticklabels(yrs_sc, fontsize=9.5)
    ax.set_ylabel("Total Revenue ($ Billions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(8, 28)
    ax.set_title("Figure 14 — Bear / Base / Bull Revenue Forecast Corridor (FY2025A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_14_scenario_revenue_and_ebit.png", "ISRG Financial Model (`Scenarios` tab, Cases 1–3) [ASSUMPTION].")
    log_chart("chart_14_scenario_revenue_and_ebit.png", "Figure 14 — Bear / Base / Bull Revenue Forecast Corridor", "Scenario Analysis", "Scenarios Tab")

    # -------------------------------------------------------------------------
    # CHART 23: Operating Expense Leverage (SG&A % & R&D % of Revenue)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 4.7))
    ax.plot(x, sga_pct, color=NAVY, marker="o", lw=2.3, label="Recurring GAAP SG&A % of Revenue")
    ax.plot(x, rd_pct, color=TEAL, marker="s", lw=2.3, label="GAAP R&D % of Revenue")
    ax.plot(x, [s + r for s, r in zip(sga_pct, rd_pct)], color=ORANGE, marker="^", lw=2.1, ls="--", label="Combined Recurring OpEx % of Revenue")
    for i in [0, 4, 5, 10]:
        ax.text(x[i], sga_pct[i] + 0.9, f"{sga_pct[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(x[i], rd_pct[i] - 1.8, f"{rd_pct[i]:.1f}%", ha="center", fontsize=8.2, color=TEAL, fontweight="bold")
    ax.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax.set_ylim(8, 46)
    ax.set_ylabel("% of Total Revenue", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 23 — Operating Leverage: Recurring SG&A & R&D Intensity (FY2021A–FY2031E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_23_rd_and_sga_intensity.png", "FY2023 & FY2025 Form 10-K; FY2026E–FY2031E Base Case (excludes one-time Q3'26 litigation) [ASSUMPTION].")
    log_chart("chart_23_rd_and_sga_intensity.png", "Figure 23 — Operating Leverage (SG&A & R&D %)", "Financial Performance", "Income Statement")

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: Dual 5x5 DCF Sensitivity Heatmaps (Float-Safe fmt='.0f'/'.2f')
    # -------------------------------------------------------------------------
    wacc_ax = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(71, 76)]
    g_ax = [float(ws_dcf.cell(70, c).value) * 100 for c in range(3, 8)]
    m_ax = [float(ws_dcf.cell(79, c).value) for c in range(3, 8)]

    perp_mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(71, 76)], dtype=float)
    exit_mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(80, 85)], dtype=float)

    df_p = pd.DataFrame(perp_mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])
    df_e = pd.DataFrame(exit_mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{m:.0f}x" for m in m_ax])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.8))
    sns.heatmap(df_p, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, annot_kws={"size": 8.5, "weight": "bold"}, ax=ax1)
    ax1.set_title("Perpetuity Growth DCF ($/sh)\n(WACC vs. Terminal Growth g)", fontsize=10.8, fontweight="bold", pad=8)
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax1.set_yticklabels(ax1.get_yticklabels(), rotation=0)

    sns.heatmap(df_e, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, annot_kws={"size": 8.5, "weight": "bold"}, ax=ax2)
    ax2.set_title("Exit Multiple DCF ($/sh)\n(WACC vs. FY31E Exit EV/EBITDA)", fontsize=10.8, fontweight="bold", pad=8)
    ax2.set_xlabel("FY31E Exit EV/EBITDA Multiple", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("")
    ax2.set_yticklabels(ax2.get_yticklabels(), rotation=0)

    fig.suptitle("Figure 28 — DCF 5×5 Live Sensitivity Analysis (Center Base: $228.13 Perp | $441.00 Exit vs. $430.18 Spot)", fontsize=11.8, fontweight="bold", y=1.02)
    fig.tight_layout(rect=(0, 0.04, 1, 0.96))
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "ISRG Financial Model (`DCF` tab live SUMPRODUCT sensitivity matrices) [ASSUMPTION].")
    log_chart("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — DCF 5×5 Sensitivity Heatmaps (Perpetuity & Exit Multiple)", "Valuation Analysis (Core)", "DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge (Exit Multiple Method)
    # -------------------------------------------------------------------------
    pv_fcf_b = float(ws_dcf["D51"].value) / 1000
    pv_tv_b = float(ws_dcf["D54"].value) / 1000
    ev_b = float(ws_dcf["D55"].value) / 1000
    cash_b = float(ws_dcf["C18"].value) / 1000
    nci_b = -float(ws_dcf["C17"].value) / 1000
    eq_b = float(ws_dcf["D62"].value) / 1000

    labels_w = ["PV of 5Y\nUFCF", "PV of Exit\nTV (23x)", "Implied\nEV", "+ Cash &\nInv.", "- Fosun\nNCI", "Implied\nEquity Val."]
    vals_w = [pv_fcf_b, pv_tv_b, ev_b, cash_b, nci_b, eq_b]
    bottoms_w = [0, pv_fcf_b, 0, ev_b, ev_b + cash_b + nci_b, 0]
    heights_w = [pv_fcf_b, pv_tv_b, ev_b, cash_b, abs(nci_b), eq_b]
    cols_w = [BLUE, TEAL, NAVY, GREEN, RED, NAVY]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xw = np.arange(len(labels_w))
    bars = ax.bar(xw, heights_w, bottom=bottoms_w, width=0.56, color=cols_w, edgecolor="white", lw=0.8)
    for i, (h, b, v) in enumerate(zip(heights_w, bottoms_w, vals_w)):
        top = b + h
        lbl_s = f"${v:,.1f}B" if i != 4 else f"-${abs(v):.2f}B"
        ax.text(i, top + 2.8, lbl_s, ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=cols_w[i])
    ax.set_xticks(xw)
    ax.set_xticklabels(labels_w, fontsize=9.3, fontweight="bold")
    ax.set_ylabel("Value ($ Billions)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, eq_b * 1.15)
    ax.set_title(f"Figure 29 — Exit Multiple DCF Enterprise-to-Equity Value Bridge (${eq_b:.1f}B = $441.00/sh)", fontsize=12.0, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_29_dcf_value_bridge.png", "ISRG Financial Model (`DCF` tab; 353.60M TSM diluted shares; Q3 2026A BS bridge) [ASSUMPTION].")
    log_chart("chart_29_dcf_value_bridge.png", "Figure 29 — DCF Enterprise-to-Equity Value Bridge", "Valuation Analysis", "DCF Tab")

    # -------------------------------------------------------------------------
    # CHART 30: MedTech Comps Scatter — EBITDA Margin % vs. NTM EV/EBITDA
    # -------------------------------------------------------------------------
    p_tkrs, p_ebm, p_mult, p_pe = [], [], [], []
    for r in range(5, 13):
        p_tkrs.append(ws_cc.cell(r, 2).value)
        p_ebm.append(float(ws_cc.cell(r, 10).value) * 100)
        p_mult.append(float(ws_cc.cell(r, 13).value))
        p_pe.append(float(ws_cc.cell(r, 14).value))
    isrg_ebm = float(ws_cc["J20"].value) * 100
    isrg_mult = float(ws_cc["M20"].value)
    isrg_pe = float(ws_cc["N20"].value)

    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    ax.scatter(p_ebm, p_mult, s=110, color=BLUE, alpha=0.85, edgecolors=NAVY, lw=1.2, label="MedTech Peers (n=8)")
    ax.scatter([isrg_ebm], [isrg_mult], s=200, color=ORANGE, marker="*", edgecolors=RED, lw=1.2, zorder=5, label="Intuitive Surgical (ISRG)")
    for t, xm, ym in zip(p_tkrs, p_ebm, p_mult):
        dy = 0.65 if t != "JNJ" else -1.1
        ax.text(xm, ym + dy, t, ha="center", fontsize=9.0, fontweight="bold", color=NAVY)
    ax.text(isrg_ebm - 0.5, isrg_mult + 0.8, f"ISRG ({isrg_ebm:.1f}%, {isrg_mult:.1f}x)", ha="right", fontsize=9.3, fontweight="bold", color=RED)

    # Trendline across all 9
    all_x = np.array(p_ebm + [isrg_ebm])
    all_y = np.array(p_mult + [isrg_mult])
    coef = np.polyfit(all_x, all_y, 1)
    xs_line = np.linspace(22, 42, 50)
    ax.plot(xs_line, np.polyval(coef, xs_line), color=GRAY, ls="--", lw=1.2, alpha=0.8, label="Sector Quality-Multiple Trend")
    ax.set_xlabel("GAAP EBITDA Margin (%)", fontsize=10, fontweight="bold")
    ax.set_ylabel("NTM EV / EBITDA Multiple (x)", fontsize=10, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(22, 42.5)
    ax.set_ylim(8, 31)
    ax.set_title("Figure 30 — MedTech Comps: Profitability vs. Valuation (EBITDA Margin vs. NTM EV/EBITDA)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_30_comps_ebitda_margin_vs_multiple.png", "Yahoo Finance (2026-11-27) & ISRG Financial Model (`Comparable Companies` tab).")
    log_chart("chart_30_comps_ebitda_margin_vs_multiple.png", "Figure 30 — Peer Comps Scatter: EBITDA Margin vs. NTM EV/EBITDA", "Valuation Analysis", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 31: MedTech Peer Benchmarking — NTM EV/EBITDA & Forward P/E Bars
    # -------------------------------------------------------------------------
    all_tkrs = p_tkrs + ["ISRG"]
    all_ev = p_mult + [isrg_mult]
    all_pe = p_pe + [isrg_pe]
    med_ev = float(ws_cc["M16"].value)
    med_pe = float(ws_cc["N16"].value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
    order1 = np.argsort(all_ev)
    t1 = [all_tkrs[i] for i in order1]
    v1 = [all_ev[i] for i in order1]
    c1 = [ORANGE if t == "ISRG" else BLUE for t in t1]
    y1 = np.arange(len(t1))
    ax1.barh(y1, v1, color=c1, height=0.62)
    ax1.axvline(med_ev, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_ev:.1f}x")
    for i, v in enumerate(v1):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(y1); ax1.set_yticklabels(t1, fontsize=9, fontweight="bold")
    ax1.set_xlim(0, 32)
    ax1.set_xlabel("NTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax1.set_title("NTM EV / EBITDA Comparison", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    order2 = np.argsort(all_pe)
    t2 = [all_tkrs[i] for i in order2]
    v2 = [all_pe[i] for i in order2]
    c2 = [ORANGE if t == "ISRG" else NAVY for t in t2]
    y2 = np.arange(len(t2))
    ax2.barh(y2, v2, color=c2, height=0.62)
    ax2.axvline(med_pe, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for i, v in enumerate(v2):
        ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(y2); ax2.set_yticklabels(t2, fontsize=9, fontweight="bold")
    ax2.set_xlim(0, 40)
    ax2.set_xlabel("Forward P/E (Non-GAAP Basis, x)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Forward P/E Comparison", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 31 — Large-Cap MedTech Peer Trading Multiples (ISRG vs. 8 Peers)", fontsize=12.2, fontweight="bold", y=1.01)
    fig.tight_layout(rect=(0, 0.04, 1, 0.97))
    save_fig(fig, "chart_31_peer_valuation_multiples.png", "Yahoo Finance market prices & consensus estimates (2026-11-27); ISRG FY27E Base Case [ASSUMPTION].")
    log_chart("chart_31_peer_valuation_multiples.png", "Figure 31 — Peer Trading Multiples Benchmarking", "Valuation Analysis", "Comparable Companies Tab")

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "DCF — Perpetuity\n(g=2.75%–3.75%, 10% Wt)",
        "DCF — Exit Multiple\n(21x–25x FY31E, 40% Wt)",
        "Comps — NTM EV/EBITDA\n(23.0x–28.0x, 25% Wt)",
        "Comps — Forward P/E\n(29.0x–35.0x, 25% Wt)",
        "52-Week Trading Range\n(Reference Only, 0% Wt)",
    ]
    ff_lows = [float(ws_vs.cell(r, 2).value) for r in range(6, 11)]
    ff_bases = [float(ws_vs.cell(r, 3).value) for r in range(6, 11)]
    ff_highs = [float(ws_vs.cell(r, 4).value) for r in range(6, 11)]
    ff_cols = [LTBLUE, NAVY, TEAL, GREEN, LTGRAY]

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    yp = np.arange(len(ff_methods))
    for i, (lo, ba, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor="white")
        ax.plot(ba, i, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=4)
        ax.text(lo - 7, i, f"${lo:.0f}", va="center", ha="right", fontsize=9.0, fontweight="bold", color="#333333")
        ax.text(hi + 7, i, f"${hi:.0f}", va="center", ha="left", fontsize=9.0, fontweight="bold", color="#333333")

    ax.axvline(curr_px, color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): ${curr_px:.2f}")
    ax.axvline(target_px, color="#000000", ls="-", lw=2.0, label=f"12M Target Price (HOLD): ${target_px:.0f} (-5.9%)")
    ax.set_yticks(yp)
    ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(150, 660)
    ax.set_xlabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 32 — Valuation Football Field & 12-Month Target Price Reconciliation", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=9.0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_32_valuation_football_field.png", "ISRG Financial Model (`Valuation Summary` tab); diamonds denote Base Case midpoints [ASSUMPTION].")
    log_chart("chart_32_valuation_football_field.png", "Figure 32 — Valuation Football Field", "Valuation Analysis (Core)", "Valuation Summary Tab")

    # -------------------------------------------------------------------------
    # CHART 33: Scenario Implied Prices (Bear / Base / Bull / Prob-Weighted)
    # -------------------------------------------------------------------------
    sc_lbls = ["Bear Case\n(25% Prob)", "Base Case\n(50% Prob)", "Prob-Weighted\nExpected Value", "Bull Case\n(25% Prob)"]
    sc_vals = [float(ws_vs["F16"].value), float(ws_vs["F17"].value), float(ws_vs["G19"].value), float(ws_vs["F18"].value)]
    sc_cols = [RED, NAVY, TEAL, GREEN]

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    xsc = np.arange(len(sc_lbls))
    bars = ax.bar(xsc, sc_vals, width=0.52, color=sc_cols, alpha=0.88)
    ax.axhline(curr_px, color=ORANGE, ls="--", lw=2.0, label=f"Current Share Price: ${curr_px:.2f}")
    for i, v in enumerate(sc_vals):
        ret = (v / curr_px - 1) * 100
        ax.text(i, v + 12, f"${v:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=sc_cols[i])
    ax.set_xticks(xsc)
    ax.set_xticklabels(sc_lbls, fontsize=9.8, fontweight="bold")
    ax.set_ylabel("Implied 12-Month Share Price ($)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 600)
    ax.set_title("Figure 33 — Scenario Valuation Summary: Bear / Base / Bull vs. Current Price", fontsize=12.3, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_33_scenario_implied_prices.png", "ISRG Financial Model (`Valuation Summary` & `Scenarios` tabs, live Case=1/2/3 outputs) [ASSUMPTION].")
    log_chart("chart_33_scenario_implied_prices.png", "Figure 33 — Scenario Valuation Summary (Bear / Base / Bull)", "Valuation Analysis", "Valuation Summary Tab")

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Positioning Matrix (Qualitative/Data-Grounded MedTech Map)
    # -------------------------------------------------------------------------
    # Plot FDA Indication Breadth / Clinical Maturity Score vs. Installed Fleet Scale (Log Scale or Ordinal)
    comp_pts = [
        ("Intuitive da Vinci\n(12,094 systems)", 9.6, 9.7, 360, NAVY),
        ("Medtronic Hugo\n(FDA Urol + GenSurg)", 5.8, 5.2, 160, ORANGE),
        ("J&J OTTAVA\n(FDA Jul '26)", 4.6, 3.8, 160, BLUE),
        ("Stryker / CMR Versius\n(FDA Chole + Gyn)", 5.2, 4.5, 160, TEAL),
        ("Chinese Domestic\n(Toumai / Edge)", 4.4, 4.0, 120, GRAY),
        ("PROCEPT HYDROS\n(Niche BPH)", 3.0, 4.2, 110, GREEN),
    ]
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    for nm, cx, cy, sz, col in comp_pts:
        ax.scatter(cx, cy, s=sz, color=col, alpha=0.85, edgecolors="black", lw=0.9)
        dx = -0.35 if cx > 8 else 0.28
        ha = "right" if cx > 8 else "left"
        dy = -0.55 if "J&J" in nm else (0.35 if "Stryker" in nm else 0.0)
        ax.text(cx + dx, cy + dy, nm, fontsize=8.8, fontweight="bold", color=col, va="center", ha=ha)
    ax.axhline(5.0, color=LTGRAY, ls="--", lw=1.0)
    ax.axvline(5.0, color=LTGRAY, ls="--", lw=1.0)
    ax.set_xlim(1.5, 10.6)
    ax.set_ylim(2.0, 10.8)
    ax.set_xlabel("Platform Breadth, Force Sensing & Full-Stack Ecosystem [Analyst Score 1–10]", fontsize=9.8, fontweight="bold")
    ax.set_ylabel("Installed Base, Clinical Data & Global Commercial Scale [Analyst Score 1–10]", fontsize=9.8, fontweight="bold")
    ax.set_title("Figure 16 — Soft-Tissue Robotic Surgery Competitive Positioning Matrix (Nov 2026)", fontsize=12.0, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_16_competitive_positioning_matrix.png", "Analyst assessment [ASSUMPTION] synthesized from FDA clearances (Dec 2025–Nov 2026) & company filings.")
    log_chart("chart_16_competitive_positioning_matrix.png", "Figure 16 — Soft-Tissue Robotic Surgery Competitive Positioning Matrix", "Competitive Landscape", "FDA Filings / Analyst [ASSUMPTION]")

    # -------------------------------------------------------------------------
    # CHART 15: Global Soft-Tissue Surgical TAM / SAM Penetration Funnel
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    tiers = [
        "Global Soft-Tissue TAM\n(~22.0M Annual Procedures)",
        "Cleared & Focus SAM\n(~7.0M Annual Procedures)",
        "ISRG FY2026E da Vinci Vol.\n(~3.61M Procedures)",
        "ISRG FY2031E Base Forecast\n(~6.71M Procedures)",
    ]
    t_vals = [22.0, 7.0, 3.61, 6.71]
    t_cols = [LTGRAY, LTBLUE, NAVY, TEAL]
    yt = np.arange(len(tiers))
    ax.barh(yt, t_vals, height=0.55, color=t_cols)
    for i, v in enumerate(t_vals):
        pct_tam = v / 22.0 * 100
        ax.text(v + 0.4, i, f"{v:.2f}M ({pct_tam:.1f}% of TAM)", va="center", fontsize=9.2, fontweight="bold", color="#222222")
    ax.set_yticks(yt)
    ax.set_yticklabels(tiers, fontsize=9.2, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(0, 27.5)
    ax.set_xlabel("Annual Soft-Tissue Procedures (Millions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 15 — Addressable Market Sizing: Global Soft-Tissue TAM vs. ISRG Penetration", fontsize=12.2, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_15_tam_penetration.png", "FY2025 Form 10-K procedure disclosures & management SAM commentary; global TAM (~22M) & FY31E [ASSUMPTION].")
    log_chart("chart_15_tam_penetration.png", "Figure 15 — Global Soft-Tissue TAM vs. ISRG Penetration", "Market Opportunity", "10-K / Analyst [ASSUMPTION]")

    # -------------------------------------------------------------------------
    # CHART 25: Working Capital Efficiency (DSO, DIO, DPO)
    # -------------------------------------------------------------------------
    dso = get_row(ws_bs, 40)
    dio = get_row(ws_bs, 41)
    dpo = get_row(ws_bs, 42)
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x, dio, color=NAVY, marker="o", lw=2.2, label="DIO — Days Inventory Outstanding (incl. Lease Fleet Build)")
    ax.plot(x, dso, color=BLUE, marker="s", lw=2.1, label="DSO — Days Sales Outstanding")
    ax.plot(x, dpo, color=GREEN, marker="^", lw=2.1, label="DPO — Days Payable Outstanding")
    for i in [0, 4, 5, 10]:
        ax.text(x[i], dio[i] + 6, f"{dio[i]:.0f}d", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
        ax.text(x[i], dso[i] + 6, f"{dso[i]:.0f}d", ha="center", fontsize=8.3, color=BLUE, fontweight="bold")
        ax.text(x[i], dpo[i] - 11, f"{dpo[i]:.0f}d", ha="center", fontsize=8.3, color=GREEN, fontweight="bold")
    ax.axvline(LAST_ACT + 0.5, color="#595959", ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_YRS, rotation=30, ha="right", fontsize=9)
    ax.set_ylim(0, 235)
    ax.set_ylabel("Days", fontsize=10, fontweight="bold")
    ax.set_title("Figure 25 — Working Capital Efficiency: DSO, DIO & DPO Trajectory (FY2021A–FY2031E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.6)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    save_fig(fig, "chart_25_working_capital_days.png", "ISRG Financial Model (`Balance Sheet` tab; FY2021A–FY2025A 10-K actuals; FY26E–31E [ASSUMPTION]).")
    log_chart("chart_25_working_capital_days.png", "Figure 25 — Working Capital Efficiency (DSO, DIO, DPO)", "Balance Sheet & Cash Flow", "Balance Sheet Tab")

    # -------------------------------------------------------------------------
    # Verify all PNGs & write chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "INTUITIVE SURGICAL, INC. (NASDAQ: ISRG) — CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 88,
        f"Total Charts Generated: {len(chart_log)}",
        "",
    ]
    for idx, (fname, title, sec, src) in enumerate(chart_log, 1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        kb = fpath.stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname}")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {sec}")
        lines.append(f"    Source:  {src}")
        lines.append(f"    QA:      {w_px}x{h_px} px, {kb:.1f} KB — VERIFIED")
        lines.append("")

    lines.extend([
        "=" * 88,
        "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- chart_09 (Customer Cohort Retention / LTV-CAC): Not disclosed by ISRG in SEC filings.",
        "- chart_17 (Exact Competitor Global Revenue Share): Rivals (Hugo, OTTAVA, Versius) do not disclose standalone soft-tissue RAS revenue.",
        "- chart_26 (Debt Maturity Schedule): Omitted because ISRG carries $0.0M gross debt.",
        "- chart_34 (10-Year Historical Multiple Band): Omitted to avoid unverified third-party NTM consensus series.",
    ])

    idx_path = OUT_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines), encoding="utf-8")
    print(f"Successfully generated and verified {len(chart_log)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
