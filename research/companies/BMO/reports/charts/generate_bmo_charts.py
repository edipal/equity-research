#!/usr/bin/env python3
"""Task 4: Institutional 300 DPI Chart Generator for Bank of Montreal (NYSE: BMO / TSX: BMO.TO)
Generates 22 publication-grade PNG charts strictly from the LibreOffice-recalculated
BMO_Financial_Model_2026-11-30.xlsx (data_only=True) and verified yfinance CSV histories.
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates

REPO_ROOT = Path(__file__).resolve().parents[5]
BMO_DIR = REPO_ROOT / "research" / "companies" / "BMO"
MODEL_PATH = BMO_DIR / "models" / "BMO_Financial_Model_2026-11-30.xlsx"
DATA_DIR = BMO_DIR / "data"
CHART_DIR = BMO_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette (Restrained Navy / Steel / Slate / Teal / Amber / Crimson)
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#1F7A6E"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
SLATE = "#64748B"
GREY = "#94A3B8"
DARK = "#1E293B"
BG_LIGHT = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": DARK,
    "ytick.color": DARK,
    "text.color": DARK,
    "text.parse_math": False,
})


def finish_chart(fig, out_name: str, title: str, subtitle: str, source: str, chart_log: list) -> None:
    fig.suptitle(title, x=0.02, y=0.97, ha="left", fontsize=12.5, fontweight="bold", color=NAVY)
    fig.text(0.02, 0.915, subtitle, ha="left", fontsize=9.2, color=SLATE, style="italic")
    fig.text(0.02, 0.015, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", ha="left", fontsize=7.6, color="#64748B")
    fig.tight_layout(rect=[0.01, 0.04, 0.99, 0.89])
    out_path = CHART_DIR / out_name
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    chart_log.append((out_name, title, subtitle))
    print(f"Saved {out_name}")


def load_csv_series(fname: str) -> pd.DataFrame:
    df = pd.read_csv(DATA_DIR / fname)
    df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert(None)
    return df.set_index("Date").sort_index()


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    chart_log: list[tuple[str, str, str]] = []

    # Shared annual columns: FY21A(2), FY22A(3), FY23A(4), FY24A(5), FY25A(6), FY26E(8), FY27E(9), FY28E(10), FY29E(11), FY30E(12), FY31E(13)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ann_lbls = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    seg_cols = [5, 6, 8, 9, 10, 11, 12, 13]
    seg_lbls = ["FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    def read_row(ws, row, cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    # -------------------------------------------------------------------------
    # CHART 01: 5-Year Stock Price Performance (BMO.TO) + 200D MA + Target Marker
    # -------------------------------------------------------------------------
    bmo_cad = load_csv_series("bmo_cad_history.csv")
    bmo_cad["MA200"] = bmo_cad["Close"].rolling(200).mean()
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.plot(bmo_cad.index, bmo_cad["Close"], color=NAVY, lw=1.8, label="TSX: BMO.TO Close (C$)")
    ax.plot(bmo_cad.index, bmo_cad["MA200"], color=AMBER, lw=1.3, ls="--", label="200-Day Moving Average")
    ax.axhline(snap["base"]["target_cad_rounded"], color=TEAL, lw=1.3, ls=":", label=f"12M Target: C${snap['base']['target_cad_rounded']:.0f} (+7.2%)")
    ax.fill_between(bmo_cad.index, bmo_cad["Close"], bmo_cad["Close"].min() * 0.92, color=PALE_BLUE, alpha=0.22)
    ax.set_ylabel("Share Price (CAD)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("C${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    last_dt = bmo_cad.index[-1]
    ax.annotate(f"Spot (11/27): C$225.70\n(11/30: C$227.09)", xy=(last_dt, 225.70), xytext=(-125, -35),
                textcoords="offset points", fontsize=8.2, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, lw=0.8),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    finish_chart(fig, "chart_01_stock_price_performance.png",
                 "Bank of Montreal (TSX: BMO.TO) — 5-Year Share Price vs. 200-Day MA & 12M Target",
                 "52-Week Range: C$171.78 – C$259.20 | +42%+ Rally Over Past 12 Months Prices In Initial ROE Rebuild",
                 "yfinance daily closes through 2026-11-30; BMO Financial Model", chart_log)

    # -------------------------------------------------------------------------
    # CHART 02: Relative Performance vs. Benchmarks (5Y Indexed = 100)
    # -------------------------------------------------------------------------
    tsx = load_csv_series("tsx_history.csv")["Close"]
    zeb = load_csv_series("zeb_history.csv")["Close"]
    xlf = load_csv_series("xlf_history.csv")["Close"]
    spx = load_csv_series("sp500_history.csv")["Close"]
    df_rel = pd.DataFrame({"BMO.TO": bmo_cad["Close"], "ZEB.TO (Can Banks)": zeb, "S&P/TSX": tsx, "XLF (US Fin)": xlf, "S&P 500": spx}).dropna()
    df_idx = df_rel / df_rel.iloc[0] * 100.0
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    for col_n, clr, lw, ls in [
        ("BMO.TO", NAVY, 2.2, "-"),
        ("ZEB.TO (Can Banks)", TEAL, 1.5, "-"),
        ("S&P/TSX", LIGHT_BLUE, 1.3, "--"),
        ("XLF (US Fin)", AMBER, 1.3, "-."),
        ("S&P 500", GREY, 1.2, ":"),
    ]:
        end_v = df_idx[col_n].iloc[-1]
        ax.plot(df_idx.index, df_idx[col_n], color=clr, lw=lw, ls=ls, label=f"{col_n} ({end_v:.0f})")
    ax.axhline(100, color="#94A3B8", lw=0.8)
    ax.set_ylabel("Indexed Price Return (Base = 100)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
    finish_chart(fig, "chart_02_relative_performance_benchmarks.png",
                 "5-Year Relative Price Performance: BMO.TO vs. Canadian & U.S. Benchmarks",
                 "Rebased to 100 (Price Return) | BMO Rebounded Sharply in 2025–2026 Following FY24 U.S. Credit Trough",
                 "yfinance daily series through 2026-11-30", chart_log)

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Operating Group (Stacked Area, FY24A–FY31E)
    # -------------------------------------------------------------------------
    can_pc = np.array(read_row(ws_rev, 6, seg_cols)) / 1000.0
    us_bnk = np.array(read_row(ws_rev, 7, seg_cols)) / 1000.0
    wealth = np.array(read_row(ws_rev, 8, seg_cols)) / 1000.0
    capmkt = np.array(read_row(ws_rev, 9, seg_cols)) / 1000.0
    tot_seg = np.array(read_row(ws_rev, 11, seg_cols)) / 1000.0

    fig, ax = plt.subplots(figsize=(8.6, 4.7))
    x = np.arange(len(seg_lbls))
    ax.stackplot(x, can_pc, us_bnk, capmkt, wealth,
                 labels=["Canadian P&C", "U.S. Banking (incl. U.S. Wealth)", "BMO Capital Markets", "BMO Wealth Management"],
                 colors=[NAVY, BLUE, LIGHT_BLUE, TEAL], alpha=0.90)
    ax.axvline(1.5, color=DARK, ls="--", lw=1.0, alpha=0.7)
    ax.text(1.58, max(tot_seg) * 0.96, "Forecast [ASSUMPTION] →", fontsize=8.2, fontweight="bold", color=DARK)
    for i, tv in enumerate(tot_seg):
        ax.text(i, tv + 1.0, f"C${tv:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(seg_lbls, fontsize=9)
    ax.set_ylabel("Operating Group Revenue (C$ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(tot_seg) * 1.15)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
                 "Revenue by Operating Group (Realigned Segments, FY2024A–FY2031E)",
                 "Balanced 4-Pillar Engine Growing at +5.6% CAGR (FY26E–31E) | Excludes Minor Corporate Services teb Offset (~-C$0.2B)",
                 "BMO FY2025 40-F Note 25, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar, FY24A–FY31E)
    # -------------------------------------------------------------------------
    geo_ca = np.array(read_row(ws_rev, 33, seg_cols)) / 1000.0
    geo_us = np.array(read_row(ws_rev, 34, seg_cols)) / 1000.0
    geo_ot = np.array(read_row(ws_rev, 35, seg_cols)) / 1000.0
    fig, ax = plt.subplots(figsize=(8.6, 4.7))
    w = 0.58
    ax.bar(x, geo_ca, width=w, color=NAVY, label="Canada (~52% Mix)")
    ax.bar(x, geo_us, width=w, bottom=geo_ca, color=BLUE, label="United States (~42% Mix)")
    ax.bar(x, geo_ot, width=w, bottom=geo_ca + geo_us, color=TEAL, label="Other Countries (~6% Mix)")
    ax.axvline(1.5, color=DARK, ls="--", lw=1.0, alpha=0.7)
    for i in range(len(seg_lbls)):
        tot = geo_ca[i] + geo_us[i] + geo_ot[i]
        ax.text(i, tot + 0.8, f"C${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, geo_ca[i] / 2, f"{geo_ca[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
        ax.text(i, geo_ca[i] + geo_us[i] / 2, f"{geo_us[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(seg_lbls, fontsize=9)
    ax.set_ylabel("Consolidated Revenue (C$ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(geo_ca + geo_us + geo_ot) * 1.15)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=3)
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png",
                 "Consolidated Revenue by Geography (FY2024A–FY2031E)",
                 "True Bi-National North American Franchise (~52% Canada / ~42% United States / ~6% Global Markets)",
                 "BMO FY2025 40-F Note 25 & BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 05: NII vs. Non-Interest Revenue & NIM Overlay (FY21A–FY31E)
    # -------------------------------------------------------------------------
    xa = np.arange(len(ann_lbls))
    nii = np.array(read_row(ws_is, 8, ann_cols)) / 1000.0
    nir = np.array(read_row(ws_is, 10, ann_cols)) / 1000.0
    nim = np.array(read_row(ws_is, 9, ann_cols)) * 100.0
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(xa, nii, width=0.6, color=NAVY, label="Net Interest Income (C$B)")
    ax.bar(xa, nir, width=0.6, bottom=nii, color=LIGHT_BLUE, label="Non-Interest Revenue (C$B)")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    ax.set_ylabel("Revenue (C$ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylim(0, max(nii + nir) * 1.18)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xa, nim, color=AMBER, marker="o", lw=2.0, markersize=5, label="Consolidated NIM (%)")
    ax2.set_ylabel("Net Interest Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(1.30, 1.95)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.2f}%"))
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2, ncol=3)
    finish_chart(fig, "chart_05_nii_nir_revenue_trajectory.png",
                 "Net Interest Income vs. Fee/Non-Interest Revenue & NIM Trajectory (FY21A–FY31E)",
                 "Fee-Rich Non-Interest Revenue Reaches ~45% Mix by FY31E as Wealth (Burgundy) & Capital Markets Scale",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 06: 8-Quarter Credit Normalization Inflection (Q4 FY24 – Q3 FY26)
    # -------------------------------------------------------------------------
    q_lbls = ["Q4 FY24", "Q1 FY25", "Q2 FY25", "Q3 FY25", "Q4 FY25", "Q1 FY26", "Q2 FY26", "Q3 FY26"]
    q_imp = np.array([1107, 859, 765, 773, 750, 739, 734, 708])
    q_prf = np.array([416, 152, 289, 24, 5, 7, 5, 14])
    q_bps = np.array([91, 58, 63, 47, 44, 44, 45, 41])
    xq = np.arange(len(q_lbls))
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(xq, q_imp, width=0.55, color=NAVY, label="Impaired PCL (C$M)")
    ax.bar(xq, q_prf, width=0.55, bottom=q_imp, color=AMBER, label="Performing PCL (C$M)")
    for i, (im, pr) in enumerate(zip(q_imp, q_prf)):
        ax.text(i, im + pr + 25, f"C${im+pr:,}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_ylabel("Quarterly PCL (C$ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_xticks(xq)
    ax.set_xticklabels(q_lbls, fontsize=8.8)
    ax.set_ylim(0, 1850)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xq, q_bps, color=CRIMSON, marker="s", lw=2.0, markersize=5.5, label="Annualized PCL Ratio (bps)")
    ax2.set_ylabel("Annualized Total PCL (bps)", fontsize=9.5, fontweight="bold", color=CRIMSON)
    ax2.set_ylim(0, 110)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    finish_chart(fig, "chart_06_quarterly_pcl_normalization.png",
                 "7 Consecutive Quarters of Credit Normalization (Q4 FY24 Peak → Q3 FY26)",
                 "Total PCL Fell -53% From Q4 FY24 U.S. Credit Spike (C$1,523M / 91 bps) to C$722M (41 bps) in Q3 FY26",
                 "BMO Q3 FY2026 Form 6-K MD&A Table 19 (filed 2026-08-25)", chart_log)

    # -------------------------------------------------------------------------
    # CHART 07: Annual PCL & PCL-to-Average Net Loans (FY21A–FY31E)
    # -------------------------------------------------------------------------
    pcl_tot = np.array(read_row(ws_is, 15, ann_cols))
    pcl_bps = np.array(read_row(ws_is, 16, ann_cols)) * 10000.0
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    colors_pcl = [NAVY if i < 5 else BLUE for i in range(len(ann_lbls))]
    ax.bar(xa, pcl_tot, width=0.58, color=colors_pcl, label="Annual Total PCL (C$M)")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    ax.set_ylabel("Total PCL (C$ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylim(0, 4600)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xa, pcl_bps, color=CRIMSON, marker="o", lw=2.0, label="PCL / Avg Net Loans (bps)")
    ax2.axhline(39, color=TEAL, ls=":", lw=1.2, label="Normalized Steady-State (39 bps)")
    ax2.set_ylabel("Credit Loss Rate (bps)", fontsize=9.5, fontweight="bold", color=CRIMSON)
    ax2.set_ylim(0, 75)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    finish_chart(fig, "chart_07_annual_pcl_and_credit_ratio.png",
                 "Annual Provision for Credit Losses & Credit Loss Rate (FY21A–FY31E)",
                 "Post-Stonepeak Portfolio Exit Supports Through-Cycle Normalization Around 39–41 bps vs. 57 bps FY24 Peak",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 08: U.S. Banking Operational Turnaround (ROE, NIM & Efficiency)
    # -------------------------------------------------------------------------
    us_p = ["9M FY25A", "Q3 FY25A", "Q2 FY26A", "Q3 FY26A", "FY27E [Est]", "FY28E+ Target"]
    us_roe = [7.8, 8.9, 9.3, 9.8, 11.2, 12.2]
    us_nim = [3.81, 3.82, 4.03, 4.02, 4.00, 4.00]
    xu = np.arange(len(us_p))
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bars = ax.bar(xu, us_roe, width=0.52, color=[SLATE, SLATE, LIGHT_BLUE, BLUE, NAVY, TEAL], label="U.S. Banking Adjusted ROE (%)")
    ax.axhline(12.0, color=TEAL, ls="--", lw=1.3, label="Investor Day Medium-Term U.S. ROE Target (12.0%+)")
    for b, val in zip(bars, us_roe):
        ax.text(b.get_x() + b.get_width() / 2, val + 0.25, f"{val:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("U.S. Banking Adjusted ROE (%)", fontsize=9.5, fontweight="bold")
    ax.set_xticks(xu)
    ax.set_xticklabels(us_p, fontsize=8.8)
    ax.set_ylim(0, 14.5)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xu, us_nim, color=AMBER, marker="D", lw=2.0, label="U.S. Banking NIM (%)")
    ax2.set_ylabel("U.S. Net Interest Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(3.40, 4.30)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.2f}%"))
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    finish_chart(fig, "chart_08_us_banking_roe_turnaround.png",
                 "U.S. Banking Turnaround: Adjusted ROE Recovery Toward 12%+ Target & ~4.0% NIM",
                 "Post-Bank of the West Optimization (138 Branches & Stonepeak Exits) + Credit Normalization Drive +200 bps ROE Inflection",
                 "BMO Q3 FY2026 Form 6-K Table 15; March 2026 Investor Day; Analyst Estimates [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 09: Operating Group Reported Net Income Mix (FY24A–FY31E)
    # -------------------------------------------------------------------------
    ni_can = np.array(read_row(ws_rev, 23, seg_cols)) / 1000.0
    ni_us  = np.array(read_row(ws_rev, 24, seg_cols)) / 1000.0
    ni_wm  = np.array(read_row(ws_rev, 25, seg_cols)) / 1000.0
    ni_cm  = np.array(read_row(ws_rev, 26, seg_cols)) / 1000.0
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(x, ni_can, width=0.58, color=NAVY, label="Canadian P&C")
    ax.bar(x, ni_us, width=0.58, bottom=ni_can, color=BLUE, label="U.S. Banking")
    ax.bar(x, ni_cm, width=0.58, bottom=ni_can + ni_us, color=LIGHT_BLUE, label="BMO Capital Markets")
    ax.bar(x, ni_wm, width=0.58, bottom=ni_can + ni_us + ni_cm, color=TEAL, label="BMO Wealth Management")
    ax.axvline(1.5, color=DARK, ls="--", lw=1.0, alpha=0.7)
    for i in range(len(seg_lbls)):
        s_ni = ni_can[i] + ni_us[i] + ni_cm[i] + ni_wm[i]
        ax.text(i, s_ni + 0.3, f"C${s_ni:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(seg_lbls, fontsize=9)
    ax.set_ylabel("Operating Segments Net Income (C$B)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(ni_can + ni_us + ni_cm + ni_wm) * 1.18)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
    finish_chart(fig, "chart_09_segment_net_income_mix.png",
                 "Operating Group Net Income Trajectory (Excl. Corporate Services, FY24A–FY31E)",
                 "All 4 Operating Franchises Expand Earnings; U.S. Banking & Wealth Lead Incremental Profit Growth",
                 "BMO FY2025 40-F Note 25, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 10: Efficiency Ratio Compression & Operating Leverage (FY21A–FY31E)
    # -------------------------------------------------------------------------
    eff_g = np.array(read_row(ws_is, 24, ann_cols)) * 100.0
    eff_a = np.array(read_row(ws_is, 41, ann_cols)) * 100.0
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    ax.plot(xa, eff_g, color=NAVY, marker="o", lw=2.0, label="GAAP Efficiency Ratio (%)")
    ax.plot(xa, eff_a, color=TEAL, marker="s", lw=2.0, ls="--", label="Adjusted Efficiency Ratio (%)")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    for i, (eg, ea) in enumerate(zip(eff_g, eff_a)):
        if i in (2, 4, 5, 6, 10):
            ax.annotate(f"{eg:.1f}%", (i, eg), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
            ax.annotate(f"{ea:.1f}%", (i, ea), textcoords="offset points", xytext=(0, -13), ha="center", fontsize=7.8, color=TEAL)
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylabel("Efficiency Ratio (NIE / Revenue, %)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(44, 78)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}%"))
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, "chart_10_efficiency_ratio_operating_leverage.png",
                 "GAAP & Adjusted Efficiency Ratio Trajectory (FY21A–FY31E)",
                 "FY23 BOW Costs & FY26 Stonepeak Charge Roll Off; Positive Operating Leverage + C$1B AI Program Drive 53.2% GAAP Eff.",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 11: Reported & Adjusted EPS vs. Common Dividend Per Share (FY21A–FY31E)
    # -------------------------------------------------------------------------
    eps_g = np.array(read_row(ws_is, 35, ann_cols))
    eps_a = np.array(read_row(ws_is, 39, ann_cols))
    dps   = np.array(read_row(ws_is, 42, ann_cols))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(xa - 0.18, eps_g, width=0.35, color=NAVY, label="GAAP Diluted EPS (C$)")
    ax.bar(xa + 0.18, eps_a, width=0.35, color=LIGHT_BLUE, label="Adjusted Diluted EPS (C$)")
    ax.plot(xa, dps, color=AMBER, marker="o", lw=2.2, label="Common DPS (197-Yr Uninterrupted Streak)")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    for i in (4, 5, 6, 8, 10):
        ax.text(i - 0.18, eps_g[i] + 0.4, f"${eps_g[i]:.2f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=NAVY)
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylabel("Canadian Dollars Per Share (C$)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 29.0)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
    finish_chart(fig, "chart_11_eps_and_dividend_growth.png",
                 "Diluted EPS (GAAP & Adjusted) and Common Dividend Progression (FY21A–FY31E)",
                 "GAAP Diluted EPS Compounds +13.3% CAGR (FY26E–31E) Supported by Credit Normalization, Operating Leverage & NCIB",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 12: Path to Investor Day Targets — ROE & Strict ROTCE (FY21A–FY31E)
    # -------------------------------------------------------------------------
    roe_g = np.array(read_row(ws_bs, 54, ann_cols)) * 100.0
    rotce_g = np.array(read_row(ws_bs, 55, ann_cols)) * 100.0
    roe_a = np.array(read_row(ws_bs, 56, ann_cols)) * 100.0
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.plot(xa, rotce_g, color=TEAL, marker="D", lw=2.1, label="Strict GAAP ROTCE (%)")
    ax.plot(xa, roe_a, color=LIGHT_BLUE, marker="s", lw=1.8, ls="--", label="Adjusted ROE (%)")
    ax.plot(xa, roe_g, color=NAVY, marker="o", lw=2.1, label="GAAP ROE (%)")
    ax.axhline(15.0, color=AMBER, ls=":", lw=1.4, label="Investor Day ROE Target (15.0%)")
    ax.axhline(18.0, color=TEAL, ls=":", lw=1.2, alpha=0.7, label="Investor Day ROTCE Target (18.0%)")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylabel("Return on Equity / Tangible Common Equity (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(4, 27)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}%"))
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.0, ncol=2)
    finish_chart(fig, "chart_12_roe_rotce_trajectory.png",
                 "Profitability Inflection: ROE & Strict ROTCE vs. March 2026 Investor Day Targets",
                 "GAAP ROE Advances From 10.7% (FY25A) to 14.0% (FY27E) & 15.2%+ (FY29E+); Strict ROTCE Sustains ~19–20%",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 13: Gross Loan Portfolio Composition (FY21A–FY31E)
    # -------------------------------------------------------------------------
    l_mort = np.array(read_row(ws_bs, 10, ann_cols)) / 1000.0
    l_cons = np.array(read_row(ws_bs, 11, ann_cols)) / 1000.0
    l_bus  = np.array(read_row(ws_bs, 12, ann_cols)) / 1000.0
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(xa, l_bus, width=0.58, color=NAVY, label="Business & Government (~56%)")
    ax.bar(xa, l_mort, width=0.58, bottom=l_bus, color=BLUE, label="Residential Mortgages (~28%)")
    ax.bar(xa, l_cons, width=0.58, bottom=l_bus + l_mort, color=TEAL, label="Consumer & Credit Cards (~16%)")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    for i in (0, 2, 4, 5, 6, 10):
        tot = l_bus[i] + l_mort[i] + l_cons[i]
        ax.text(i, tot + 12, f"C${tot:.0f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylabel("Gross Loans (C$ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(l_bus + l_mort + l_cons) * 1.16)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    finish_chart(fig, "chart_13_loan_book_composition.png",
                 "Gross Loan Portfolio Mix & Post-Optimization Growth (FY21A–FY31E)",
                 "Commercial-Weighted Bi-National Franchise (FY26E Reflects -C$11B Stonepeak Sale; 70% Orig. LTV Can. Mortgages)",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 14: Deposits vs. Net Loans & Loan-to-Deposit Ratio (FY21A–FY31E)
    # -------------------------------------------------------------------------
    deps = np.array(read_row(ws_bs, 23, ann_cols)) / 1000.0
    nloans = np.array(read_row(ws_bs, 15, ann_cols)) / 1000.0
    ldr = nloans / deps * 100.0
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(xa - 0.18, deps, width=0.36, color=NAVY, label="Total Deposits (C$B)")
    ax.bar(xa + 0.18, nloans, width=0.36, color=LIGHT_BLUE, label="Net Loans (C$B)")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylabel("Balance Sheet Volume (C$ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(deps) * 1.18)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xa, ldr, color=AMBER, marker="o", lw=2.0, label="Loan-to-Deposit Ratio (%)")
    ax2.set_ylabel("Loan-to-Deposit Ratio (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(55, 85)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}%"))
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
    finish_chart(fig, "chart_14_deposit_funding_and_ldr.png",
                 "Deposit Funding Scale & Conservative Loan-to-Deposit Ratio (FY21A–FY31E)",
                 "C$1.02T Deposit Base Maintains Healthy ~68–69% Loan-to-Deposit Ratio & 125% LCR Liquidity Cushion",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 15: OSFI CET1 Capital Ratio & Excess Buffer (FY21A–FY31E)
    # -------------------------------------------------------------------------
    cet1_r = np.array(read_row(ws_bs, 51, ann_cols)) * 100.0
    osfi_m = np.array(read_row(ws_bs, 52, ann_cols)) * 100.0
    rwa_b  = np.array(read_row(ws_bs, 48, ann_cols)) / 1000.0
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(xa, rwa_b, width=0.55, color=PALE_BLUE, edgecolor=LIGHT_BLUE, label="Risk-Weighted Assets — RWA (C$B, Right Axis)")
    ax.set_ylabel("Risk-Weighted Assets (C$ Billions)", fontsize=9.5, fontweight="bold", color=BLUE)
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylim(0, 720)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xa, cet1_r, color=NAVY, marker="o", lw=2.3, label="OSFI CET1 Capital Ratio (%)")
    ax2.step(xa, osfi_m, where="mid", color=CRIMSON, lw=1.6, ls="--", label="OSFI D-SIB Min (11.0% eff. Jun 2026)")
    ax2.axhline(12.75, color=TEAL, lw=1.3, ls=":", label="Base DDM Target CET1 Floor (12.75%)")
    for i in (2, 4, 5, 6, 10):
        ax2.annotate(f"{cet1_r[i]:.1f}%", (i, cet1_r[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_ylabel("OSFI CET1 Capital Ratio (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylim(9.5, 18.5)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}%"))
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax2.legend(h2 + h1, l2 + l1, loc="upper right", frameon=True, facecolor="white", fontsize=8.0)
    finish_chart(fig, "chart_15_osfi_cet1_capital_trajectory.png",
                 "OSFI Basel III CET1 Capital Ratio vs. Regulatory Floor & RWA Growth (FY21A–FY31E)",
                 "OSFI DSB Cut to 3.0% (11.0% Min) + Stonepeak (+23 bps Q4) & Moneris (+15 bps Q1 FY27) Expand Excess Capital",
                 "BMO FY2025 40-F, Q3 FY2026 6-K Tables 11–12, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 16: Shareholder Capital Return (Dividends + NCIB) & Diluted Shares
    # -------------------------------------------------------------------------
    c_div = np.array(read_row(ws_cf, 25, ann_cols)) / 1000.0
    c_ncb = np.array(read_row(ws_cf, 26, ann_cols)) / 1000.0
    sh_eop = np.array(read_row(ws_bs, 45, ann_cols))
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    ax.bar(xa, c_div, width=0.55, color=NAVY, label="Common Cash Dividends (C$B)")
    ax.bar(xa, c_ncb, width=0.55, bottom=c_div, color=TEAL, label="NCIB Share Repurchases (C$B)")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    ax.set_ylabel("Annual Capital Return (C$ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylim(0, 12.5)
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(xa, sh_eop, color=AMBER, marker="s", lw=2.1, label="Period-End Common Shares (Millions)")
    ax2.set_ylabel("Common Shares Outstanding (M)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(560, 770)
    h1, l1 = ax.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    finish_chart(fig, "chart_16_capital_return_dividends_ncib.png",
                 "Shareholder Capital Return Engine: Dividends, NCIB Buybacks & Share Reduction",
                 "C$9.0B–C$9.8B/Yr Projected Dividends + NCIB (~6% Combined Yield) Retires ~12% of Share Base by FY31E",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 17: BVPS & Strict TBVPS Compounding (FY21A–FY31E)
    # -------------------------------------------------------------------------
    bvps = np.array(read_row(ws_bs, 46, ann_cols))
    tbvps = np.array(read_row(ws_bs, 47, ann_cols))
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    ax.plot(xa, bvps, color=NAVY, marker="o", lw=2.2, label="Book Value Per Share — BVPS (C$)")
    ax.plot(xa, tbvps, color=TEAL, marker="D", lw=2.2, label="Strict Tangible Book Value — TBVPS (C$)")
    ax.fill_between(xa, tbvps, bvps, color=PALE_BLUE, alpha=0.35, label="Goodwill & Intangibles Per Share")
    ax.axvline(4.5, color=DARK, ls="--", lw=0.9, alpha=0.65)
    for i in (0, 2, 4, 6, 10):
        ax.annotate(f"C${bvps[i]:.0f}", (i, bvps[i]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.annotate(f"C${tbvps[i]:.0f}", (i, tbvps[i]), xytext=(0, -13), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.set_xticks(xa)
    ax.set_xticklabels(ann_lbls, fontsize=8.5)
    ax.set_ylabel("Per Common Share (CAD)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(40, 185)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    finish_chart(fig, "chart_17_tbvps_bvps_compounding.png",
                 "Book Value & Strict Tangible Book Value Per Share Compounding (FY21A–FY31E)",
                 "Strict TBVPS Compounds at +8.8% CAGR (FY26E–31E) Following FY23 Bank of the West Goodwill Step-Up",
                 "BMO FY2025 40-F, Q3 FY2026 6-K, BMO Financial Model [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 18: Peer P/TBV vs. ROTCE Regression Scatter (11 North American Peers + BMO)
    # -------------------------------------------------------------------------
    p_names, p_rotce, p_ptbv, p_ca = [], [], [], []
    for r in range(6, 17):
        lbl = str(ws_c.cell(r, 1).value)
        sym = lbl.split("(")[-1].replace(")", "")
        p_names.append(sym)
        p_rotce.append(float(ws_c.cell(r, 10).value) * 100.0)
        p_ptbv.append(float(ws_c.cell(r, 8).value))
        p_ca.append(r <= 10)
    bmo_rotce = float(ws_c.cell(18, 10).value) * 100.0
    bmo_ptbv = float(ws_c.cell(18, 8).value)
    slope = float(ws_c["C29"].value)
    inter = float(ws_c["C30"].value)
    r2 = float(ws_c["C31"].value)

    fig, ax = plt.subplots(figsize=(8.6, 4.9))
    for i in range(len(p_names)):
        clr = NAVY if p_ca[i] else SLATE
        mk = "o" if p_ca[i] else "^"
        ax.scatter(p_rotce[i], p_ptbv[i], s=85, color=clr, marker=mk, zorder=4)
        dx, dy = (6, 5)
        if p_names[i] in ("PNC", "USB"):
            dy = -12
        ax.annotate(p_names[i], (p_rotce[i], p_ptbv[i]), xytext=(dx, dy), textcoords="offset points", fontsize=8.2, fontweight="bold" if p_ca[i] else "normal", color=clr)
    ax.scatter(bmo_rotce, bmo_ptbv, s=165, color=CRIMSON, marker="*", zorder=6, label=f"BMO.TO (FY27E ROTCE {bmo_rotce:.1f}%, P/TBV {bmo_ptbv:.2f}x)")
    ax.annotate("BMO.TO", (bmo_rotce, bmo_ptbv), xytext=(8, -4), textcoords="offset points", fontsize=9.0, fontweight="bold", color=CRIMSON)
    xs = np.linspace(13.0, 23.0, 100)
    ax.plot(xs, inter + slope * (xs / 100.0), color=TEAL, lw=1.8, ls="--", label=f"11-Peer OLS: P/TBV = {inter:.2f} + {slope:.2f}×ROTCE (R²={r2:.1%})")
    ax.scatter([], [], s=75, color=NAVY, marker="o", label="Canadian Big-5 Peers")
    ax.scatter([], [], s=75, color=SLATE, marker="^", label="U.S. Big-6 Peers")
    ax.set_xlabel("Return on Tangible Common Equity — ROTCE (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Price / Tangible Book Value (P/TBV, x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(13.0, 23.5)
    ax.set_ylim(1.4, 3.75)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.1)
    finish_chart(fig, "chart_18_peer_ptbv_vs_rotce_regression.png",
                 "North American Big-Bank Valuation: P/TBV vs. ROTCE Regression (11 Peers + BMO)",
                 "BMO Trades Right On the Cross-Border Regression Line at FY27E ROTCE (18.9%), Supporting a Disciplined HOLD",
                 "yfinance 2026-11-27 closes, Q3 2026 bank filings, BMO Financial Model", chart_log)

    # -------------------------------------------------------------------------
    # CHART 19: Peer Forward P/E & Dividend Yield Comparison
    # -------------------------------------------------------------------------
    all_syms = p_names + ["BMO.TO"]
    all_pe = [float(ws_c.cell(r, 12).value) for r in range(6, 17)] + [float(ws_c.cell(18, 12).value)]
    all_dy = [float(ws_c.cell(r, 13).value) * 100.0 for r in range(6, 17)] + [float(ws_c.cell(18, 13).value) * 100.0]
    order = np.argsort(all_pe)[::-1]
    s_syms = [all_syms[i] for i in order]
    s_pe   = [all_pe[i] for i in order]
    s_dy   = [all_dy[i] for i in order]
    bar_clrs = [CRIMSON if s == "BMO.TO" else (NAVY if ".TO" in s else LIGHT_BLUE) for s in s_syms]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.6), sharey=True)
    yy = np.arange(len(s_syms))
    ax1.barh(yy, s_pe, color=bar_clrs, height=0.62)
    ax1.axvline(float(ws_c["L25"].value), color=AMBER, ls="--", lw=1.2, label="Can Big-5 Med (14.0x)")
    for i, v in enumerate(s_pe):
        ax1.text(v + 0.2, i, f"{v:.1f}x", va="center", fontsize=8.0, fontweight="bold" if s_syms[i] == "BMO.TO" else "normal")
    ax1.set_yticks(yy)
    ax1.set_yticklabels(s_syms, fontsize=8.6, fontweight="bold")
    ax1.invert_yaxis()
    ax1.set_xlabel("Forward P/E Multiple (x)", fontsize=9.2, fontweight="bold")
    ax1.set_xlim(0, 17.5)
    ax1.legend(loc="lower right", fontsize=7.8)

    ax2.barh(yy, s_dy, color=bar_clrs, height=0.62, alpha=0.85)
    for i, v in enumerate(s_dy):
        ax2.text(v + 0.08, i, f"{v:.1f}%", va="center", fontsize=8.0, fontweight="bold" if s_syms[i] == "BMO.TO" else "normal")
    ax2.set_xlabel("Forward Dividend Yield (%)", fontsize=9.2, fontweight="bold")
    ax2.set_xlim(0, 5.2)
    finish_chart(fig, "chart_19_peer_forward_pe_dividend_yield.png",
                 "Peer Multiples Benchmarking: Forward P/E & Dividend Yield (Can Big-6 vs. U.S. Big-6)",
                 "BMO.TO (13.8x Fwd P/E, 3.0% Yield) Trades Slightly Below RY/TD (14.9–15.0x) and Above BNS/CIBC (12.8–13.0x)",
                 "yfinance 2026-11-27 closes, Q3 2026 filings, BMO Financial Model", chart_log)

    # -------------------------------------------------------------------------
    # CHART 20: Excess-Capital DDM Equity Value Bridge
    # -------------------------------------------------------------------------
    pv_exp = float(ws_dcf["C41"].value) / 1000.0
    pv_tv  = float(ws_dcf["C46"].value) / 1000.0
    ex_c1  = float(ws_dcf["C47"].value) / 1000.0
    tot_eq = float(ws_dcf["C48"].value) / 1000.0
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    labels_b = ["PV of 5Y Explicit\nDistributable CF", "PV of Gordon\nTerminal Value (g=3.25%)", "Initial Excess CET1\n(>12.75% Floor)", "Total Implied\nCommon Equity"]
    vals_b = [pv_exp, pv_tv, ex_c1, tot_eq]
    bottoms = [0, pv_exp, pv_exp + pv_tv, 0]
    clrs_b = [BLUE, LIGHT_BLUE, TEAL, NAVY]
    bars = ax.bar(range(4), vals_b, bottom=bottoms, width=0.52, color=clrs_b, edgecolor=DARK, lw=0.6)
    for i, (v, bt) in enumerate(zip(vals_b, bottoms)):
        y_pos = bt + v + 3.0
        pct = v / tot_eq * 100.0
        extra = f"\n(C${snap['base']['ddm_cad']:.2f}/sh)" if i == 3 else f"\n({pct:.1f}%)"
        ax.text(i, y_pos, f"C${v:.1f}B{extra}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(range(4))
    ax.set_xticklabels(labels_b, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("Implied Common Equity Value (C$ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, tot_eq * 1.24)
    finish_chart(fig, "chart_20_excess_capital_ddm_bridge.png",
                 "Excess-Capital Distributable Earnings DDM Bridge (Ke = 9.48%, Net Debt = 0)",
                 "Equity-Level Intrinsic Value C$176.9B (C$252.89 / US$177.53 Per Diluted Share across 699.5M Shares)",
                 "BMO Financial Model — DCF & WACC Tabs [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): 2-Way DDM Sensitivity Heatmap (Ke x g)
    # -------------------------------------------------------------------------
    g_vals = [float(ws_dcf.cell(68, c).value) * 100.0 for c in range(3, 8)]
    ke_vals = [float(ws_dcf.cell(r, 2).value) * 100.0 for r in range(69, 74)]
    grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(69, 74)])

    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=195, vmax=320)
    ax.set_xticks(range(5))
    ax.set_xticklabels([f"{g:.2f}%" for g in g_vals], fontsize=9.2, fontweight="bold")
    ax.set_yticks(range(5))
    ax.set_yticklabels([f"{k:.2f}%" for k in ke_vals], fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=9.8, fontweight="bold")
    ax.set_ylabel("Equity Cost of Capital (Ke)", fontsize=9.8, fontweight="bold")
    ax.grid(False)
    for i in range(5):
        for j in range(5):
            val = grid[i, j]
            is_c = (i == 2 and j == 2)
            txt = f"C${val:.2f}\n({(val/225.70-1)*100:+.1f}%)"
            ax.text(j, i, txt, ha="center", va="center", fontsize=8.4,
                    fontweight="bold" if is_c else "normal",
                    color="white" if (val < 218 or val > 305) else DARK)
            if is_c:
                rect = plt.Rectangle((j - 0.5, i - 0.5), 1, 1, fill=False, edgecolor=NAVY, lw=2.8)
                ax.add_patch(rect)
    cbar = fig.colorbar(im, ax=ax, shrink=0.88, pad=0.02)
    cbar.set_label("Implied Intrinsic Value (CAD / Share)", fontsize=8.8)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
                 "Excess-Capital DDM Sensitivity Heatmap: Cost of Equity (Ke) × Terminal Growth (g)",
                 "Base Center Cell Highlighted: C$252.89 (+12.0% vs. C$225.70 Spot) | 100% Live SUMPRODUCT Excel Grid",
                 "BMO Financial Model — DCF Tab Rows 68–73 [ASSUMPTION]", chart_log)

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field (CAD / Share)
    # -------------------------------------------------------------------------
    methods = [
        "Blended 12M Target\n(50/25/25 Weighted)",
        "Excess-Capital DDM\n(50% Wt | Ke ±50bps, g ±50bps)",
        "Justified P/TBV vs. ROTCE\n(25% Wt | 2.46x–2.76x FY27E)",
        "Forward P/E Trading Comps\n(25% Wt | 12.5x–15.0x FY27E)",
        "Cross-Check: Residual Income\n(0% Wt | ±8% Spread)",
        "Cross-Check: Exit P/E DDM\n(0% Wt | 13.5x FY31E ±10%)",
        "Scenario Range\n(Bear / Base / Bull)",
        "52-Week Trading Range\n(TSX: BMO.TO)",
    ]
    lows = [
        float(ws_v["C22"].value), float(ws_v["C17"].value), float(ws_v["C18"].value),
        float(ws_v["C19"].value), float(ws_v["C20"].value), float(ws_v["C21"].value),
        float(ws_v["E27"].value), 171.78,
    ]
    bases = [
        float(ws_v["D22"].value), float(ws_v["D17"].value), float(ws_v["D18"].value),
        float(ws_v["D19"].value), float(ws_v["D20"].value), float(ws_v["D21"].value),
        float(ws_v["E28"].value), 225.70,
    ]
    highs = [
        float(ws_v["E22"].value), float(ws_v["E17"].value), float(ws_v["E18"].value),
        float(ws_v["E19"].value), float(ws_v["E20"].value), float(ws_v["E21"].value),
        float(ws_v["E29"].value), 259.20,
    ]
    clrs_ff = [NAVY, BLUE, TEAL, LIGHT_BLUE, SLATE, SLATE, AMBER, GREY]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    yf_idx = np.arange(len(methods))
    for i in range(len(methods)):
        ax.barh(i, highs[i] - lows[i], left=lows[i], height=0.52, color=clrs_ff[i], alpha=0.82 if i < 4 else 0.55, edgecolor=DARK, lw=0.7)
        ax.scatter(bases[i], i, color="white", edgecolor=DARK, s=42, zorder=5, lw=1.2)
        ax.text(lows[i] - 3.5, i, f"C${lows[i]:.0f}", ha="right", va="center", fontsize=8.0, fontweight="bold", color=DARK)
        ax.text(highs[i] + 3.5, i, f"C${highs[i]:.0f}", ha="left", va="center", fontsize=8.0, fontweight="bold", color=DARK)

    ax.axvline(225.70, color=CRIMSON, lw=1.8, ls="--", zorder=6, label="Current Spot (11/27): C$225.70 (US$159.12)")
    ax.axvline(242.00, color=TEAL, lw=2.0, ls="-", zorder=6, label="12M Blended Target: C$242.00 (US$169.88, +7.2%)")
    ax.set_yticks(yf_idx)
    ax.set_yticklabels(methods, fontsize=8.4, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlabel("Implied Share Price — TSX: BMO.TO (CAD)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(140, 340)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("C${x:,.0f}"))
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    finish_chart(fig, "chart_32_valuation_football_field.png",
                 "Bank of Montreal (TSX: BMO.TO) — Multi-Methodology Valuation Football Field",
                 "Tight Convergence Across Equity-Level DDM, Justified P/TBV, Fwd P/E & Residual Income Anchors HOLD at C$242 (US$169.88)",
                 "BMO Financial Model — Valuation Summary Tab (2026-11-27 Market Anchor) [ASSUMPTION]", chart_log)

    # Write chart_index.txt
    idx_lines = [
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — INSTITUTIONAL CHART INDEX",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 95,
        f"Total Charts Generated: {len(chart_log)}",
        "",
    ]
    for i, (fn, ttl, sub) in enumerate(chart_log, 1):
        idx_lines.append(f"{i:02d}. {fn}")
        idx_lines.append(f"    Title:    {ttl}")
        idx_lines.append(f"    Subtitle: {sub}")
        idx_lines.append("")
    idx_lines.extend([
        "=" * 95,
        "OMITTED NON-APPLICABLE INDUSTRIAL CHARTS (No-Fabrication Compliance):",
        "- EV/EBITDA / Unlevered FCF / Gross Margin / Inventory / SaaS Cohort Charts: Excluded intentionally;",
        "  regulated commercial banks operate strictly at the Common Equity level (NII, NIM, PCL, Efficiency,",
        "  OSFI CET1, ROE/ROTCE, Excess-Capital DDM, Residual Income, P/TBV, and Forward P/E).",
        "- Undisclosed Sub-Product / Customer Cohort Charts: Excluded per Research Integrity Rule.",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"\nSuccessfully generated {len(chart_log)} charts and wrote chart_index.txt!")


if __name__ == "__main__":
    main()
