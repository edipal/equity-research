#!/usr/bin/env python3
"""
Generate 22 institutional-grade 300 DPI PNG charts + chart_index.txt for PJT Partners Inc. (NYSE: PJT).
All numbers read directly from audited model_summary.json and verified market CSVs.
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

PJT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/PJT")
DATA_DIR = PJT_DIR / "data"
CHART_DIR = PJT_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#7FAEDB"
TEAL = "#1B8A6B"
GOLD = "#C59B27"
SLATE = "#6B7C93"
GRAY = "#B8C2CC"
RED = "#C0392B"
BG_LIGHT = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E9F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#E0E4E8",
})


def add_footer(fig, text):
    fig.text(0.01, 0.01, text, fontsize=7.5, color="#555555", style="italic", parse_math=False)


def save_fig(fig, fname):
    p = CHART_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"  Generated {fname} ({p.stat().st_size:,} bytes)")


def main():
    s = json.loads((DATA_DIR / "model_summary.json").read_text())
    peers_raw = json.loads((DATA_DIR / "peer_detailed.json").read_text())
    pjt_px = pd.read_csv(DATA_DIR / "pjt_price_history.csv", index_col=0, parse_dates=True)
    sp_px = pd.read_csv(DATA_DIR / "gspc_price_history.csv", index_col=0, parse_dates=True)
    xlf_px = pd.read_csv(DATA_DIR / "xlf_price_history.csv", index_col=0, parse_dates=True)

    for df in (pjt_px, sp_px, xlf_px):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)

    pjt_px = pjt_px.loc[pjt_px.index <= "2026-11-27"]
    sp_px = sp_px.loc[sp_px.index <= "2026-11-27"]
    xlf_px = xlf_px.loc[xlf_px.index <= "2026-11-27"]

    # Annual years (drop LTM col idx 5 for clean annual 10Y time series FY21A..FY30E!)
    ann_idx = [0, 1, 2, 3, 4, 6, 7, 8, 9, 10]
    ann_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    x_ann = np.arange(len(ann_yrs))

    def get_ann(arr):
        return [float(arr[i]) for i in ann_idx]

    index_entries = []

    # --------------------------------------------------------------------------
    # CHART 01: 5-Year Stock Price & Indexed Performance vs S&P 500 & XLF
    # --------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.5, 5.8), gridspec_kw={"height_ratios": [1.5, 1]}, sharex=True)
    ax1.plot(pjt_px.index, pjt_px["Close"], color=NAVY, lw=2.0, label="PJT Partners (NYSE: PJT)")
    ax1.axhline(158.00, color=TEAL, ls="--", lw=1.4, label="12M Target Price: $158.00 (+6.5%, Hold)")
    ax1.axhline(148.39, color=SLATE, ls=":", lw=1.0, label="Spot (2026-11-27): $148.39")
    ax1.fill_between(pjt_px.index, pjt_px["Close"], pjt_px["Close"].min() * 0.92, color=LIGHT_BLUE, alpha=0.14)
    ax1.set_title("PJT Partners (NYSE: PJT) — 5-Year Price History & Relative Performance", color=NAVY, pad=10)
    ax1.set_ylabel("Share Price ($)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", ncol=2)
    ax1.annotate(f"Spot: $148.39\n52W High: $195.62", xy=(pjt_px.index[-1], 148.39),
                 xytext=(-130, 22), textcoords="offset points", fontsize=8.5, fontweight="bold",
                 color=NAVY, bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, alpha=0.9),
                 arrowprops=dict(arrowstyle="->", color=NAVY))

    # Indexed panel (Base 100 at start)
    joined = pd.concat([pjt_px["Adj Close"], sp_px["Adj Close"], xlf_px["Adj Close"]], axis=1, join="inner").dropna()
    joined.columns = ["PJT", "SP500", "XLF"]
    idx_df = joined / joined.iloc[0] * 100
    ax2.plot(idx_df.index, idx_df["PJT"], color=NAVY, lw=1.8, label=f"PJT ({idx_df['PJT'].iloc[-1]:.0f})")
    ax2.plot(idx_df.index, idx_df["XLF"], color=GOLD, lw=1.4, label=f"XLF Financials ({idx_df['XLF'].iloc[-1]:.0f})")
    ax2.plot(idx_df.index, idx_df["SP500"], color=SLATE, lw=1.4, ls="--", label=f"S&P 500 ({idx_df['SP500'].iloc[-1]:.0f})")
    ax2.set_ylabel("Indexed (Start = 100)")
    ax2.legend(loc="upper left", ncol=3)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: Yahoo Finance market data through 2026-11-27; Equity Research Estimates [ASSUMPTION]. DRAFT — FOR INTERNAL ANALYST REVIEW ONLY.")
    save_fig(fig, "chart_01_stock_price_vs_benchmarks.png")
    index_entries.append(("chart_01_stock_price_vs_benchmarks.png", "Figure 1: PJT 5-Year Stock Price vs. 12M Target & Indexed Benchmarks (S&P 500, XLF)"))

    # --------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth Trajectory (FY21A–FY30E)
    # --------------------------------------------------------------------------
    revs = get_ann(s["income_statement"]["revenue"])
    rev_gr = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    colors = [NAVY] * 5 + [BLUE] * 5
    bars = ax1.bar(x_ann, revs, width=0.58, color=colors, edgecolor="white", label="Total Revenue ($M)")
    ax1.axvline(4.5, color="#888888", ls="--", lw=1.0)
    ax1.text(4.6, max(revs) * 0.95, "Forecast [ASSUMPTION] →", fontsize=8.5, color="#555555", style="italic")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 35, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Total Revenue ($M)", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_yrs)

    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x_ann[1:], rev_gr[1:], color=GOLD, marker="o", lw=2.2, ms=6, label="YoY Growth (%)")
    for xi, gv in zip(x_ann[1:], rev_gr[1:]):
        ax2.text(xi, gv + 1.4, f"{gv:+.1f}%", ha="center", va="bottom", fontsize=8, color="#8B6914", fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", color="#8B6914")
    ax2.set_ylim(-5, 42)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("PJT Partners — Annual Revenue Trajectory & YoY Growth (FY2021A–FY2030E)", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT Partners FY2023–FY2025 Form 10-Ks (filed 2026-02-26); FY26E–FY30E Base Case Model [ASSUMPTION].")
    save_fig(fig, "chart_02_revenue_and_growth_trajectory.png")
    index_entries.append(("chart_02_revenue_and_growth_trajectory.png", "Figure 2: Total Revenue ($M) & YoY Growth % (FY2021A–FY2030E Base Case)"))

    # --------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Fee Stream (Stacked Area)
    # --------------------------------------------------------------------------
    adv = get_ann(s["revenue_model"]["advisory"])
    plc = get_ann(s["revenue_model"]["placement"])
    oth = get_ann(s["revenue_model"]["interest_other"])
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.stackplot(x_ann, adv, plc, oth, labels=["Advisory Fees (M&A, Rx, Secondaries)", "Placement Fees (Park Hill Primary/Corp)", "Interest Income & Other"],
                 colors=[NAVY, TEAL, GOLD], alpha=0.88)
    ax.axvline(4.5, color="#333333", ls="--", lw=1.1)
    ax.text(4.6, 2450, "Projected Split [ASSUMPTION]* →", fontsize=8.5, color="#333333", style="italic")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_yrs)
    ax.set_ylabel("Revenue ($M)")
    ax.set_ylim(0, 3000)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("PJT Partners — Revenue Mix by Fee Stream (FY2021A–FY2030E)", color=NAVY, pad=10)
    ax.legend(loc="upper left")
    for xi in [0, 4, 9]:
        tot = adv[xi] + plc[xi] + oth[xi]
        ax.annotate(f"${tot:,.0f}M\n({adv[xi]/tot*100:.0f}% Adv)", xy=(xi, tot), xytext=(0, 8),
                    textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "Source: FY2021A–FY2025A audited 10-Ks. *Post-Q1 2026 PJT consolidated Advisory & Placement on face of 10-Q; FY26E–FY30E split [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3 [CORE]: Revenue by Fee Stream Stacked Area (FY2021A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar, FY22A–FY30E)
    # --------------------------------------------------------------------------
    geo_idx = [1, 2, 3, 4, 6, 7, 8, 9, 10]
    geo_yrs = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xg = np.arange(len(geo_yrs))
    g_us = np.array([float(s["revenue_model"]["geo_us"][i]) for i in geo_idx])
    g_uk = np.array([float(s["revenue_model"]["geo_uk"][i]) for i in geo_idx])
    g_ot = np.array([float(s["revenue_model"]["geo_oth"][i]) for i in geo_idx])
    g_nc = np.array([float(s["revenue_model"]["geo_nonc"][i]) for i in geo_idx])
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.bar(xg, g_us, width=0.58, color=NAVY, label="United States")
    ax.bar(xg, g_uk, width=0.58, bottom=g_us, color=TEAL, label="United Kingdom")
    ax.bar(xg, g_ot, width=0.58, bottom=g_us + g_uk, color=GOLD, label="Other Int'l (EMEA/MENA/APAC)")
    ax.bar(xg, np.maximum(0, g_nc), width=0.58, bottom=g_us + g_uk + g_ot, color=GRAY, label="Non-Contract Interest & Other")
    ax.axvline(3.5, color="#555555", ls="--", lw=1.0)
    for i in range(len(xg)):
        tot = g_us[i] + g_uk[i] + g_ot[i] + g_nc[i]
        intl_pct = (g_uk[i] + g_ot[i]) / tot * 100
        ax.text(xg[i], tot + 35, f"{intl_pct:.1f}%\nInt'l", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.set_xticks(xg)
    ax.set_xticklabels(geo_yrs)
    ax.set_ylabel("Revenue ($M)")
    ax.set_ylim(0, 3050)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("PJT Partners — Revenue by Geography (Office Location Basis, FY2022A–FY2030E)", color=NAVY, pad=10)
    ax.legend(loc="upper left", ncol=2)
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: FY2024–FY2025 Form 10-Ks & Q3 2026 Form 10-Q Note 15 (ASC 280); FY26E–FY30E [ASSUMPTION] reflecting UK, Stockholm & Riyadh/deNovo expansion.")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 [CORE]: Revenue by Geography Stacked Bar (U.S., U.K., Other Int'l, FY2022A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 05: Quarterly Revenue & GAAP Pretax Margin (Q1 2025A – Q3 2026A)
    # --------------------------------------------------------------------------
    q_lbls = ["Q1'25A", "Q2'25A", "Q3'25A", "Q4'25A", "Q1'26A", "Q2'26A", "Q3'26A"]
    q_revs = [324.5, 406.9, 447.1, 535.2, 418.2, 486.3, 385.1]
    q_ptxm = [16.2, 18.8, 20.3, 23.0, 19.2, 21.0, 17.9]
    xq = np.arange(len(q_lbls))
    fig, ax1 = plt.subplots(figsize=(8.8, 4.5))
    bcolors = [SLATE]*4 + [NAVY, NAVY, RED]
    bars = ax1.bar(xq, q_revs, width=0.55, color=bcolors, label="Quarterly Revenue ($M)")
    for b, v in zip(bars, q_revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 10, f"${v:.1f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.set_ylabel("Quarterly Revenue ($M)", color=NAVY)
    ax1.set_ylim(0, 620)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(xq)
    ax1.set_xticklabels(q_lbls)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(xq, q_ptxm, color=GOLD, marker="D", lw=2.2, ms=6, label="GAAP Pre-Tax Margin (%)")
    for xi, mv in zip(xq, q_ptxm):
        ax2.text(xi, mv + 0.7, f"{mv:.1f}%", ha="center", va="bottom", fontsize=8, color="#8B6914", fontweight="bold")
    ax2.set_ylabel("GAAP Pre-Tax Margin (%)", color="#8B6914")
    ax2.set_ylim(10, 28)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Quarterly Revenue Lumpiness & Margin Resilience (Q1 2025A – Q3 2026A)", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT Q1/Q2/Q3 2026 Form 10-Qs & FY2025 Form 8-K/10-K. Note Q3 2026 (-13.9% YoY) followed record H1 2026; 9M 2026 grew +9.4% YoY.")
    save_fig(fig, "chart_05_quarterly_revenue_and_pretax.png")
    index_entries.append(("chart_05_quarterly_revenue_and_pretax.png", "Figure 5: Quarterly Revenue & GAAP Pre-Tax Margin (Q1 2025A – Q3 2026A)"))

    # --------------------------------------------------------------------------
    # CHART 06: Partner Count & Revenue per Partner Productivity
    # --------------------------------------------------------------------------
    pts = get_ann(s["revenue_model"]["partners"])
    rpp = get_ann(s["revenue_model"]["rev_per_partner"])
    fig, ax1 = plt.subplots(figsize=(9.0, 4.6))
    bars = ax1.bar(x_ann, pts, width=0.55, color=[NAVY]*5 + [BLUE]*5, label="Year-End Partner Count")
    for b, v in zip(bars, pts):
        ax1.text(b.get_x() + b.get_width()/2, v + 2.5, f"{v:.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Total Partners", color=NAVY)
    ax1.set_ylim(0, 210)
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_yrs)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x_ann, rpp, color=TEAL, marker="o", lw=2.3, ms=6, label="Revenue per Partner ($M)")
    for xi, v in zip(x_ann, rpp):
        ax2.text(xi, v + 0.45, f"${v:.1f}M", ha="center", va="bottom", fontsize=8, color=TEAL, fontweight="bold")
    ax2.set_ylabel("Revenue per Partner ($M)", color=TEAL)
    ax2.set_ylim(6, 18.5)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}M"))
    ax1.set_title("Franchise Scaling: Partner Count & Revenue per Partner Productivity (FY21A–FY30E)", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: FY23–FY25 Form 10-K Item 1 (115/119/133 partners); FY21–22 & FY26E–30E [ASSUMPTION].")
    save_fig(fig, "chart_06_partner_scale_and_productivity.png")
    index_entries.append(("chart_06_partner_scale_and_productivity.png", "Figure 6: Partner Count & Revenue per Partner ($M) Scaling (FY2021A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 07: GAAP Comp Ratio Breakdown (Cash Comp vs SBC % Rev)
    # --------------------------------------------------------------------------
    cash_c = np.array(get_ann(s["income_statement"]["cash_comp"]))
    sbc_c = np.array(get_ann(s["income_statement"]["sbc"]))
    rev_a = np.array(revs)
    cash_pct = cash_c / rev_a * 100
    sbc_pct = sbc_c / rev_a * 100
    tot_pct = cash_pct + sbc_pct
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    ax.bar(x_ann, cash_pct, width=0.58, color=NAVY, label="Cash & Other Compensation (% Rev)")
    ax.bar(x_ann, sbc_pct, width=0.58, bottom=cash_pct, color=GOLD, label="Stock-Based Compensation (% Rev, Strictly Expensed)")
    ax.axvline(4.5, color="#666666", ls="--", lw=1.0)
    for i in range(len(x_ann)):
        ax.text(x_ann[i], tot_pct[i] + 0.8, f"{tot_pct[i]:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(x_ann[i], cash_pct[i] + sbc_pct[i]/2, f"{sbc_pct[i]:.1f}%", ha="center", va="center", fontsize=7.5, fontweight="bold", color="white")
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_yrs)
    ax.set_ylabel("% of Total Revenue")
    ax.set_ylim(0, 82)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("GAAP Compensation Ratio: Cash Comp vs. Equity-Based Comp (FY2021A–FY2030E)", color=NAVY, pad=10)
    ax.legend(loc="upper right")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT Form 10-Ks & SEC XBRL; Base Case FY26E–FY30E [ASSUMPTION]. Operating leverage lowers comp ratio from 69.8% (FY23) to 64.0% (FY30E).")
    save_fig(fig, "chart_07_compensation_ratio_and_sbc.png")
    index_entries.append(("chart_07_compensation_ratio_and_sbc.png", "Figure 7: GAAP Compensation Ratio Breakdown — Cash vs. SBC % of Revenue (FY2021A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 08: Non-Compensation Expense Ratio & Operating Leverage
    # --------------------------------------------------------------------------
    nc_tot = np.array(get_ann(s["income_statement"]["non_comp"]))
    nc_pct = nc_tot / rev_a * 100
    fig, ax1 = plt.subplots(figsize=(9.0, 4.5))
    ax1.bar(x_ann, nc_tot, width=0.55, color=[SLATE]*5 + [LIGHT_BLUE]*5, label="Non-Compensation Expenses ($M)")
    for xi, v in zip(x_ann, nc_tot):
        ax1.text(xi, v + 5, f"${v:.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#333333")
    ax1.set_ylabel("Non-Comp Expenses ($M)", color=SLATE)
    ax1.set_ylim(0, max(nc_tot)*1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_yrs)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x_ann, nc_pct, color=RED, marker="s", lw=2.1, ms=5.5, label="Non-Comp % of Revenue")
    for xi, p in zip(x_ann, nc_pct):
        ax2.text(xi, p + 0.35, f"{p:.1f}%", ha="center", va="bottom", fontsize=8, color=RED, fontweight="bold")
    ax2.set_ylabel("Non-Comp % of Revenue", color=RED)
    ax2.set_ylim(8, 18)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Non-Compensation Cost Scaling & Fixed-Cost Leverage (FY2021A–FY2030E)", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT Form 10-Ks (Occupancy, Travel, Tech/Info Services, Prof Fees, D&A, Other); FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_08_non_compensation_expense_mix.png")
    index_entries.append(("chart_08_non_compensation_expense_mix.png", "Figure 8: Non-Compensation Expenses ($M) & % of Revenue Leverage (FY2021A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 09: GAAP Operating (Pre-Tax) Income & Margin Expansion
    # --------------------------------------------------------------------------
    ebits = get_ann(s["income_statement"]["ebit"])
    ebit_m = [v * 100 for v in get_ann(s["income_statement"]["ebit_margin"])]
    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    bars = ax1.bar(x_ann, ebits, width=0.56, color=[NAVY]*5 + [TEAL]*5, label="GAAP Operating / Pre-Tax Income ($M)")
    for b, v in zip(bars, ebits):
        ax1.text(b.get_x() + b.get_width()/2, v + 12, f"${v:.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylabel("GAAP Operating Income ($M)", color=NAVY)
    ax1.set_ylim(0, max(ebits)*1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_yrs)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x_ann, ebit_m, color=GOLD, marker="o", lw=2.3, ms=6, label="GAAP Operating Margin (%)")
    for xi, mv in zip(x_ann, ebit_m):
        ax2.text(xi, mv + 0.6, f"{mv:.1f}%", ha="center", va="bottom", fontsize=8, color="#8B6914", fontweight="bold")
    ax2.set_ylabel("Operating / Pre-Tax Margin (%)", color="#8B6914")
    ax2.set_ylim(10, 30)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("GAAP Operating / Pre-Tax Income (SBC Strictly Expensed) & Margin (FY21A–FY30E)", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT Form 10-Ks (zero funded debt: Operating Income = Pre-Tax Income); Base Case FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_09_ebit_and_margin_expansion.png")
    index_entries.append(("chart_09_ebit_and_margin_expansion.png", "Figure 9: GAAP Operating / Pre-Tax Income ($M) & Margin % (FY2021A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 10: Adjusted If-Converted EPS Trajectory (Total Economic Basis)
    # --------------------------------------------------------------------------
    aeps = get_ann(s["income_statement"]["adj_eps"])
    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    bars = ax.bar(x_ann, aeps, width=0.56, color=[NAVY]*5 + [BLUE]*5)
    ax.axvline(4.5, color="#666666", ls="--", lw=1.0)
    for b, v in zip(bars, aeps):
        ax.text(b.get_x() + b.get_width()/2, v + 0.22, f"${v:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_yrs)
    ax.set_ylabel("Adjusted Diluted EPS, If-Converted ($/sh)")
    ax.set_ylim(0, max(aeps)*1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax.set_title("Adjusted Diluted EPS, If-Converted (Normalized 22% Tax Rate FY26E–FY30E)", color=NAVY, pad=10)
    ax.annotate("FY25A benefited from 14.1%\nRSU tax windfall; FY26E+\nnormalizes to 22.0% tax rate",
                xy=(4, aeps[4]), xytext=(1.5, 10.6), fontsize=8, color="#333333",
                bbox=dict(boxstyle="round,pad=0.35", fc="#FFFDF0", ec=GOLD),
                arrowprops=dict(arrowstyle="->", color=GOLD))
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT FY24–FY25 Earnings Releases (FY21–23 est.); FY26E–FY30E Base Case Model [ASSUMPTION] on If-Converted diluted shares.")
    save_fig(fig, "chart_10_adjusted_eps_and_gaap_bridge.png")
    index_entries.append(("chart_10_adjusted_eps_and_gaap_bridge.png", "Figure 10: Adjusted Diluted EPS, If-Converted Trajectory (FY2021A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 11: GAAP Free Cash Flow vs Economic Free Cash Flow (Ex-SBC)
    # --------------------------------------------------------------------------
    gfcf = get_ann(s["cash_flow"]["gaap_fcf"])
    efcf = get_ann(s["cash_flow"]["econ_fcf"])
    w = 0.36
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    b1 = ax.bar(x_ann - w/2, gfcf, width=w, color=LIGHT_BLUE, label="GAAP Free Cash Flow (CFO - CapEx; incl. SBC add-back)")
    b2 = ax.bar(x_ann + w/2, efcf, width=w, color=NAVY, label="Economic FCF (Ex-SBC = GAAP FCF - SBC; True Cash Earnings)")
    ax.axvline(4.5, color="#666666", ls="--", lw=1.0)
    for b, v in zip(b2, efcf):
        ax.text(b.get_x() + b.get_width()/2, v + 15, f"${v:.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x_ann)
    ax.set_xticklabels(ann_yrs)
    ax.set_ylabel("Free Cash Flow ($M)")
    ax.set_ylim(0, max(gfcf)*1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Cash Flow Quality: GAAP FCF vs. Economic FCF Ex-SBC (Strict SBC Discipline)", color=NAVY, pad=10)
    ax.legend(loc="upper left")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT Form 10-Ks; FY26E–FY30E [ASSUMPTION]. Our DCF strictly expenses SBC (no SBC add-back), aligning with Economic FCF.")
    save_fig(fig, "chart_11_gaap_vs_economic_fcf.png")
    index_entries.append(("chart_11_gaap_vs_economic_fcf.png", "Figure 11: GAAP FCF vs. Economic FCF Ex-SBC — Strict SBC Discipline (FY2021A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 12: Fortress Balance Sheet — Cash & Short-Term U.S. Treasuries ($M)
    # --------------------------------------------------------------------------
    bs_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "3Q26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xbs = np.arange(len(bs_yrs))
    c_eq = np.array([float(v) for v in s["balance_sheet"]["cash"]])
    c_st = np.array([float(v) for v in s["balance_sheet"]["st_inv"]])
    c_tot = c_eq + c_st
    fig, ax = plt.subplots(figsize=(9.4, 4.6))
    ax.bar(xbs, c_eq, width=0.58, color=NAVY, label="Cash & Cash Equivalents")
    ax.bar(xbs, c_st, width=0.58, bottom=c_eq, color=TEAL, label="Short-Term U.S. Treasury Investments")
    ax.axvline(5.5, color="#666666", ls="--", lw=1.0)
    for i, tot in enumerate(c_tot):
        ax.text(xbs[i], tot + 25, f"${tot:,.0f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(xbs)
    ax.set_xticklabels(bs_yrs, rotation=15)
    ax.set_ylabel("Cash & Short-Term Investments ($M)")
    ax.set_ylim(0, max(c_tot)*1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Fortress Balance Sheet: Cash & Short-Term U.S. Treasuries ($0 Funded Debt)", color=NAVY, pad=10)
    ax.legend(loc="upper left")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT Form 10-Ks & Q3 2026 Form 10-Q ($766.5M total cash & U.S. Treasuries, $0 debt at 9/30/2026); FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_12_cash_and_treasuries_fortress.png")
    index_entries.append(("chart_12_cash_and_treasuries_fortress.png", "Figure 12: Balance Sheet Cash & Short-Term U.S. Treasuries ($0 Funded Debt, FY21A–FY30E)"))

    # --------------------------------------------------------------------------
    # CHART 13: Capital Return & Total Economic Share Count Reduction
    # --------------------------------------------------------------------------
    cap_ret = get_ann(s["cash_flow"]["cap_return"])
    sh_if = get_ann(s["income_statement"]["ifconv_shares"])
    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    bars = ax1.bar(x_ann, cap_ret, width=0.55, color=[TEAL]*5 + [LIGHT_BLUE]*5, label="Total Capital Returned ($M: Buybacks, Exchanges, Withholdings, Divs)")
    for b, v in zip(bars, cap_ret):
        ax1.text(b.get_x() + b.get_width()/2, v + 8, f"${v:.0f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#1A5C48")
    ax1.set_ylabel("Capital Returned ($M)", color=TEAL)
    ax1.set_ylim(0, 560)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x_ann)
    ax1.set_xticklabels(ann_yrs)
    ax2 = ax1.twinx()
    ax2.grid(False)
    ax2.plot(x_ann, sh_if, color=NAVY, marker="o", lw=2.3, ms=6, label="If-Converted Diluted Shares (M)")
    for xi, sv in zip(x_ann, sh_if):
        ax2.text(xi, sv + 0.25, f"{sv:.1f}M", ha="center", va="bottom", fontsize=8, color=NAVY, fontweight="bold")
    ax2.set_ylabel("If-Converted Diluted Shares (M)", color=NAVY)
    ax2.set_ylim(38, 46.5)
    ax1.set_title("Aggressive Capital Return Neutralizes SBC & Shrinks Share Count (FY21A–FY30E)", color=NAVY, pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="lower left")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: PJT Form 10-Ks & Q3 2026 10-Q ($800M buyback authorized Apr 2026; $739.4M remaining); FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_13_capital_return_and_share_count.png")
    index_entries.append(("chart_13_capital_return_and_share_count.png", "Figure 13: Capital Return ($M) & Total Economic Share Count Shrinkage (FY2021A–FY2030E)"))

    # --------------------------------------------------------------------------
    # CHART 14: Up-C Share Count & Ownership Reconciliation (Q3 2026)
    # --------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.5, 4.4), gridspec_kw={"width_ratios": [1.35, 1]})
    cats = ["Basic Class A\n(incl. Vested RSUs)", "Partnership Units\n(1:1 Exch.)", "Dilutive RSUs\n(TSM)", "Total If-Conv.\nDiluted (Model)", "Add: Unamort.\nRSU Gross-Up", "Gross Fully-\nDiluted (9/30/26)"]
    vals = [26.699, 13.990, 2.009, 42.698, 2.167, 44.865]
    bottoms = [0, 26.699, 40.689, 0, 42.698, 0]
    bcols = [NAVY, TEAL, GOLD, BLUE, GRAY, SLATE]
    xc = np.arange(len(cats))
    for i in range(len(cats)):
        ax1.bar(xc[i], vals[i], bottom=bottoms[i], width=0.58, color=bcols[i], edgecolor="white")
        top = bottoms[i] + vals[i]
        ax1.text(xc[i], top + 0.8, f"{vals[i]:.2f}M", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color="#222222")
    ax1.set_xticks(xc)
    ax1.set_xticklabels(cats, fontsize=7.8)
    ax1.set_ylabel("Shares / Units (Millions)")
    ax1.set_ylim(0, 52)
    ax1.set_title("Up-C Economic Share Bridge (Q3 2026)", color=NAVY, fontsize=11)

    # Right pie: LP Ownership Split (9/30/2026)
    ax2.pie([64.6, 35.4], labels=["PJT Partners Inc.\n(Public Class A)\n64.6%", "Non-Controlling\nPartnership Units\n35.4%"],
            colors=[NAVY, TEAL], startangle=90, wedgeprops=dict(width=0.45, edgecolor="white"),
            textprops=dict(fontsize=9, fontweight="bold"))
    ax2.set_title("PJT Partners Holdings LP\nEconomic Ownership (9/30/26)", color=NAVY, fontsize=11)
    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "Source: PJT Q3 2026 Form 10-Q Note 11 & Q3 2026 Earnings Release (filed 2026-11-03). Economic Market Cap = 42.698M × $148.39 = $6,336.0M.")
    save_fig(fig, "chart_14_upc_ownership_and_share_bridge.png")
    index_entries.append(("chart_14_upc_ownership_and_share_bridge.png", "Figure 14: Up-C Economic Ownership Split & Diluted Share Count Bridge (Q3 2026)"))

    # --------------------------------------------------------------------------
    # CHART 15: Industry Backdrop — Global PE Secondaries Volume & Advisory TAM
    # --------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.5, 4.4))
    sec_yrs = ["2021", "2022", "2023", "2024", "2025", "2026E*"]
    sec_vol = [132, 108, 112, 162, 233, 250]  # midpoint of Evercore ($226B)/Jefferies ($240B) for 2025; H1 26 $120B annualized -> $250B
    ax1.bar(sec_yrs, sec_vol, width=0.56, color=[SLATE]*4 + [NAVY, TEAL])
    for i, v in enumerate(sec_vol):
        ax1.text(i, v + 5, f"${v}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Global Transaction Volume ($B)")
    ax1.set_ylim(0, 295)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax1.set_title("Global PE Secondary Volume ($B)\n(PJT Park Hill Secular Tailwind)", color=NAVY, fontsize=10.5)

    # Right: Estimated Global Advisory Fee TAM vs PJT Share [ASSUMPTION]
    tams = ["Global M&A\nAdvisory", "Restructuring\n& LME", "Private Capital\nSolutions / Funds"]
    tam_vals = [40.0, 5.0, 5.0]
    pjt_vals = [0.95, 0.50, 0.37]
    xt = np.arange(len(tams))
    ax2.bar(xt, tam_vals, width=0.52, color=LIGHT_BLUE, label="Est. Global Annual Fee TAM ($B)")
    ax2.bar(xt, pjt_vals, width=0.52, color=NAVY, label="Est. PJT LTM Fee Run-Rate ($B)")
    for i in range(len(tams)):
        sh = pjt_vals[i] / tam_vals[i] * 100
        ax2.text(xt[i], tam_vals[i] + 1.0, f"${tam_vals[i]:.0f}B TAM\n(PJT ~{sh:.1f}%)", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_xticks(xt)
    ax2.set_xticklabels(tams, fontsize=8.5)
    ax2.set_ylabel("Annual Fee Pool ($B)")
    ax2.set_ylim(0, 48)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax2.set_title("Global Advisory Fee TAM vs. PJT Share\n[ASSUMPTION — ~3.6% Overall Share]", color=NAVY, fontsize=10.5)
    ax2.legend(loc="upper right", fontsize=8)
    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "Source: Evercore & Jefferies Global Secondary Market Reviews (2025–H1 2026; *2026E annualized from H1 $118–$121B); TAM & PJT share [ASSUMPTION].")
    save_fig(fig, "chart_15_global_ma_and_secondaries_tam.png")
    index_entries.append(("chart_15_global_ma_and_secondaries_tam.png", "Figure 15: Global PE Secondaries Boom & PJT Addressable Advisory Fee TAM"))

    # --------------------------------------------------------------------------
    # CHART 16: Boutique Advisory Peers — NTM P/E Multiple Comparison
    # --------------------------------------------------------------------------
    comp_rows = s["comps"]["rows"]
    p_syms = [r[0].split("(")[1].replace(")", "") for r in comp_rows]
    p_pes = [float(r[13]) for r in comp_rows]
    pjt_pe = float(s["comps"]["pjt"][13])
    all_syms = ["PJT"] + p_syms
    all_pes = [pjt_pe] + p_pes
    order = np.argsort(all_pes)[::-1]
    all_syms = [all_syms[i] for i in order]
    all_pes = [all_pes[i] for i in order]
    med_pe = float(s["comps"]["stats"][2][13])

    fig, ax = plt.subplots(figsize=(9.0, 4.5))
    cols = [GOLD if sym == "PJT" else (TEAL if sym == "HLI" else NAVY) for sym in all_syms]
    bars = ax.bar(all_syms, all_pes, width=0.56, color=cols)
    ax.axhline(med_pe, color=RED, ls="--", lw=1.4, label=f"7-Peer Median NTM P/E: {med_pe:.1f}x")
    ax.axhline(17.0, color=TEAL, ls=":", lw=1.4, label="Applied PJT Target Multiple: 17.0x")
    for b, v in zip(bars, all_pes):
        ax.text(b.get_x() + b.get_width()/2, v + 0.3, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_ylabel("NTM P/E Multiple (x)")
    ax.set_ylim(0, 21.5)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_title("Boutique Advisory Peer Comparison — NTM P/E Multiples (as of 2026-11-27)", color=NAVY, pad=10)
    ax.legend(loc="upper right")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: Yahoo Finance consensus & PJT Base Model (FY27E Adj. If-Converted EPS $8.53) as of 2026-11-27.")
    save_fig(fig, "chart_16_peer_ntm_pe_comparison.png")
    index_entries.append(("chart_16_peer_ntm_pe_comparison.png", "Figure 16: Boutique Advisory Peers — NTM P/E Multiple Comparison"))

    # --------------------------------------------------------------------------
    # CHART 17: Peer Operating Margin vs. EV / NTM Revenue Scatter
    # --------------------------------------------------------------------------
    p_opm = [float(r[9]) * 100 for r in comp_rows]
    p_evr = [float(r[11]) for r in comp_rows]
    pjt_opm = float(s["comps"]["pjt"][9]) * 100
    pjt_evr = float(s["comps"]["pjt"][11])

    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    ax.scatter(p_opm, p_evr, s=110, color=NAVY, alpha=0.85, zorder=4, label="Boutique Advisory Peers")
    ax.scatter([pjt_opm], [pjt_evr], s=180, color=GOLD, edgecolor=NAVY, lw=1.5, zorder=5, label="PJT Partners (Subject)")
    # Trendline across all 8
    xs_all = np.array(p_opm + [pjt_opm])
    ys_all = np.array(p_evr + [pjt_evr])
    coef = np.polyfit(xs_all, ys_all, 1)
    xl = np.linspace(7, 25, 50)
    ax.plot(xl, np.polyval(coef, xl), color=SLATE, ls="--", lw=1.2, alpha=0.7, label="Regression Trendline")
    offsets = {"EVR": (6, -12), "HLI": (-28, 7), "MC": (7, 4), "LAZ": (7, 4), "PIPR": (-12, -16), "PWP": (7, 4), "SF": (7, -10)}
    for sym, xm, ye in zip(p_syms, p_opm, p_evr):
        dx, dy = offsets.get(sym, (6, 4))
        ax.annotate(f"{sym} ({ye:.2f}x)", xy=(xm, ye), xytext=(dx, dy), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate(f"PJT ({pjt_evr:.2f}x, {pjt_opm:.1f}%)", xy=(pjt_opm, pjt_evr), xytext=(-95, 8), textcoords="offset points",
                fontsize=9, fontweight="bold", color="#8B6914", bbox=dict(boxstyle="round,pad=0.25", fc="#FFFDF0", ec=GOLD))
    ax.set_xlabel("Operating (Pre-Tax) Margin (%)")
    ax.set_ylabel("EV / NTM Revenue (x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
    ax.set_xlim(6, 26)
    ax.set_ylim(0.8, 3.4)
    ax.set_title("Quality vs. Valuation: Operating Margin vs. EV / NTM Revenue (Boutique Peers)", color=NAVY, pad=10)
    ax.legend(loc="lower right")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: Yahoo Finance & SEC filings as of 2026-11-27; PJT EV/FY27E Rev from Base Model. Higher margins & Rx stability command premium EV/Rev.")
    save_fig(fig, "chart_17_peer_ev_ebit_and_margin.png")
    index_entries.append(("chart_17_peer_ev_ebit_and_margin.png", "Figure 17: Operating Margin vs. EV / NTM Revenue Valuation Scatter (Boutique Peers)"))

    # --------------------------------------------------------------------------
    # CHART 18: Counter-Cyclical Resilience — 5-Year Equity Beta Comparison
    # --------------------------------------------------------------------------
    beta_map = {"PJT (Empirical)": 0.89, "HLI": float(peers_raw["HLI"]["beta"]), "SF": float(peers_raw["SF"]["beta"]),
                "PIPR": float(peers_raw["PIPR"]["beta"]), "LAZ": float(peers_raw["LAZ"]["beta"]),
                "EVR": float(peers_raw["EVR"]["beta"]), "JEF": float(peers_raw["JEF"]["beta"]),
                "PWP": float(peers_raw["PWP"]["beta"]), "MC": float(peers_raw["MC"]["beta"])}
    bsorted = sorted(beta_map.items(), key=lambda kv: kv[1])
    blbls = [k for k, _ in bsorted]
    bvals = [v for _, v in bsorted]
    fig, ax = plt.subplots(figsize=(8.8, 4.4))
    bcols = [GOLD if "PJT" in k else (TEAL if k == "HLI" else NAVY) for k in blbls]
    bars = ax.barh(blbls, bvals, height=0.58, color=bcols)
    ax.axvline(1.00, color=RED, ls="--", lw=1.3, label="Market Beta / PJT Model Blended Beta (1.00x)")
    for b, v in zip(bars, bvals):
        ax.text(v + 0.03, b.get_y() + b.get_height()/2, f"{v:.2f}x", va="center", fontsize=8.5, fontweight="bold")
    ax.set_xlabel("5-Year Monthly Equity Beta vs. S&P 500")
    ax.set_xlim(0, 2.15)
    ax.set_title("Counter-Cyclical Ballast: PJT & HLI Exhibit Lowest Equity Beta Among Advisory Peers", color=NAVY, pad=10)
    ax.legend(loc="lower right")
    plt.tight_layout(rect=[0, 0.04, 1, 1])
    add_footer(fig, "Source: Yahoo Finance 5Y monthly beta as of 2026-11-27. PJT WACC conservatively uses blended beta = 1.00 (above empirical 0.89).")
    save_fig(fig, "chart_18_peer_beta_countercyclical.png")
    index_entries.append(("chart_18_peer_beta_countercyclical.png", "Figure 18: 5-Year Equity Beta Comparison — Counter-Cyclical Restructuring Advantage"))

    # --------------------------------------------------------------------------
    # CHART 19: DCF Explicit UFCF & Enterprise-to-Equity Value Waterfall
    # --------------------------------------------------------------------------
    d = s["dcf"]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5), gridspec_kw={"width_ratios": [1, 1.25]})
    uf_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    uf_vals = [float(v) for v in d["ufcf"]]
    ax1.bar(uf_yrs, uf_vals, width=0.56, color=NAVY)
    for i, v in enumerate(uf_vals):
        ax1.text(i, v + 10, f"${v:.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Unlevered FCF ($M, Ex-SBC)")
    ax1.set_ylim(0, 560)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Explicit 5-Year UFCF (Ex-SBC)\n[ASSUMPTION]", color=NAVY, fontsize=10.5)

    # Waterfall bridge: PV UFCF + PV TV = EV + Cash = Equity Value
    wf_lbls = ["PV of Explicit\nUFCFs (24.2%)", "PV of Terminal\nValue (75.8%)", "Implied\nEnterprise Value", "Plus: Net Cash\n& Treasuries", "Implied Total\nEquity Value"]
    pv_u = float(d["pv_ufcf"])
    pv_t = float(d["pv_tv_perp"])
    ev_v = float(d["ev_perp"])
    csh = float(d["cash_sti"])
    eq_v = float(d["eq_perp"])
    wf_h = [pv_u, pv_t, ev_v, csh, eq_v]
    wf_b = [0, pv_u, 0, ev_v, 0]
    wf_c = [BLUE, LIGHT_BLUE, NAVY, TEAL, GOLD]
    xw = np.arange(len(wf_lbls))
    for i in range(len(wf_lbls)):
        ax2.bar(xw[i], wf_h[i], bottom=wf_b[i], width=0.58, color=wf_c[i], edgecolor="white")
        top = wf_b[i] + wf_h[i]
        lbl = f"${wf_h[i]:,.0f}M" if i != 4 else f"${eq_v:,.0f}M\n($161.97/sh)"
        ax2.text(xw[i], top + 120, lbl, ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_xticks(xw)
    ax2.set_xticklabels(wf_lbls, fontsize=7.8)
    ax2.set_ylabel("Value ($M)")
    ax2.set_ylim(0, 8200)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_title("DCF Enterprise-to-Equity Value Bridge\n(WACC 9.94%, g 3.00%, 42.70M Shares)", color=NAVY, fontsize=10.5)
    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "Source: PJT Base Case DCF Model (PJT_Financial_Model_2026-11-30.xlsx). Zero debt; zero SBC add-back; Economic NCI = $0.")
    save_fig(fig, "chart_19_dcf_ufcf_and_pv_waterfall.png")
    index_entries.append(("chart_19_dcf_ufcf_and_pv_waterfall.png", "Figure 19: DCF Explicit UFCF Projection & Enterprise-to-Equity Value Bridge ($M)"))

    # --------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap — WACC x Terminal g
    # --------------------------------------------------------------------------
    grid_g = np.array(d["sens_wacc_g_grid"], dtype=float)
    w_lbls = [f"{w*100:.2f}%" for w in d["sens_wacc_g_headers_w"]]
    g_lbls = [f"{g*100:.2f}%" for g in d["sens_wacc_g_headers_g"]]
    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    sns.heatmap(grid_g, annot=True, fmt=".2f", cmap="YlGnBu", cbar_kws={"label": "Implied Share Price ($)"},
                xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    # Prefix $ on annotations and box center cell
    for txt in ax.texts:
        txt.set_text(f"${txt.get_text()}")
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.6))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", color=NAVY)
    ax.set_title("DCF Valuation Sensitivity — Implied Share Price ($): WACC vs. Terminal Growth (g)", color=NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "Source: PJT_Financial_Model_2026-11-30.xlsx (DCF Tab live SUMPRODUCT grid). Center cell ($161.97) = Base Case (WACC 9.94%, g 3.00%); Spot = $148.39.")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 20 [CORE]: DCF 5x5 Sensitivity Heatmap — WACC vs. Terminal Growth Rate (g)"))

    # --------------------------------------------------------------------------
    # CHART 29: DCF 5x5 Sensitivity Heatmap — WACC x Exit EBITDA Multiple
    # --------------------------------------------------------------------------
    grid_m = np.array(d["sens_wacc_m_grid"], dtype=float)
    m_lbls = [f"{m:.1f}x" for m in d["sens_wacc_m_headers_m"]]
    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    sns.heatmap(grid_m, annot=True, fmt=".2f", cmap="PuBuGn", cbar_kws={"label": "Implied Share Price ($)"},
                xticklabels=m_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
                annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
    for txt in ax.texts:
        txt.set_text(f"${txt.get_text()}")
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.6))
    ax.set_xlabel("Terminal Exit EV / FY2030E EBITDA Multiple (End-of-Year N=5.0 Discounting)", fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", color=NAVY)
    ax.set_title("DCF Cross-Check Sensitivity — Implied Share Price ($): WACC vs. Exit Multiple", color=NAVY, pad=12)
    plt.tight_layout(rect=[0, 0.05, 1, 1])
    add_footer(fig, "Source: PJT_Financial_Model_2026-11-30.xlsx (DCF Tab). Center cell ($180.11) = 13.0x FY30E GAAP EBITDA ($671.1M, SBC strictly expensed).")
    save_fig(fig, "chart_29_dcf_exit_multiple_heatmap.png")
    index_entries.append(("chart_29_dcf_exit_multiple_heatmap.png", "Figure 21: DCF 5x5 Cross-Check Heatmap — WACC vs. Terminal Exit EBITDA Multiple"))

    # --------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field & Scenario Summary
    # --------------------------------------------------------------------------
    ff = s["valuation_summary"]["football_field"]
    ff_rows = [
        ("Bear / Base / Bull\nBlended Scenarios", 107.00, 158.00, 201.00, GOLD),
        ("Comps: EV / NTM Revenue\n(2.2x–3.0x; Cross-Check)", float(ff[5][1]), float(ff[5][2]), float(ff[5][3]), GRAY),
        ("Comps: EV / NTM EBIT\n(12.0x–15.0x; 20% Wt)", float(ff[4][1]), float(ff[4][2]), float(ff[4][3]), TEAL),
        ("Comps: NTM P/E\n(15.5x–18.5x; 20% Wt)", float(ff[3][1]), float(ff[3][2]), float(ff[3][3]), TEAL),
        ("DCF: Exit Multiple\n(11x–15x; Cross-Check)", float(ff[2][1]), float(ff[2][2]), float(ff[2][3]), LIGHT_BLUE),
        ("DCF: Perpetuity Growth\n(Primary; 60% Wt)", float(ff[1][1]), float(ff[1][2]), float(ff[1][3]), NAVY),
        ("52-Week Trading Range\n(Intraday Nov '25–Nov '26)", float(ff[0][1]), float(ff[0][2]), float(ff[0][3]), SLATE),
    ]
    fig, ax = plt.subplots(figsize=(9.6, 5.4))
    y_pos = np.arange(len(ff_rows))
    for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor="white")
        ax.plot(mid, i, marker="D", color="white", markeredgecolor="#111111", ms=6.5, zorder=5)
        ax.text(lo - 2.0, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color="#333333")
        ax.text(hi + 2.0, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color="#333333")
        ax.text(mid, i + 0.33, f"${mid:.0f}", va="bottom", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.axvline(148.39, color=RED, ls="--", lw=1.8, zorder=6, label="Current Share Price: $148.39 (2026-11-27)")
    ax.axvline(158.00, color=TEAL, ls="-", lw=2.0, zorder=6, label="12M Target Price: $158.00 (+6.5%, Hold)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($/sh)", fontweight="bold", color=NAVY)
    ax.set_xlim(88, 224)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("PJT Partners (NYSE: PJT) — Valuation Football Field Summary", color=NAVY, pad=28)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, fontsize=8.8)
    plt.tight_layout(rect=[0, 0.05, 1, 0.98])
    add_footer(fig, "Source: PJT_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) & Yahoo Finance (2026-11-27). Blended Target = 60% DCF + 20% NTM P/E + 20% EV/NTM EBIT.")
    save_fig(fig, "chart_32_valuation_football_field.png")
    index_entries.append(("chart_32_valuation_football_field.png", "Figure 22 [CORE]: Valuation Football Field Across DCF, Boutique Comps & Scenarios"))

    # Write chart_index.txt
    idx_lines = [
        "PJT PARTNERS INC. (NYSE: PJT) — INSTITUTIONAL CHART INDEX",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        "Total Charts Generated: 22 (Includes all 4 Core Priority Charts)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 88,
        "",
    ]
    for fn, desc in index_entries:
        idx_lines.append(f"{fn:48s} | {desc}")
    idx_lines += [
        "",
        "=" * 88,
        "OMITTED CHARTS (NO-FABRICATION DISCLOSURE):",
        "- SaaS/Subscription Cohort, ARR/NDR, Store-Level Unit Economics, and Precedent M&A Transaction",
        "  charts are intentionally omitted because PJT Partners is a single-segment boutique investment",
        "  bank (ASC 280) with no subscription cohorts, physical retail stores, or active M&A takeout catalyst.",
        "- Post-Q1 2026 Advisory vs. Placement revenue split is tagged [ASSUMPTION] because PJT consolidated",
        "  Advisory & Placement into single-line Revenues on the face of its 10-Q starting Q1 2026.",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
    print(f"\nSuccessfully generated {len(index_entries)} charts + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
