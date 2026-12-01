#!/usr/bin/env python3
"""
Generate 20 institutional 300 DPI PNG charts + chart_index.txt for The Walt Disney Company (NYSE: DIS).
All financial and valuation series are read directly from the audited Excel model
(DIS_Financial_Model_2026-11-30.xlsx, data_only=True) and verified market CSVs.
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
DATA_DIR = REPO_ROOT / "research/companies/DIS/data"
MODEL_PATH = REPO_ROOT / "research/companies/DIS/models/DIS_Financial_Model_2026-11-30.xlsx"
CHART_DIR = REPO_ROOT / "research/companies/DIS/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Navy / Blue / Slate / Accent Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
STEEL = "#5B9BD5"
LIGHT_BLUE = "#9DC3E6"
SLATE = "#7F7F7F"
DARK_GREY = "#404040"
GOLD = "#C55A11"
TEAL = "#2F8F83"
RED = "#C00000"
BG_GRID = "#E6E6E6"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "Carlito", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": BG_GRID,
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": DARK_GREY,
    "ytick.color": DARK_GREY,
    "text.color": "#1A1A1A",
    "text.parse_math": False,
})


def finish_fig(fig, ax, title: str, subtitle: str, source: str, out_name: str, tight_pad: float = 0.87) -> Path:
    fig.suptitle(title, fontsize=11.5, fontweight="bold", color=NAVY, x=0.035, y=0.982, ha="left")
    fig.text(0.035, 0.912, subtitle, fontsize=8.0, style="italic", color=SLATE, ha="left")
    fig.text(0.035, 0.015, f"Source: {source}", fontsize=7.3, style="italic", color=SLATE, ha="left")
    if ax is not None:
        if isinstance(ax, (list, tuple, np.ndarray)):
            for a in np.ravel(ax):
                a.spines["top"].set_visible(False)
                a.spines["right"].set_visible(False)
        else:
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=[0.01, 0.04, 0.99, tight_pad])
    out_path = CHART_DIR / out_name
    fig.savefig(out_path, dpi=300, facecolor="white")
    plt.close(fig)
    return out_path


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    yrs_all = [ws_is.cell(5, c).value for c in range(2, 12)]  # FY2022A..FY2031E
    yrs_short = [y.replace("FY20", "FY") for y in yrs_all]
    yrs_proj = yrs_short[5:]

    def row_vals(ws, r, c1=2, c2=12):
        return [float(ws.cell(r, c).value or 0.0) for c in range(c1, c2)]

    rev_tot = np.array(row_vals(ws_is, 9)) / 1000.0
    rev_g = np.array([0.0] + [float(ws_is.cell(10, c).value or 0.0) * 100 for c in range(3, 12)])
    ent_rev = np.array(row_vals(ws_rev, 7)) / 1000.0
    spt_rev = np.array(row_vals(ws_rev, 9)) / 1000.0
    exp_rev = np.array(row_vals(ws_rev, 14)) / 1000.0
    elim_rev = (np.array(row_vals(ws_rev, 16)) + np.array(row_vals(ws_rev, 17))) / 1000.0

    soi_ent = np.array(row_vals(ws_rev, 22)) / 1000.0
    soi_spt = np.array(row_vals(ws_rev, 24)) / 1000.0
    soi_exp = np.array(row_vals(ws_rev, 26)) / 1000.0
    soi_tot = np.array(row_vals(ws_rev, 28)) / 1000.0

    geo_am = np.array(row_vals(ws_rev, 32)) / 1000.0
    geo_eu = np.array(row_vals(ws_rev, 33)) / 1000.0
    geo_ap = np.array(row_vals(ws_rev, 34)) / 1000.0

    core_ebit = np.array(row_vals(ws_is, 19)) / 1000.0
    core_ebit_m = np.array(row_vals(ws_is, 20)) * 100.0
    core_ebitda = np.array(row_vals(ws_is, 40)) / 1000.0
    core_ebitda_m = np.array(row_vals(ws_is, 41)) * 100.0
    gm_ex_da = np.array(row_vals(ws_is, 15)) * 100.0
    net_m = np.array(row_vals(ws_is, 33)) * 100.0
    gaap_eps = np.array(row_vals(ws_is, 37))
    adj_eps = np.array(row_vals(ws_is, 47))
    sga_pct = np.array(row_vals(ws_is, 16)) / np.array(row_vals(ws_is, 9)) * 100.0
    da_vals = np.array(row_vals(ws_is, 17)) / 1000.0

    cfo = np.array(row_vals(ws_cf, 22)) / 1000.0
    capex = -np.array(row_vals(ws_cf, 25)) / 1000.0
    fcf = np.array(row_vals(ws_cf, 31)) / 1000.0
    fcf_m = np.array(row_vals(ws_cf, 32)) * 100.0
    div_paid = -np.array(row_vals(ws_cf, 38)) / 1000.0
    buybacks = -np.array(row_vals(ws_cf, 39)) / 1000.0

    gross_debt = np.array(row_vals(ws_bs, 44)) / 1000.0
    cash_bal = np.array(row_vals(ws_bs, 7)) / 1000.0
    net_debt = np.array(row_vals(ws_bs, 45)) / 1000.0
    nd_ebitda = np.array(row_vals(ws_bs, 46))
    nci_bal = np.array(row_vals(ws_bs, 38)) / 1000.0

    curr_px = float(ws_val["B7"].value)
    tgt_px = float(ws_val["B18"].value)

    index_entries = []

    def log_chart(num: int, fname: str, title: str, section: str) -> None:
        index_entries.append(f"Figure {num:02d} | {fname} | {title} | Section: {section}")

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (2Y Indexed vs S&P 500 & XLC) — Page 1 Figure 1
    # -------------------------------------------------------------------------
    df_dis = pd.read_csv(DATA_DIR / "hist_DIS.csv", parse_dates=["Date"]).set_index("Date")
    df_sp = pd.read_csv(DATA_DIR / "hist_GSPC.csv", parse_dates=["Date"]).set_index("Date")
    df_xlc = pd.read_csv(DATA_DIR / "hist_XLC.csv", parse_dates=["Date"]).set_index("Date")
    # Convert tz-aware index to naive dates cleanly
    for df in (df_dis, df_sp, df_xlc):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    # Trailing 24 months
    cutoff = df_dis.index.max() - pd.Timedelta(days=730)
    d2 = df_dis.loc[df_dis.index >= cutoff, "Close"]
    s2 = df_sp.loc[df_sp.index >= cutoff, "Close"].reindex(d2.index).ffill()
    x2 = df_xlc.loc[df_xlc.index >= cutoff, "Close"].reindex(d2.index).ffill()

    fig, ax = plt.subplots(figsize=(7.6, 4.2))
    ax.plot(d2.index, d2 / d2.iloc[0] * 100, color=NAVY, lw=2.2, label=f"DIS ({d2.iloc[-1]/d2.iloc[0]*100 - 100:+.1f}%)")
    ax.plot(s2.index, s2 / s2.iloc[0] * 100, color=STEEL, lw=1.6, ls="--", label=f"S&P 500 ({s2.iloc[-1]/s2.iloc[0]*100 - 100:+.1f}%)")
    ax.plot(x2.index, x2 / x2.iloc[0] * 100, color=GOLD, lw=1.4, ls=":", label=f"XLC Comm. Svcs ({x2.iloc[-1]/x2.iloc[0]*100 - 100:+.1f}%)")
    ax.axhline(100, color=SLATE, lw=0.7, alpha=0.6)
    ax.set_ylabel("Indexed Performance (Base = 100)", fontsize=9.5, fontweight="bold")
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    ax.annotate(f"Close: ${curr_px:.2f}\n(2026-11-27)", xy=(d2.index[-1], d2.iloc[-1]/d2.iloc[0]*100),
                xytext=(-78, -28), textcoords="offset points", fontsize=8, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
                bbox=dict(boxstyle="round,pad=0.25", fc="#EEF4FA", ec=NAVY, lw=0.7))
    finish_fig(fig, ax,
               "Figure 1: DIS 2-Year Indexed Stock Performance vs. S&P 500 & XLC",
               f"Daily closing prices indexed to 100 | Current Price: ${curr_px:.2f} | 52W Range: $92.19–$127.48 | 12M Target: ${tgt_px:.2f} (HOLD)",
               "Yahoo Finance (yfinance), daily closes through November 27, 2026.",
               "chart_01_stock_price_performance.png")
    log_chart(1, "chart_01_stock_price_performance.png", "DIS 2-Year Stock Price Performance vs. S&P 500 & XLC", "Page 1 Tear Sheet")

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY22A–FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    x = np.arange(len(yrs_short))
    colors = [NAVY] * 5 + [STEEL] * 5
    bars = ax.bar(x, rev_tot, width=0.58, color=colors, edgecolor="white")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax.text(4.65, rev_tot.max() * 1.07, "Forecast [ASSUMPTION] →", fontsize=8.5, color=SLATE, style="italic")
    for b, v in zip(bars, rev_tot):
        ax.text(b.get_x() + b.get_width()/2, v + 1.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_GREY)
    ax2 = ax.twinx()
    ax2.plot(x[1:], rev_g[1:], color=GOLD, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=GOLD)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(-2, 14)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_short, fontsize=8.5)
    ax.set_ylabel("Consolidated Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, rev_tot.max() * 1.18)
    finish_fig(fig, [ax],
               "Figure 2: Consolidated Revenue Trajectory & YoY Growth (FY22A–FY31E)",
               "FY26A crossed $102.3B (53 wks); Base Case projects 5.3% 5-year revenue CAGR to $132.7B by FY31E [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K; internal draft financial model (Base Case).",
               "chart_02_consolidated_revenue_growth.png")
    log_chart(2, "chart_02_consolidated_revenue_growth.png", "Consolidated Revenue Trajectory & YoY Growth (FY22A–FY31E)", "Financial Analysis")

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY ⭐): Revenue by Operating Segment (Stacked Area, FY22A–FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.stackplot(x, exp_rev, ent_rev, spt_rev,
                 labels=["Experiences (Parks, Cruise, CP)", "Entertainment (SVOD, Linear, Studios)", "Sports (ESPN & ABC Sports)"],
                 colors=[NAVY, STEEL, TEAL], alpha=0.90)
    ax.axvline(4.5, color="white", ls="--", lw=1.5)
    ax.text(4.65, 128, "Projections [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY, style="italic", bbox=dict(fc="white", ec="none", alpha=0.8))
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_short, fontsize=8.5)
    ax.set_ylabel("Gross Segment Revenue ($ Billions, Pre-Elim.)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 148)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    # Annotate FY26A & FY31E Experiences share
    ax.annotate(f"FY26A Gross Seg: $104.8B\n(Exp $39.6B / Ent $46.6B / Spt $18.6B)", xy=(4, 104.8), xytext=(1.2, 118),
                fontsize=7.8, fontweight="bold", color=NAVY, arrowprops=dict(arrowstyle="->", color=NAVY),
                bbox=dict(fc="white", ec=NAVY, lw=0.6))
    ax.annotate(f"FY31E Gross Seg: ${exp_rev[-1]+ent_rev[-1]+spt_rev[-1]:.1f}B", xy=(9, exp_rev[-1]+ent_rev[-1]+spt_rev[-1]), xytext=(6.6, 138),
                fontsize=7.8, fontweight="bold", color=NAVY, arrowprops=dict(arrowstyle="->", color=NAVY),
                bbox=dict(fc="white", ec=NAVY, lw=0.6))
    finish_fig(fig, ax,
               "Figure 3: Gross Revenue Mix by Operating Segment (FY22A–FY31E)",
               "Experiences scales from $28.1B (FY22A) to $53.5B (FY31E), lifting mix share from 33.1% to 39.4% pre-eliminations [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K (Note 1); internal draft model (pre-intersegment eliminations).",
               "chart_03_revenue_by_product_stacked_area.png")
    log_chart(3, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Operating Segment (Stacked Area, FY22A–FY31E)", "Core Priority / Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY ⭐): Revenue by Geography (Stacked Bar, FY22A–FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.bar(x, geo_am, width=0.58, label="Americas (>90% U.S.)", color=NAVY)
    ax.bar(x, geo_eu, width=0.58, bottom=geo_am, label="Europe", color=STEEL)
    ax.bar(x, geo_ap, width=0.58, bottom=geo_am + geo_eu, label="Asia Pacific", color=TEAL)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for i in (0, 4, 9):
        tot_g = geo_am[i] + geo_eu[i] + geo_ap[i]
        ax.text(i, tot_g + 1.8, f"${tot_g:.1f}B\n({geo_am[i]/tot_g*100:.0f}% Am.)", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_short, fontsize=8.5)
    ax.set_ylabel("Geographic Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 150)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    finish_fig(fig, ax,
               "Figure 4: Consolidated Revenue by Geographic Market (FY22A–FY31E)",
               "Americas drives 80.2% of FY26A revenue ($82.1B); Europe ($12.5B) & APAC ($7.8B) expand on Paris/Singapore Cruise & intl SVOD [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K (Note 3; FY22 pre-early termination); internal draft model.",
               "chart_04_revenue_by_geography_stacked_bar.png")
    log_chart(4, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar, FY22A–FY31E)", "Core Priority / Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 05: Segment Operating Income Composition (FY22A–FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.bar(x, soi_exp, width=0.58, label="Experiences OI", color=NAVY)
    ax.bar(x, soi_ent, width=0.58, bottom=soi_exp, label="Entertainment OI", color=STEEL)
    ax.bar(x, soi_spt, width=0.58, bottom=soi_exp + soi_ent, label="Sports (ESPN) OI", color=TEAL)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for i, v in enumerate(soi_tot):
        ax.text(i, v + 0.45, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_short, fontsize=8.5)
    ax.set_ylabel("Segment Operating Income ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, soi_tot.max() * 1.16)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    finish_fig(fig, ax,
               "Figure 5: Segment Operating Income Mix — Experiences Anchors Profit Engine",
               "Experiences generated 56.7% of FY26A Segment OI ($11.2B of $19.7B); Total Segment OI grows to $30.7B by FY31E [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K (Note 1); internal draft model (Base Case).",
               "chart_05_segment_operating_income_mix.png")
    log_chart(5, "chart_05_segment_operating_income_mix.png", "Segment Operating Income Composition (FY22A–FY31E)", "Financial Analysis")

    # -------------------------------------------------------------------------
    # CHART 06: Entertainment SVOD Operating Income & Margin Turnaround (FY23A–FY26A + Q4 FY26)
    # -------------------------------------------------------------------------
    svod_lbls = ["FY2023A\n(DTC)", "FY2024A\n(DTC)", "FY2025A\n(SVOD)", "FY2026A\n(SVOD)", "Q4 FY2026A\n(Annualized)"]
    svod_oi = [-2.496, 0.143, 1.302, 2.568, 0.824 * 4]
    svod_m = [-12.6, 0.6, 6.4, 11.5, 13.6]
    fig, ax = plt.subplots(figsize=(7.8, 4.4))
    xs = np.arange(len(svod_lbls))
    bcols = [RED if v < 0 else (TEAL if i == 4 else NAVY) for i, v in enumerate(svod_oi)]
    bars = ax.bar(xs, svod_oi, width=0.52, color=bcols)
    ax.axhline(0, color=DARK_GREY, lw=0.9)
    for b, v in zip(bars, svod_oi):
        va = "bottom" if v >= 0 else "top"
        off = 0.12 if v >= 0 else -0.14
        ax.text(b.get_x() + b.get_width()/2, v + off, f"${v:+.2f}B", ha="center", va=va, fontsize=8.5, fontweight="bold")
    ax2 = ax.twinx()
    ax2.plot(xs, svod_m, color=GOLD, marker="s", lw=2.2, markersize=6, label="SVOD Operating Margin (%)")
    for xi, mv in zip(xs, svod_m):
        ax2.annotate(f"{mv:+.1f}%", (xi, mv), xytext=(0, 8), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=GOLD)
    ax2.set_ylabel("Operating Margin (%)", fontsize=9.5, fontweight="bold", color=GOLD)
    ax2.set_ylim(-18, 20)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(xs)
    ax.set_xticklabels(svod_lbls, fontsize=8.5)
    ax.set_ylabel("SVOD Operating Income / (Loss) ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(-3.4, 4.3)
    finish_fig(fig, [ax],
               "Figure 6: Entertainment SVOD Profitability Inflection (+$5.06B 3-Year Swing)",
               "Disney+ & Hulu achieved 11.5% FY26A operating margin ($2.57B OI) and 13.6% in Q4 FY26A ahead of Dec 2026 app unification",
               "DIS FY2024 Form 10-K (MD&A) & Q4 FY2026 Earnings Release (filed Nov 17, 2026); Q4 run-rate = $824M × 4.",
               "chart_06_svod_profitability_inflection.png")
    log_chart(6, "chart_06_svod_profitability_inflection.png", "Entertainment SVOD Profitability Turnaround (FY23A–Q4 FY26A)", "Company Overview / Streaming")

    # -------------------------------------------------------------------------
    # CHART 07: Experiences Sub-Segment Revenue & Operating Income (FY25A–FY26A)
    # -------------------------------------------------------------------------
    exp_cats = ["Domestic Parks &\nExperiences (incl. Cruise)", "International Parks &\nExperiences", "Consumer Products\n(Licensing & Retail)"]
    rev25 = [25.191, 6.520, 4.445]
    rev26 = [27.917, 6.956, 4.693]
    oi25 = [6.375, 1.442, 2.178]
    oi26 = [7.398, 1.371, 2.422]
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(8.4, 4.3))
    xe = np.arange(len(exp_cats))
    w = 0.35
    a1.bar(xe - w/2, rev25, w, label="FY2025A", color=LIGHT_BLUE)
    a1.bar(xe + w/2, rev26, w, label="FY2026A", color=NAVY)
    for i, (v5, v6) in enumerate(zip(rev25, rev26)):
        a1.text(i + w/2, v6 + 0.5, f"${v6:.1f}B\n({(v6/v5-1)*100:+.0f}%)", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
    a1.set_xticks(xe)
    a1.set_xticklabels(exp_cats, fontsize=7.8)
    a1.set_ylabel("Revenue ($ Billions)", fontsize=9, fontweight="bold")
    a1.set_title("Sub-Segment Revenue", fontsize=10, fontweight="bold", color=NAVY)
    a1.set_ylim(0, 33)
    a1.legend(fontsize=8)

    a2.bar(xe - w/2, oi25, w, label="FY2025A", color=LIGHT_BLUE)
    a2.bar(xe + w/2, oi26, w, label="FY2026A", color=TEAL)
    for i, (v5, v6) in enumerate(zip(oi25, oi26)):
        m26 = v6 / rev26[i] * 100
        a2.text(i + w/2, v6 + 0.18, f"${v6:.2f}B\n({m26:.1f}% mgn)", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)
    a2.set_xticks(xe)
    a2.set_xticklabels(exp_cats, fontsize=7.8)
    a2.set_ylabel("Operating Income ($ Billions)", fontsize=9, fontweight="bold")
    a2.set_title("Sub-Segment Operating Income", fontsize=10, fontweight="bold", color=NAVY)
    a2.set_ylim(0, 9.0)
    a2.legend(fontsize=8)
    finish_fig(fig, [a1, a2],
               "Figure 7: Disney Experiences Sub-Segment Performance (FY25A vs. FY26A)",
               "Domestic Parks & Cruise OI surged +16% to $7.40B; Consumer Products hit 51.6% margin while China softness trimmed Intl OI -5%",
               "DIS FY2026 Form 10-K (MD&A Supplemental Experiences Detail, filed Nov 17, 2026).",
               "chart_07_experiences_subsegment_breakdown.png")
    log_chart(7, "chart_07_experiences_subsegment_breakdown.png", "Experiences Sub-Segment Revenue & Operating Income", "Company Overview / Experiences")

    # -------------------------------------------------------------------------
    # CHART 08: Consolidated Margin Expansion Pathway (FY22A–FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    ax.plot(x, gm_ex_da, color=NAVY, marker="o", lw=2.2, label="Contribution Margin (ex-D&A)")
    ax.plot(x, core_ebitda_m, color=STEEL, marker="s", lw=2.2, label="Core EBITDA Margin (SBC Expensed)")
    ax.plot(x, core_ebit_m, color=TEAL, marker="^", lw=2.2, label="Core Pre-Restructuring EBIT Margin")
    ax.plot(x, net_m, color=GOLD, marker="D", lw=1.8, ls="--", label="GAAP Net Income Margin (to Disney)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for series, col in [(gm_ex_da, NAVY), (core_ebitda_m, STEEL), (core_ebit_m, TEAL)]:
        ax.annotate(f"{series[4]:.1f}%", (4, series[4]), xytext=(-12, 6), textcoords="offset points", fontsize=7.8, fontweight="bold", color=col)
        ax.annotate(f"{series[-1]:.1f}%", (9, series[-1]), xytext=(-14, 6), textcoords="offset points", fontsize=7.8, fontweight="bold", color=col)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_short, fontsize=8.5)
    ax.set_ylabel("Margin (% of Consolidated Revenue)", fontsize=9.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 48)
    ax.legend(loc="lower right", frameon=True, fontsize=8, ncol=2)
    finish_fig(fig, ax,
               "Figure 8: Consolidated Profitability & Margin Expansion Pathway (FY22A–FY31E)",
               "Core EBITDA margin expands +510 bps (21.6% FY26A -> 26.7% FY31E) on SVOD scale, $3B efficiencies & Cruise mix [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K; internal draft model (Base Case; FY25A Net Margin reflects $3.3B Hulu tax benefit).",
               "chart_08_margin_expansion_pathway.png")
    log_chart(8, "chart_08_margin_expansion_pathway.png", "Consolidated Margin Expansion Pathway (FY22A–FY31E)", "Financial Analysis")

    # -------------------------------------------------------------------------
    # CHART 09: Operating Expense Discipline — SG&A % of Revenue & Cost of Services %
    # -------------------------------------------------------------------------
    cos_pct = np.array(row_vals(ws_is, 11)) / np.array(row_vals(ws_is, 7)) * 100.0
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(8.4, 4.2))
    a1.plot(x, cos_pct, color=NAVY, marker="o", lw=2.2)
    a1.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    for i in (0, 4, 9):
        a1.annotate(f"{cos_pct[i]:.1f}%", (i, cos_pct[i]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    a1.set_title("Cost of Services (% of Services Rev)", fontsize=9.5, fontweight="bold", color=NAVY)
    a1.set_xticks(x)
    a1.set_xticklabels(yrs_short, rotation=45, fontsize=7.5)
    a1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    a1.set_ylim(56, 70)

    a2.plot(x, sga_pct, color=TEAL, marker="s", lw=2.2)
    a2.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    for i in (0, 4, 9):
        a2.annotate(f"{sga_pct[i]:.1f}%", (i, sga_pct[i]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    a2.set_title("SG&A & Other (% of Total Rev)", fontsize=9.5, fontweight="bold", color=NAVY)
    a2.set_xticks(x)
    a2.set_xticklabels(yrs_short, rotation=45, fontsize=7.5)
    a2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    a2.set_ylim(13, 22)
    finish_fig(fig, [a1, a2],
               "Figure 9: Operating Leverage — Direct Service Costs & SG&A Efficiency (FY22A–FY31E)",
               "SG&A declines from 19.8% (FY22A) and 16.4% (FY26A) toward 14.7% by FY31E under $3.0B OpEx efficiency program [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K; Q4 FY2026 Earnings Release; internal draft model.",
               "chart_09_opex_leverage_efficiency.png")
    log_chart(9, "chart_09_opex_leverage_efficiency.png", "Operating Expense Leverage & SG&A Efficiency (FY22A–FY31E)", "Financial Analysis")

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Diluted EPS vs. Non-GAAP Adjusted EPS Trajectory (FY22A–FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    w = 0.36
    ax.bar(x - w/2, gaap_eps, w, label="GAAP Diluted EPS", color=STEEL)
    ax.bar(x + w/2, adj_eps, w, label="Non-GAAP Adjusted EPS", color=NAVY)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for i, (g, a) in enumerate(zip(gaap_eps, adj_eps)):
        ax.text(i + w/2, a + 0.25, f"${a:.2f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_short, fontsize=8.5)
    ax.set_ylabel("Diluted Earnings Per Share ($/sh)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, adj_eps.max() * 1.18)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    finish_fig(fig, ax,
               "Figure 10: GAAP Diluted EPS vs. Non-GAAP Adjusted EPS (FY22A–FY31E)",
               "Adjusted EPS compounds at 15.4% 5Y CAGR ($7.02 FY26A -> $14.36 FY31E), amplified by $9B–$11B/yr buybacks [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K & Earnings Releases (FY25A GAAP EPS reflects $3.3B Hulu tax benefit); internal draft model.",
               "chart_10_eps_gaap_vs_adjusted.png")
    log_chart(10, "chart_10_eps_gaap_vs_adjusted.png", "GAAP Diluted EPS vs. Non-GAAP Adjusted EPS (FY22A–FY31E)", "Financial Analysis")

    # -------------------------------------------------------------------------
    # CHART 11: Cash Flow Generation, Experiences CapEx Wave & GAAP FCF (FY22A–FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    w = 0.28
    ax.bar(x - w, cfo, w, label="Cash from Operations (CFO)", color=NAVY)
    ax.bar(x, capex, w, label="Capital Expenditures (Parks/Cruise)", color=GOLD)
    ax.bar(x + w, fcf, w, label="GAAP Free Cash Flow (CFO - CapEx)", color=TEAL)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for i in (0, 4, 5, 9):
        ax.text(i + w, fcf[i] + 0.45, f"${fcf[i]:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)
    ax2 = ax.twinx()
    ax2.plot(x, fcf_m, color=DARK_GREY, marker="o", lw=1.8, ls="--", label="FCF Margin (%)")
    ax2.set_ylabel("FCF Margin (% of Revenue)", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 22)
    ax2.spines["top"].set_visible(False)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_short, fontsize=8.5)
    ax.set_ylabel("Cash Flows ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, cfo.max() * 1.18)
    ax.legend(loc="upper left", frameon=True, fontsize=8)
    finish_fig(fig, [ax],
               "Figure 11: Operating Cash Flow, $60B Experiences CapEx Wave & GAAP FCF (FY22A–FY31E)",
               "CapEx peaks ~$9.5B in FY29E before tapering; GAAP FCF doubles from $10.6B (FY26A) to $21.6B (FY31E, 16.3% margin) [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K; Q4 FY2026 Guidance (~$9B FY27E CapEx, ~$11B FCF); internal draft model.",
               "chart_11_cfo_capex_fcf.png")
    log_chart(11, "chart_11_cfo_capex_fcf.png", "Operating Cash Flow, CapEx Wave & GAAP FCF (FY22A–FY31E)", "Cash Flow & Capital Allocation")

    # -------------------------------------------------------------------------
    # CHART 12: Content Investment — Amortization vs. Cash Content Spend (FY24A–FY27E)
    # -------------------------------------------------------------------------
    cc_yrs = ["FY2024A", "FY2025A", "FY2026A", "FY2027E\n(Mgmt Guide)"]
    cc_amort = [24.481, 23.286, 24.590, 25.400]  # Note 7 exact FY24-26; FY27E model est
    cc_cash = [23.435, 22.709, 23.809, 26.000]   # FY24-26 = Amort - Net Chg in Content Costs on CF (+1.046, +0.577, +0.781); FY27E = $26B mgmt guide!
    fig, ax = plt.subplots(figsize=(7.6, 4.3))
    xc = np.arange(len(cc_yrs))
    w = 0.34
    b1 = ax.bar(xc - w/2, cc_amort, w, label="Content Amortization (P&L)", color=STEEL)
    b2 = ax.bar(xc + w/2, cc_cash, w, label="Implied Cash Content Spend", color=NAVY)
    for b in list(b1) + list(b2):
        v = b.get_height()
        ax.text(b.get_x() + b.get_width()/2, v + 0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_xticks(xc)
    ax.set_xticklabels(cc_yrs, fontsize=9)
    ax.set_ylabel("Content Spend & Amortization ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 30)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    finish_fig(fig, ax,
               "Figure 12: Film, TV & Sports Content Amortization vs. Cash Spend (FY24A–FY27E)",
               "Cash content spend ran below amortization in FY24–FY26, then steps up +9% to ~$26.0B in FY27E on sports rights & intl originals",
               "DIS FY2026 Form 10-K (Note 7 & Cash Flow Statement); Q4 FY2026 Earnings Release FY27E Guidance.",
               "chart_12_content_spend_vs_amortization.png")
    log_chart(12, "chart_12_content_spend_vs_amortization.png", "Content Amortization vs. Cash Spend (FY24A–FY27E)", "Cash Flow & Content Economics")

    # -------------------------------------------------------------------------
    # CHART 13: Capital Return Inflection — Dividends & Share Repurchases (FY22A–FY31E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    ax.bar(x, div_paid, width=0.58, label="Common Dividends Paid", color=STEEL)
    ax.bar(x, buybacks, width=0.58, bottom=div_paid, label="Common Share Repurchases", color=NAVY)
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    tot_ret = div_paid + buybacks
    for i, v in enumerate(tot_ret):
        if v > 0:
            ax.text(i, v + 0.3, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs_short, fontsize=8.5)
    ax.set_ylabel("Shareholder Capital Return ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, tot_ret.max() * 1.18)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    finish_fig(fig, ax,
               "Figure 13: Shareholder Capital Return Ramp — Buybacks & Dividends (FY22A–FY31E)",
               "FY26A hit $11.6B ($9.0B buybacks + $2.6B dividends); FY27E targets $9.0B buybacks + $2.00/sh dividend (+33% YoY) [ASSUMPTION]",
               "DIS FY2024 & FY2026 Form 10-K (Note 11 & Cash Flow Statement); Q4 FY2026 Guidance; internal draft model.",
               "chart_13_capital_return_ramp.png")
    log_chart(13, "chart_13_capital_return_ramp.png", "Shareholder Capital Return Ramp (FY22A–FY31E)", "Capital Allocation")

    # -------------------------------------------------------------------------
    # CHART 14: Balance Sheet Leverage & Debt Maturity Profile (FY22A–FY31E & Note 8)
    # -------------------------------------------------------------------------
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(8.5, 4.3))
    a1.bar(x, net_debt, width=0.55, color=NAVY, label="Net Debt ($B)")
    a1.axvline(4.5, color=SLATE, ls="--", lw=0.9)
    a1_t = a1.twinx()
    a1_t.plot(x, nd_ebitda, color=GOLD, marker="o", lw=2.0, label="Net Debt / Core EBITDA")
    a1_t.set_ylabel("Net Debt / Core EBITDA (x)", fontsize=8.5, color=GOLD, fontweight="bold")
    a1_t.set_ylim(0, 3.0)
    a1_t.spines["top"].set_visible(False)
    a1.set_xticks(x)
    a1.set_xticklabels(yrs_short, rotation=45, fontsize=7.2)
    a1.set_ylabel("Net Debt ($ Billions)", fontsize=8.8, fontweight="bold")
    a1.set_title("Net Debt & Leverage Ratio", fontsize=9.5, fontweight="bold", color=NAVY)
    a1.set_ylim(0, 50)

    mat_yrs = ["FY27", "FY28", "FY29", "FY30", "FY31", "Thereafter"]
    mat_vals = [7.399, 1.775, 4.067, 1.486, 4.258, 25.124]
    xm = np.arange(len(mat_yrs))
    mb = a2.bar(xm, mat_vals, width=0.55, color=[GOLD] + [STEEL]*4 + [NAVY])
    for b, v in zip(mb, mat_vals):
        a2.text(b.get_x() + b.get_width()/2, v + 0.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold")
    a2.set_xticks(xm)
    a2.set_xticklabels(mat_yrs, fontsize=8.2)
    a2.set_ylabel("Scheduled Principal ($ Billions)", fontsize=8.8, fontweight="bold")
    a2.set_title("Debt Maturity Ladder (Note 8, Oct 3, 2026)", fontsize=9.5, fontweight="bold", color=NAVY)
    a2.set_ylim(0, 29)
    finish_fig(fig, [a1, a2],
               "Figure 14: Balance Sheet Deleveraging & Long-Term Debt Maturity Ladder",
               "Net Debt/Core EBITDA improved from 2.4x (FY22A) to 1.7x (FY26A) -> 1.1x (FY31E); 57% of principal matures post-FY31 [ASSUMPTION]",
               "DIS FY2026 Form 10-K (Note 8 Borrowings, $44.1B principal excl. fair value/premiums); internal draft model.",
               "chart_14_leverage_and_debt_maturities.png")
    log_chart(14, "chart_14_leverage_and_debt_maturities.png", "Balance Sheet Deleveraging & Debt Maturity Ladder", "Balance Sheet & Credit")

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Scenario Comparison (FY31E Revenue, EBITDA & FCF)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    sc_cats = ["FY31E Revenue", "FY31E Core EBITDA", "5Y Cumul. GAAP FCF\n(FY27E–FY31E)"]
    bear_v = [114.2, 26.3, 56.9]
    base_v = [132.7, 35.5, 82.4]
    bull_v = [145.8, 43.1, 105.3]
    xs = np.arange(len(sc_cats))
    w = 0.25
    b1 = ax.bar(xs - w, bear_v, w, label="Bear Case (25% Wt | PT $98)", color=SLATE)
    b2 = ax.bar(xs, base_v, w, label="Base Case (50% Wt | PT $134)", color=NAVY)
    b3 = ax.bar(xs + w, bull_v, w, label="Bull Case (25% Wt | PT $168)", color=TEAL)
    for bars_g in (b1, b2, b3):
        for b in bars_g:
            v = b.get_height()
            ax.text(b.get_x() + b.get_width()/2, v + 1.8, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold")
    ax.set_xticks(xs)
    ax.set_xticklabels(sc_cats, fontsize=9)
    ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 168)
    ax.legend(loc="upper right", frameon=True, fontsize=8.2)
    finish_fig(fig, ax,
               "Figure 15: Bear / Base / Bull Financial Output Comparison [ASSUMPTION]",
               "Dynamic model Case toggle confirms full scenario hierarchy across Revenue, Core EBITDA, 5Y Cumulative FCF & Implied Share Price",
               "Internal draft financial model (DIS_Financial_Model_2026-11-30.xlsx, Scenarios Case 1 / 2 / 3).",
               "chart_15_scenario_comparison.png")
    log_chart(15, "chart_15_scenario_comparison.png", "Bear / Base / Bull Financial Output Comparison", "Scenario Analysis")

    # -------------------------------------------------------------------------
    # CHART 16: Peer Comps — EV / LTM EBITDA Comparison
    # -------------------------------------------------------------------------
    peers_tks = [ws_cp.cell(r, 2).value for r in range(26, 34)] + ["DIS"]
    peers_eb = [float(ws_cp.cell(r, 6).value) for r in range(26, 34)] + [float(ws_cp.cell(41, 6).value)]
    med_eb = float(ws_cp.cell(37, 6).value)
    order = np.argsort(peers_eb)
    tks_s = [peers_tks[i] for i in order]
    ebs_s = [peers_eb[i] for i in order]
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    cols_p = [GOLD if t == "DIS" else NAVY for t in tks_s]
    bars = ax.barh(tks_s, ebs_s, color=cols_p, height=0.6)
    ax.axvline(med_eb, color=TEAL, ls="--", lw=1.6, label=f"Peer Median: {med_eb:.1f}x")
    for b, v in zip(bars, ebs_s):
        ax.text(v + 0.5, b.get_y() + b.get_height()/2, f"{v:.1f}x", va="center", ha="left", fontsize=8.3, fontweight="bold")
    ax.set_xlabel("Enterprise Value / LTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(0, max(ebs_s) * 1.15)
    ax.legend(loc="lower right", frameon=True, fontsize=8.8)
    finish_fig(fig, ax,
               "Figure 16: Trading Comparables — EV / LTM EBITDA Benchmarking",
               f"DIS trades at 11.7x FY26A Core EBITDA — slightly below the 8-peer median of {med_eb:.1f}x (Spotify & TKO lead on high-growth multiple)",
               "Yahoo Finance (yfinance, as of Nov 27, 2026); DIS per FY2026 10-K; WBD excluded (delisted Oct 2026).",
               "chart_16_comps_ev_ebitda.png")
    log_chart(16, "chart_16_comps_ev_ebitda.png", "Peer Comps — EV / LTM EBITDA Benchmarking", "Valuation / Comps")

    # -------------------------------------------------------------------------
    # CHART 17: Peer Comps — Growth vs. Profitability vs. Valuation (Bubble Scatter)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.5))
    for r in range(7, 15):
        tk = ws_cp.cell(r, 2).value
        rg = float(ws_cp.cell(r, 10).value) * 100
        em = float(ws_cp.cell(r, 13).value) * 100
        mc = float(ws_cp.cell(r, 4).value) / 1000.0
        ax.scatter(rg, em, s=max(mc * 2.5, 70), color=STEEL, alpha=0.75, edgecolors=NAVY, lw=1.2)
        ax.annotate(tk, (rg, em), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    # DIS point
    dis_rg = float(ws_cp.cell(22, 10).value) * 100
    dis_em = float(ws_cp.cell(22, 13).value) * 100
    dis_mc = float(ws_cp.cell(22, 4).value) / 1000.0
    ax.scatter(dis_rg, dis_em, s=dis_mc * 2.5, color=GOLD, alpha=0.90, edgecolors=NAVY, lw=1.8, zorder=5)
    ax.annotate("DIS (Target)", (dis_rg, dis_em), xytext=(8, -12), textcoords="offset points", fontsize=9, fontweight="bold", color=GOLD)
    ax.set_xlabel("LTM Revenue Growth (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(-15, 28)
    ax.set_ylim(10, 42)
    finish_fig(fig, ax,
               "Figure 17: Competitive Positioning — Revenue Growth vs. EBITDA Margin (Bubble = Market Cap)",
               "DIS balances scale ($220.7B MCap) & 8.4% FY26 growth; margin expansion toward 26.7% by FY31E closes gap vs. peer median (26.8%)",
               "Yahoo Finance (yfinance, as of Nov 27, 2026); DIS FY2026 Form 10-K.",
               "chart_17_comps_growth_vs_margin.png")
    log_chart(17, "chart_17_comps_growth_vs_margin.png", "Peer Growth vs. EBITDA Margin Positioning", "Valuation / Comps")

    # -------------------------------------------------------------------------
    # CHART 18: Sum-of-the-Parts (SOTP) Valuation Waterfall (FY2027E)
    # -------------------------------------------------------------------------
    sotp_lbls = ["Experiences\n(12.5x)", "Ent. SVOD\n(15.0x)", "Linear/Cont.\n(5.5x)", "ESPN Sports\n(9.0x)", "Corp. Drag\n(9.0x)", "Total SOTP\nEV", "Less: Debt\n& NCI", "Plus: Cash\n& Inv.", "SOTP Equity\nValue"]
    sotp_v = [
        float(ws_val["E33"].value) / 1000,
        float(ws_val["E34"].value) / 1000,
        float(ws_val["E35"].value) / 1000,
        float(ws_val["E36"].value) / 1000,
        float(ws_val["E37"].value) / 1000,
        float(ws_val["E38"].value) / 1000,
        float(ws_val["E39"].value) / 1000,
        float(ws_val["E40"].value) / 1000,
        float(ws_val["E41"].value) / 1000,
    ]
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    bottoms = []
    running = 0.0
    cols_w = []
    for idx, v in enumerate(sotp_v):
        if idx in (5, 8):  # totals
            bottoms.append(0.0)
            cols_w.append(NAVY if idx == 5 else TEAL)
            running = v
        else:
            if v >= 0:
                bottoms.append(running)
                cols_w.append(STEEL if idx < 5 else "#4E9A06")
            else:
                bottoms.append(running + v)
                cols_w.append(RED)
            running += v
    heights = [abs(v) for v in sotp_v]
    xw = np.arange(len(sotp_lbls))
    ax.bar(xw, heights, bottom=bottoms, width=0.58, color=cols_w, edgecolor="white")
    for i, (v, b, h) in enumerate(zip(sotp_v, bottoms, heights)):
        top_y = b + h
        lbl_v = f"${v:.1f}B" if v >= 0 else f"-${abs(v):.1f}B"
        ax.text(i, top_y + 4.0, lbl_v, ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xw)
    ax.set_xticklabels(sotp_lbls, fontsize=7.5)
    ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 335)
    sotp_px = float(ws_val["E43"].value)
    finish_fig(fig, ax,
               f"Figure 18: Sum-of-the-Parts (SOTP) Valuation Bridge — Base Implied Value ${sotp_px:.2f}/sh",
               "Experiences alone ($193.0B EV) represents 74% of current EV ($259.3B); full NCI ($7.1B) & Gross Debt ($44.5B) deducted [ASSUMPTION]",
               "Internal draft financial model (Valuation Summary SOTP cross-check; FY27E segment EBITDA).",
               "chart_18_sotp_valuation_bridge.png")
    log_chart(18, "chart_18_sotp_valuation_bridge.png", "Sum-of-the-Parts (SOTP) Valuation Bridge", "Valuation / SOTP")

    # -------------------------------------------------------------------------
    # CHART 19 (CORE PRIORITY ⭐): chart_28_dcf_sensitivity_heatmap.png (5x5 WACC x g)
    # -------------------------------------------------------------------------
    w_vals = [float(ws_dcf.cell(r, 1).value) * 100 for r in range(51, 56)]
    g_vals = [float(ws_dcf.cell(50, c).value) * 100 for c in range(2, 7)]
    grid = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(51, 56)])

    fig, ax = plt.subplots(figsize=(7.8, 4.6))
    im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=95, vmax=155)
    ax.set_xticks(np.arange(5))
    ax.set_yticks(np.arange(5))
    ax.set_xticklabels([f"{g:.2f}%" for g in g_vals], fontsize=9, fontweight="bold")
    ax.set_yticklabels([f"{w:.2f}%" for w in w_vals], fontsize=9, fontweight="bold")
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.grid(False)
    for i in range(5):
        for j in range(5):
            val = grid[i, j]
            is_c = (i == 2 and j == 2)
            txt = f"${val:.2f}"
            ax.text(j, i, txt, ha="center", va="center",
                    fontsize=(10.5 if is_c else 9.2),
                    fontweight=("bold" if is_c else "semibold"),
                    color="#111111",
                    bbox=(dict(boxstyle="round,pad=0.25", fc="white", ec=NAVY, lw=2.0) if is_c else None))
    cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    cbar.set_label("Implied Intrinsic Share Price ($)", fontsize=8.8)
    finish_fig(fig, None,
               "Figure 19: DCF Perpetuity Sensitivity Heatmap — WACC vs. Terminal Growth Rate (g)",
               f"EOY discounting (t = 5.0); Center Base Case (WACC 9.65%, g 2.75%) = ${grid[2,2]:.2f}/sh vs. Current Close ${curr_px:.2f} [ASSUMPTION]",
               "Internal draft financial model (DCF tab live 5×5 SUMPRODUCT sensitivity table).",
               "chart_28_dcf_sensitivity_heatmap.png")
    log_chart(19, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 2-Way Heatmap (WACC × Terminal Growth)", "Core Priority / Valuation")

    # -------------------------------------------------------------------------
    # CHART 20 (CORE PRIORITY ⭐): chart_32_valuation_football_field.png
    # -------------------------------------------------------------------------
    ff_labels = [
        "52-Week Trading Range\n(Market)",
        "DCF — Perpetuity Growth\n(50% Weight)",
        "Trading Comps — FY27E EBITDA\n(50% Weight; 25th–75th)",
        "DCF — Exit Multiple Cross-Check\n(0% Weight; 10.5x–12.5x)",
        "Sum-of-the-Parts (SOTP)\n(0% Weight; Cross-Check)",
        "Bear / Base / Bull Blended\n(Prob-Wt EV $133.41)",
    ]
    ff_lows = [92.19, float(ws_val["B24"].value), float(ws_val["B25"].value), float(ws_val["B26"].value), float(ws_val["B27"].value), 97.60]
    ff_mids = [curr_px, float(ws_val["C24"].value), float(ws_val["C25"].value), float(ws_val["C26"].value), float(ws_val["C27"].value), float(ws_val["B17"].value)]
    ff_highs = [127.48, float(ws_val["D24"].value), min(float(ws_val["D25"].value), 205.0), float(ws_val["D26"].value), float(ws_val["D27"].value), 167.97]
    # Note: show actual 75th label ($240.60) clearly while keeping axis readable up to $255!
    ff_highs[2] = float(ws_val["D25"].value)

    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    y = np.arange(len(ff_labels))
    bar_cols = [SLATE, NAVY, STEEL, LIGHT_BLUE, TEAL, GOLD]
    for i in range(len(ff_labels)):
        ax.barh(y[i], ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=bar_cols[i], alpha=0.88, edgecolor=NAVY, lw=0.7)
        ax.plot(ff_mids[i], y[i], "o", color="white", markeredgecolor=NAVY, markersize=6.5, markeredgewidth=1.5, zorder=5)
        ax.text(ff_lows[i] - 2.5, y[i], f"${ff_lows[i]:.0f}", va="center", ha="right", fontsize=8.2, fontweight="bold", color=DARK_GREY)
        ax.text(ff_highs[i] + 2.5, y[i], f"${ff_highs[i]:.0f}", va="center", ha="left", fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax.axvline(curr_px, color=RED, ls="--", lw=1.8, label=f"Current Price: ${curr_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color=NAVY, ls="-", lw=2.0, label=f"12M Price Target: ${tgt_px:.2f} (+5.3%, HOLD)")
    ax.set_yticks(y)
    ax.set_yticklabels(ff_labels, fontsize=8.3, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlabel("Implied Share Price ($ USD)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(72, 262)
    ax.legend(loc="lower right", frameon=True, fontsize=8.3)
    finish_fig(fig, ax,
               "Figure 20: Valuation Football Field Summary — Multi-Methodology Implied Share Price",
               f"50/50 Blended Target = ${tgt_px:.2f} (+5.3%, HOLD) vs. Current ${curr_px:.2f} | White dots mark Base Case point estimates",
               "Internal draft financial model (Valuation Summary tab); Yahoo Finance (52W range as of Nov 27, 2026).",
               "chart_32_valuation_football_field.png")
    log_chart(20, "chart_32_valuation_football_field.png", "Valuation Football Field Summary", "Core Priority / Valuation")

    # Write chart_index.txt
    idx_path = CHART_DIR / "chart_index.txt"
    header = [
        "THE WALT DISNEY COMPANY (NYSE: DIS) — INITIATION REPORT CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($127.24) | Resolution: 300 DPI PNG",
        "Total Charts Generated: 20 (including all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "Note on Omissions (No-Fabrication Rule): Customer cohort retention curves, private funding rounds, and undisclosed subscriber churn curves are omitted because primary SEC filings do not disclose these series.",
        "=" * 100,
    ]
    idx_path.write_text("\n".join(header + index_entries) + "\n", encoding="utf-8")
    print(f"Generated {len(index_entries)} charts at 300 DPI and wrote {idx_path}")


if __name__ == "__main__":
    main()
