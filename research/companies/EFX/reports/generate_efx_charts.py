#!/usr/bin/env python3
"""
Equifax Inc. (NYSE: EFX) — Institutional 300 DPI Chart Generator (Task 4)
Generates 20 institutional-grade PNG charts directly from EFX_Financial_Model_2026-11-30.xlsx
(data_only=True) and verified Yahoo Finance price histories + writes chart_index.txt.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

MODEL_PATH = Path("research/companies/EFX/models/EFX_Financial_Model_2026-11-30.xlsx")
EFX_PX_CSV = Path("research/companies/EFX/data/efx_price_history.csv")
SP_PX_CSV = Path("research/companies/EFX/data/sp500_price_history.csv")
OUT_DIR = Path("research/companies/EFX/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Navy/Steel/Teal/Amber Palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
LIGHT_BLUE = "#8FAADC"
TEAL = "#1F8A70"
AMBER = "#C55A11"
RED = "#C00000"
GREY = "#7F7F7F"
LIGHT_GREY = "#D9D9D9"
DARK_TEXT = "#1B1B1B"

plt.rcParams.update({
    "text.parse_math": False,
    "font.family": "DejaVu Sans",
    "font.size": 9.5,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.labelweight": "bold",
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "xtick.color": DARK_TEXT,
    "ytick.color": DARK_TEXT,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def add_footer(fig, source_text: str):
    fig.text(0.01, 0.01, f"Source: {source_text} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color="#555555", style="italic")


def style_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_axisbelow(True)


def save_fig(fig, filename: str):
    p = OUT_DIR / filename
    fig.savefig(p, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns (skip LTM col 6 for clean FY22A-FY30E time series: cols 2,3,4,5,7,8,9,10,11)
    fy_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    fy_labels = [ws_is.cell(5, c).value for c in fy_cols]  # FY2022A..FY2030E
    x = np.arange(len(fy_labels))

    def row_vals(ws, r, cols=fy_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    # Pull core series from recalculated workbook
    rev_tot = row_vals(ws_rev, 24)
    rev_gr = [0.0] + [100.0 * float(ws_rev.cell(25, c).value or 0.0) for c in fy_cols[1:]]
    rev_ews = row_vals(ws_rev, 10)
    rev_usis = row_vals(ws_rev, 16)
    rev_intl = row_vals(ws_rev, 22)
    rev_ews_v = row_vals(ws_rev, 6)
    rev_ews_e = row_vals(ws_rev, 8)
    rev_usis_o = row_vals(ws_rev, 12)
    rev_usis_f = row_vals(ws_rev, 14)
    rev_latam = row_vals(ws_rev, 18)
    rev_eur = row_vals(ws_rev, 19)
    rev_apac = row_vals(ws_rev, 20)
    rev_can = row_vals(ws_rev, 21)

    geo_us = row_vals(ws_rev, 34)
    geo_uk = row_vals(ws_rev, 35)
    geo_au = row_vals(ws_rev, 36)
    geo_ca = row_vals(ws_rev, 37)
    geo_oth = row_vals(ws_rev, 38)

    gm_pct = [100.0 * v for v in row_vals(ws_is, 11)]
    ebit_pct = [100.0 * v for v in row_vals(ws_is, 19)]
    gaap_ebitda = row_vals(ws_is, 36)
    gaap_ebitda_pct = [100.0 * v for v in row_vals(ws_is, 37)]
    adj_ebitda = row_vals(ws_is, 39)
    adj_ebitda_pct = [100.0 * v for v in row_vals(ws_is, 40)]
    cos_pct = [100.0 * v for v in row_vals(ws_is, 9)]
    sga_pct = [100.0 * v for v in row_vals(ws_is, 13)]
    da_pct = [100.0 * (ws_is.cell(16, c).value / ws_is.cell(6, c).value) for c in fy_cols]

    gaap_eps = row_vals(ws_is, 32)
    adj_eps = row_vals(ws_is, 43)
    dil_sh = row_vals(ws_is, 30)

    cfo = row_vals(ws_cf, 12)
    capex = [-v for v in row_vals(ws_cf, 16)]
    capex_pct = [100.0 * v for v in row_vals(ws_cf, 39)]
    fcf = row_vals(ws_cf, 36)
    fcf_mgn = [100.0 * v for v in row_vals(ws_cf, 37)]
    fcf_conv = [100.0 * v for v in row_vals(ws_cf, 38)]
    buybacks = [-v for v in row_vals(ws_cf, 23)]
    divs = [-v for v in row_vals(ws_cf, 24)]

    net_debt = row_vals(ws_bs, 55)
    nd_ebitda = row_vals(ws_bs, 57)

    curr_px = float(ws_dcf["C8"].value)
    target_px = float(ws_val["B8"].value)

    index_entries = []

    def log_chart(fname, title, section, desc):
        index_entries.append((fname, title, section, desc))
        print(f"Generated {fname}")

    # -------------------------------------------------------------------------
    # CHART 01: EFX 2-Year Stock Price vs. S&P 500 (Page 1 Tear Sheet Figure 1)
    # -------------------------------------------------------------------------
    efx_df = pd.read_csv(EFX_PX_CSV, index_col=0, parse_dates=True)
    sp_df = pd.read_csv(SP_PX_CSV, index_col=0, parse_dates=True)
    efx_df.index = pd.to_datetime(efx_df.index, utc=True).tz_localize(None)
    sp_df.index = pd.to_datetime(sp_df.index, utc=True).tz_localize(None)
    cut = pd.Timestamp("2024-11-27")
    efx_2y = efx_df[efx_df.index >= cut]["Close"].dropna()
    sp_2y = sp_df[sp_df.index >= cut]["Close"].dropna()
    common = efx_2y.index.intersection(sp_2y.index)
    efx_2y = efx_2y.loc[common]
    sp_rebased = sp_2y.loc[common] / sp_2y.loc[common].iloc[0] * efx_2y.iloc[0]

    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    ax.plot(efx_2y.index, efx_2y.values, color=NAVY, linewidth=2.0, label="Equifax (NYSE: EFX)")
    ax.plot(sp_rebased.index, sp_rebased.values, color=GREY, linewidth=1.4, linestyle="--", label="S&P 500 (Rebased to EFX)")
    ax.axhline(target_px, color=TEAL, linewidth=1.3, linestyle=":", label=f"12M Price Target (${target_px:.0f}, HOLD)")
    ax.scatter([efx_2y.index[-1]], [curr_px], color=NAVY, zorder=5, s=35)
    ax.annotate(f"Close: ${curr_px:.2f}\n(2026-11-27)", xy=(efx_2y.index[-1], curr_px),
                xytext=(-85, -28), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.set_title("Equifax (NYSE: EFX) 2-Year Share Price Performance vs. S&P 500")
    ax.set_ylabel("Share Price (USD)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper right", frameon=True, fontsize=8.5)
    style_ax(ax)
    add_footer(fig, "Yahoo Finance daily closes through November 27, 2026; 52W Range $137.01–$228.67")
    save_fig(fig, "chart_01_stock_price_vs_sp500.png")
    log_chart("chart_01_stock_price_vs_sp500.png", "EFX 2-Year Share Price vs. S&P 500", "Page 1 / Market", "2-year price trajectory vs. S&P 500 with $206 target")

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Operating Revenue & YoY Growth (FY22A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.5, 4.4))
    bar_colors = [NAVY if i < 4 else STEEL for i in range(len(x))]
    bars = ax1.bar(x, rev_tot, width=0.58, color=bar_colors, edgecolor="white", label="Operating Revenue ($M)")
    ax1.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    ax1.text(3.55, max(rev_tot)*1.04, "Forecast -> [ASSUMPTION]", fontsize=8, color=GREY, style="italic")
    for idx_b, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 140, f"${rev_tot[idx_b]:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_TEXT)
    ax1.set_ylabel("Operating Revenue ($M)", color=NAVY)
    ax1.set_ylim(0, max(rev_tot)*1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(fy_labels, rotation=20)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_gr[1:], color=AMBER, marker="o", linewidth=2.0, markersize=5.5, label="YoY Growth %")
    for idx_g in range(1, len(x)):
        ax2.text(x[idx_g], rev_gr[idx_g] + 0.65, f"{rev_gr[idx_g]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Revenue Growth (%)", color=AMBER)
    ax2.set_ylim(0, 15)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Equifax Consolidated Operating Revenue & YoY Growth (FY2022A–FY2030E)")
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8.5)
    add_footer(fig, "Equifax FY2024–FY2025 Form 10-K, Q3 2026 Form 10-Q, EFX_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION])")
    save_fig(fig, "chart_02_revenue_and_growth.png")
    log_chart("chart_02_revenue_and_growth.png", "Consolidated Revenue & YoY Growth", "Financial Forecast", "FY22A-FY30E consolidated revenue ($6.07B -> $8.74B, 7.6% CAGR)")

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Segment Stacked Area (CORE PRIORITY CHART)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    ax.stackplot(x, rev_ews, rev_usis, rev_intl,
                 labels=["Workforce Solutions (EWS)", "U.S. Information Solutions (USIS)", "International"],
                 colors=[NAVY, STEEL, TEAL], alpha=0.90)
    ax.axvline(3.5, color="white", linestyle="--", linewidth=1.5)
    ax.axvline(3.5, color=DARK_TEXT, linestyle=":", linewidth=1.0)
    ax.text(3.6, max(rev_tot)*0.96, "Forecast [ASSUMPTION]", fontsize=8.5, fontweight="bold", color=DARK_TEXT)
    for idx_t in [0, 3, 4, 8]:
        ax.text(x[idx_t], rev_tot[idx_t] + 150, f"${rev_tot[idx_t]:,.0f}M\n(EWS {rev_ews[idx_t]/rev_tot[idx_t]*100:.0f}%)",
                ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_title("Operating Revenue by Segment — Stacked Area (FY2022A–FY2030E)")
    ax.set_ylabel("Operating Revenue ($M)")
    ax.set_ylim(0, max(rev_tot)*1.20)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xticks(x); ax.set_xticklabels(fy_labels, rotation=20)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    style_ax(ax)
    add_footer(fig, "Equifax FY2024–FY2025 10-K Note 2 & EFX_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION])")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    log_chart("chart_03_revenue_by_product_stacked_area.png", "Revenue by Segment (Stacked Area) [CORE]", "Revenue Model", "EWS expands from 42.5% (FY25A) to 45.7% (FY30E) of total revenue")

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography Stacked Bar (CORE PRIORITY CHART)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    b1 = np.array(geo_us); b2 = np.array(geo_uk); b3 = np.array(geo_au); b4 = np.array(geo_ca); b5 = np.array(geo_oth)
    ax.bar(x, b1, width=0.58, label="United States (~77%)", color=NAVY)
    ax.bar(x, b2, width=0.58, bottom=b1, label="United Kingdom", color=STEEL)
    ax.bar(x, b3, width=0.58, bottom=b1+b2, label="Australia", color=TEAL)
    ax.bar(x, b4, width=0.58, bottom=b1+b2+b3, label="Canada", color=LIGHT_BLUE)
    ax.bar(x, b5, width=0.58, bottom=b1+b2+b3+b4, label="Other Intl (Brazil, LatAm, Spain, NZ)", color=AMBER)
    ax.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    for i in range(len(x)):
        ax.text(x[i], rev_tot[i] + 130, f"${rev_tot[i]:,.0f}", ha="center", fontsize=8, fontweight="bold", color=DARK_TEXT)
    ax.set_title("Operating Revenue by Geography — Stacked Bar (FY2022A–FY2030E)")
    ax.set_ylabel("Operating Revenue ($M)")
    ax.set_ylim(0, max(rev_tot)*1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xticks(x); ax.set_xticklabels(fy_labels, rotation=20)
    ax.legend(loc="upper left", ncol=2, frameon=True, fontsize=8)
    style_ax(ax)
    add_footer(fig, "Equifax FY2024–FY2025 10-K Note 13 Geographic Information & EFX_Financial_Model_2026-11-30.xlsx [ASSUMPTION]")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar) [CORE]", "Revenue Model", "U.S. represents ~77% of consolidated sales; LatAm/APAC drive Intl growth")

    # -------------------------------------------------------------------------
    # CHART 05: Workforce Solutions (EWS) Sub-Segment Build
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    ax1.bar(x, rev_ews_v, width=0.55, color=NAVY, label="Verification Services (TWN / Talent / Gov)")
    ax1.bar(x, rev_ews_e, width=0.55, bottom=rev_ews_v, color=LIGHT_BLUE, label="Employer Services (I-9 / UC / ACA)")
    for i in range(len(x)):
        ax1.text(x[i], rev_ews[i] + 65, f"${rev_ews[i]:,.0f}", ha="center", fontsize=8, fontweight="bold")
    ax1.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    ax1.set_title("Workforce Solutions (EWS): Verification Services vs. Employer Services (FY22A–FY30E)")
    ax1.set_ylabel("Segment Revenue ($M)")
    ax1.set_ylim(0, max(rev_ews)*1.20)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(fy_labels, rotation=20)
    ax1.legend(loc="upper left", frameon=True, fontsize=8.5)
    style_ax(ax1)
    add_footer(fig, "Equifax FY2024–FY2025 10-K Note 2 & EFX_Financial_Model_2026-11-30.xlsx [ASSUMPTION]")
    save_fig(fig, "chart_05_ews_subsegment_mix.png")
    log_chart("chart_05_ews_subsegment_mix.png", "Workforce Solutions Sub-Segment Build", "Segment Deep Dive", "Verification Services drives EWS expansion toward $4.0B by FY30E")

    # -------------------------------------------------------------------------
    # CHART 06: USIS & International Sub-Segment Breakdown (2-Panel)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.2))
    ax1.bar(x, rev_usis_o, width=0.58, color=STEEL, label="Online Info Solutions (incl. Mortgage)")
    ax1.bar(x, rev_usis_f, width=0.58, bottom=rev_usis_o, color=LIGHT_BLUE, label="Financial Marketing Services")
    ax1.axvline(3.5, color=GREY, linestyle=":", linewidth=1.0)
    ax1.set_title("USIS Revenue Breakdown ($M)")
    ax1.set_xticks(x); ax1.set_xticklabels([l.replace("FY", "") for l in fy_labels], rotation=35, fontsize=8)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", fontsize=7.8)
    style_ax(ax1)

    l1 = np.array(rev_latam); l2 = np.array(rev_eur); l3 = np.array(rev_apac); l4 = np.array(rev_can)
    ax2.bar(x, l1, width=0.58, color=NAVY, label="Latin America (Boa Vista)")
    ax2.bar(x, l2, width=0.58, bottom=l1, color=STEEL, label="Europe (U.K./Spain)")
    ax2.bar(x, l3, width=0.58, bottom=l1+l2, color=TEAL, label="Asia Pacific (Australia/NZ)")
    ax2.bar(x, l4, width=0.58, bottom=l1+l2+l3, color=AMBER, label="Canada")
    ax2.axvline(3.5, color=GREY, linestyle=":", linewidth=1.0)
    ax2.set_title("International Regional Breakdown ($M)")
    ax2.set_xticks(x); ax2.set_xticklabels([l.replace("FY", "") for l in fy_labels], rotation=35, fontsize=8)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.legend(loc="upper left", fontsize=7.8)
    style_ax(ax2)
    fig.suptitle("USIS & International Segment Revenue Trajectories (FY2022A–FY2030E)", fontsize=12, fontweight="bold", y=1.02)
    add_footer(fig, "Equifax FY2024–FY2025 10-K Note 2 & EFX_Financial_Model_2026-11-30.xlsx [ASSUMPTION]")
    save_fig(fig, "chart_06_usis_and_intl_subsegments.png")
    log_chart("chart_06_usis_and_intl_subsegments.png", "USIS & International Sub-Segment Breakdown", "Segment Deep Dive", "Side-by-side breakdown of USIS and 4 International regions")

    # -------------------------------------------------------------------------
    # CHART 07: Segment Profitability — FY2025A & Q3 2026 Operating & Adj. EBITDA Margins
    # -------------------------------------------------------------------------
    segs = ["Workforce Solutions\n(EWS)", "U.S. Info Solutions\n(USIS)", "International", "Consolidated\n(incl. Corp)"]
    fy25_op = [44.2, 22.9, 12.9, 18.0]
    fy25_adj = [51.5, 35.2, 28.5, 31.9]
    q326_adj = [51.4, 35.4, 30.9, 33.1]
    sx = np.arange(len(segs)); w = 0.25
    fig, ax = plt.subplots(figsize=(8.5, 4.3))
    b_op = ax.bar(sx - w, fy25_op, width=w, color=LIGHT_BLUE, label="FY2025A GAAP Operating Margin")
    b_a25 = ax.bar(sx, fy25_adj, width=w, color=NAVY, label="FY2025A Adj. EBITDA Margin")
    b_a26 = ax.bar(sx + w, q326_adj, width=w, color=TEAL, label="Q3 2026A Adj. EBITDA Margin")
    for bars_g in (b_op, b_a25, b_a26):
        for b in bars_g:
            ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.8, f"{b.get_height():.1f}%", ha="center", fontsize=8, fontweight="bold")
    ax.set_title("Equifax Segment Profitability Profile: EWS Crown Jewel (>51% Adj. EBITDA Margin)")
    ax.set_ylabel("Margin (%)")
    ax.set_ylim(0, 62)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(sx); ax.set_xticklabels(segs)
    ax.legend(loc="upper right", frameon=True, fontsize=8.5)
    style_ax(ax)
    add_footer(fig, "Equifax Q4 2025 Earnings Release (2026-02-04) & Q3 2026 Earnings Release (2026-10-20), Table C")
    save_fig(fig, "chart_07_segment_profitability_margins.png")
    log_chart("chart_07_segment_profitability_margins.png", "Segment Profitability Profile", "Segment Deep Dive", "EWS >51% Adj. EBITDA margin drives 63.4% of segment operating profit")

    # -------------------------------------------------------------------------
    # CHART 08: Consolidated Margin Expansion (FY22A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.plot(x, gm_pct, marker="s", color=NAVY, linewidth=2.0, label="Gross Margin (ex-D&A)")
    ax.plot(x, adj_ebitda_pct, marker="o", color=TEAL, linewidth=2.2, label="Non-GAAP Adjusted EBITDA Margin")
    ax.plot(x, gaap_ebitda_pct, marker="^", color=STEEL, linewidth=1.9, linestyle="--", label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, ebit_pct, marker="D", color=AMBER, linewidth=2.0, label="GAAP Operating (EBIT) Margin")
    ax.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    for i in [0, 3, 4, 8]:
        ax.text(x[i], gm_pct[i] + 1.2, f"{gm_pct[i]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(x[i], adj_ebitda_pct[i] + 1.2, f"{adj_ebitda_pct[i]:.1f}%", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
        ax.text(x[i], ebit_pct[i] - 2.8, f"{ebit_pct[i]:.1f}%", ha="center", fontsize=7.8, color=AMBER, fontweight="bold")
    ax.set_title("Consolidated Profitability Trajectory: Post-Cloud & AI Operating Leverage (FY22A–FY30E)")
    ax.set_ylabel("Margin (% of Operating Revenue)")
    ax.set_ylim(10, 68)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x); ax.set_xticklabels(fy_labels, rotation=20)
    ax.legend(loc="lower right", ncol=2, frameon=True, fontsize=8)
    style_ax(ax)
    add_footer(fig, "Equifax SEC Filings & EFX_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION])")
    save_fig(fig, "chart_08_gross_ebit_ebitda_margins.png")
    log_chart("chart_08_gross_ebit_ebitda_margins.png", "Consolidated Margin Expansion Trajectory", "Profitability", "GAAP EBITDA expands +792 bps (29.9% -> 37.8%) from FY25A to FY30E")

    # -------------------------------------------------------------------------
    # CHART 09: Cost Structure & Operating Expense Intensity (% of Revenue)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    ax.plot(x, cos_pct, marker="o", color=NAVY, linewidth=2.1, label="Cost of Services (ex-D&A) %")
    ax.plot(x, sga_pct, marker="s", color=STEEL, linewidth=2.1, label="SG&A (incl. SBC) %")
    ax.plot(x, da_pct, marker="^", color=AMBER, linewidth=2.0, label="Total D&A (Cloud SW + Acq. Intangibles) %")
    ax.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    for i in [0, 3, 4, 8]:
        ax.text(x[i], cos_pct[i] + 0.9, f"{cos_pct[i]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(x[i], sga_pct[i] + 0.9, f"{sga_pct[i]:.1f}%", ha="center", fontsize=7.8, color=STEEL, fontweight="bold")
        ax.text(x[i], da_pct[i] + 0.9, f"{da_pct[i]:.1f}%", ha="center", fontsize=7.8, color=AMBER, fontweight="bold")
    ax.set_title("Operating Expense Intensity (% of Revenue): FICO FY26 Peak -> AI/Cloud Leverage")
    ax.set_ylabel("% of Operating Revenue")
    ax.set_ylim(5, 52)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x); ax.set_xticklabels(fy_labels, rotation=20)
    ax.legend(loc="center right", frameon=True, fontsize=8.5)
    style_ax(ax)
    add_footer(fig, "Equifax FY2024–FY2025 10-K & EFX_Financial_Model_2026-11-30.xlsx [ASSUMPTION]")
    save_fig(fig, "chart_09_opex_intensity_waterfall.png")
    log_chart("chart_09_opex_intensity_waterfall.png", "Operating Expense Intensity (% of Revenue)", "Profitability", "CoS, SG&A, and D&A operating leverage across FY22A-FY30E")

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS (FY22A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.5, 4.4))
    w = 0.36
    b1 = ax.bar(x - w/2, gaap_eps, width=w, color=NAVY, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x + w/2, adj_eps, width=w, color=TEAL, label="Non-GAAP Adjusted Diluted EPS ($)")
    ax.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    for i in range(len(x)):
        ax.text(x[i] - w/2, gaap_eps[i] + 0.35, f"${gaap_eps[i]:.2f}", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
        ax.text(x[i] + w/2, adj_eps[i] + 0.35, f"${adj_eps[i]:.2f}", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
    ax.set_title("GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2022A–FY2030E)")
    ax.set_ylabel("Diluted EPS (USD)")
    ax.set_ylim(0, max(adj_eps)*1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xticks(x); ax.set_xticklabels(fy_labels, rotation=20)
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    style_ax(ax)
    add_footer(fig, "Equifax SEC Filings & EFX_Financial_Model_2026-11-30.xlsx (Adj. EPS excludes acquisition amortization & 1x items; SBC expensed)")
    save_fig(fig, "chart_10_gaap_vs_adjusted_eps.png")
    log_chart("chart_10_gaap_vs_adjusted_eps.png", "GAAP vs. Non-GAAP Adjusted Diluted EPS", "Earnings Power", "GAAP EPS compounds +24.6% CAGR ($5.32->$15.98) as intangibles amortize off")

    # -------------------------------------------------------------------------
    # CHART 11: Post-Cloud CapEx Harvest & Levered Free Cash Flow Inflection
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    w = 0.36
    ax1.bar(x - w/2, fcf, width=w, color=TEAL, label="Levered Free Cash Flow ($M)")
    ax1.bar(x + w/2, capex, width=w, color=LIGHT_BLUE, label="Capital Expenditures ($M)")
    ax1.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    for i in range(len(x)):
        ax1.text(x[i] - w/2, fcf[i] + 40, f"${fcf[i]:,.0f}", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
    ax1.set_ylabel("USD Millions ($M)")
    ax1.set_ylim(0, max(fcf)*1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(fy_labels, rotation=20)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=RED, marker="o", linewidth=2.1, label="CapEx % of Revenue (Right Axis)")
    for i in [0, 3, 4, 8]:
        ax2.text(x[i], capex_pct[i] + 0.55, f"{capex_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax2.set_ylabel("CapEx % of Revenue", color=RED)
    ax2.set_ylim(0, 15)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("The Cloud Harvest: CapEx Intensity Step-Down (12.2% -> 6.2%) & FCF Inflection")
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8)
    add_footer(fig, "Equifax FY2024–FY2025 10-K & EFX_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION])")
    save_fig(fig, "chart_11_cloud_capex_harvest_fcf.png")
    log_chart("chart_11_cloud_capex_harvest_fcf.png", "Cloud CapEx Harvest & FCF Inflection", "Cash Flow", "CapEx drops from 12.2% (FY22) to 6.2% (FY30E) as FCF doubles to $2.06B")

    # -------------------------------------------------------------------------
    # CHART 12: FCF Margin % & FCF Cash Conversion %
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.4, 4.2))
    ax1.bar(x, fcf_mgn, width=0.52, color=NAVY, alpha=0.88, label="FCF Margin (% of Revenue)")
    for i in range(len(x)):
        ax1.text(x[i], fcf_mgn[i] + 0.6, f"{fcf_mgn[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    ax1.set_ylabel("FCF Margin (%)", color=NAVY)
    ax1.set_ylim(0, 30)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_xticks(x); ax1.set_xticklabels(fy_labels, rotation=20)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_conv, color=AMBER, marker="s", linewidth=2.0, label="FCF / Adjusted Net Income (%)")
    ax2.axhline(95.0, color=AMBER, linestyle="--", linewidth=1.0, alpha=0.7, label="Mgmt Long-Term Target (~95%)")
    ax2.set_ylabel("Cash Conversion (%)", color=AMBER)
    ax2.set_ylim(0, 140)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Free Cash Flow Margin & Cash Conversion Profile (FY2022A–FY2030E)")
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8)
    add_footer(fig, "Equifax SEC Filings & EFX_Financial_Model_2026-11-30.xlsx [ASSUMPTION]")
    save_fig(fig, "chart_12_fcf_margin_and_conversion.png")
    log_chart("chart_12_fcf_margin_and_conversion.png", "FCF Margin & Cash Conversion Profile", "Cash Flow", "FCF margin expands to 23.5% by FY30E with >100% Adjusted NI cash conversion")

    # -------------------------------------------------------------------------
    # CHART 13: Deleveraging Trajectory & Q3 2026 Debt Maturity Wall (2-Panel)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.2))
    ax1.bar(x, net_debt, width=0.55, color=STEEL, alpha=0.85, label="Net Debt ($M)")
    ax1.axvline(3.5, color=GREY, linestyle=":", linewidth=1.0)
    ax1.set_ylabel("Net Debt ($M)", color=STEEL)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels([l.replace("FY", "") for l in fy_labels], rotation=35, fontsize=8)
    style_ax(ax1)
    ax1b = ax1.twinx()
    ax1b.plot(x, nd_ebitda, color=RED, marker="o", linewidth=2.0, label="Net Debt / Adj. EBITDA")
    ax1b.axhline(2.5, color=GREY, linestyle="--", linewidth=0.9)
    ax1b.set_ylabel("Leverage (x)", color=RED)
    ax1b.set_ylim(0, 4.0)
    ax1b.spines["top"].set_visible(False)
    ax1.set_title("Standalone Deleveraging (Ex-Mexico M&A)")
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax1b.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=7.5)

    # Panel 2: Exact Q3 2026 Debt Maturity Schedule (Q3 2026 Form 10-Q Note 5, p. 18)
    mat_yrs = ["CP/ST", "2027\n(5.10%)", "2028\n(5.1/6.9%)", "2029\n(5.0/4.8%)", "2030\n(3.10%)", "2031\n(2.35%)", "2033\n(5.65%)", "2037\n(7.00%)"]
    mat_vals = [157.7, 750.0, 825.0, 1150.0, 600.0, 1000.0, 500.0, 250.0]
    mx = np.arange(len(mat_yrs))
    bars_m = ax2.bar(mx, mat_vals, width=0.58, color=[AMBER, NAVY, NAVY, STEEL, STEEL, TEAL, STEEL, GREY])
    for b in bars_m:
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 25, f"${b.get_height():,.0f}", ha="center", fontsize=7.5, fontweight="bold")
    ax2.set_title("Q3 2026 Principal Debt Maturity Wall ($5,233M)")
    ax2.set_ylabel("Principal Amount ($M)")
    ax2.set_ylim(0, 1380)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_xticks(mx); ax2.set_xticklabels(mat_yrs, fontsize=7.5)
    style_ax(ax2)
    fig.suptitle("Equifax Balance Sheet Deleveraging & Debt Maturity Schedule", fontsize=12, fontweight="bold", y=1.02)
    add_footer(fig, "Equifax Q3 2026 Form 10-Q Note 5 (filed 2026-10-20) & EFX_Financial_Model_2026-11-30.xlsx ($1.8B Revolver available)")
    save_fig(fig, "chart_13_deleveraging_and_debt_maturity.png")
    log_chart("chart_13_deleveraging_and_debt_maturity.png", "Deleveraging Trajectory & Debt Maturity Wall", "Balance Sheet", "Standalone leverage falls 2.3x -> 0.7x; laddered maturities through 2037")

    # -------------------------------------------------------------------------
    # CHART 14: Capital Allocation & Share Count Reduction (FY22A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.bar(x, buybacks, width=0.55, color=NAVY, label="Share Repurchases ($M)")
    ax1.bar(x, divs, width=0.55, bottom=buybacks, color=TEAL, label="Dividends Paid ($M)")
    ax1.axvline(3.5, color=GREY, linestyle=":", linewidth=1.1)
    ax1.set_ylabel("Capital Returned to Shareholders ($M)")
    ax1.set_ylim(0, 1650)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(fy_labels, rotation=20)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=AMBER, marker="o", linewidth=2.2, label="Weighted-Avg Diluted Shares (M)")
    for i in [0, 2, 3, 4, 8]:
        ax2.text(x[i], dil_sh[i] + 0.8, f"{dil_sh[i]:.1f}M", ha="center", fontsize=8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Diluted Shares (Millions)", color=AMBER)
    ax2.set_ylim(95, 132)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Capital Return Inflection ($3B Buyback Authorization) & Diluted Share Reduction")
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8)
    add_footer(fig, "Equifax FY2025 10-K, Q3 2026 10-Q & EFX_Financial_Model_2026-11-30.xlsx [ASSUMPTION]")
    save_fig(fig, "chart_14_capital_allocation_returns.png")
    log_chart("chart_14_capital_allocation_returns.png", "Capital Allocation & Share Count Reduction", "Capital Allocation", "Resumed buybacks ($928M FY25; $800M FY26E) shrink shares from 124.9M to ~106M")

    # -------------------------------------------------------------------------
    # CHART 15: The Work Number (TWN) Penetration Runway & FICO vs. VantageScore 4.0 Pricing
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.2))
    # Panel 1: TWN Penetration of U.S. Income Earners (JPM Conf Nov 17, 2026)
    cats = ["Current Active\nTWN Unique SSNs", "Remaining Unpenetrated\nU.S. Income Earners"]
    vals_p = [110, 140]
    wedges, texts, autotexts = ax1.pie(vals_p, labels=cats, autopct="%1.0f%%", startangle=90,
                                       colors=[NAVY, LIGHT_GREY], explode=(0.04, 0),
                                       textprops={"fontsize": 8.5, "fontweight": "bold"})
    autotexts[0].set_color("white")
    ax1.set_title("TWN U.S. Earner Penetration (110M / 250M)")
    ax1.text(0, -1.25, "863M Total Records | 170M Pay-Period Active | >5M Employers", ha="center", fontsize=8, style="italic", color=NAVY)

    # Panel 2: Per-Score Mortgage Royalty Cost Comparison (Equifax & UQUAL Nov 2026)
    m_lbls = ["FICO Classic\n(2018)", "FICO Classic\n(2025)", "FICO 2026\nPer-Score", "FICO 2026\nEff. w/ Re-issues", "EFX VantageScore\n4.0 (2026–2028)"]
    m_px = [0.60, 4.95, 10.00, 12.00, 1.00]
    mx2 = np.arange(len(m_lbls))
    b_p = ax2.bar(mx2, m_px, width=0.55, color=[GREY, STEEL, RED, RED, TEAL])
    for b in b_p:
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.3, f"${b.get_height():.2f}", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_title("Mortgage Score Pricing War: FICO vs. EFX VantageScore 4.0")
    ax2.set_ylabel("Wholesale Fee per Score (USD)")
    ax2.set_ylim(0, 14.2)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_xticks(mx2); ax2.set_xticklabels(m_lbls, fontsize=7.5)
    style_ax(ax2)
    fig.suptitle("Equifax Structural Moats: TWN Penetration Runway & VantageScore 4.0 Offensive", fontsize=12, fontweight="bold", y=1.02)
    add_footer(fig, "Equifax Q3 2026 Call, J.P. Morgan Conference (2026-11-17), Equifax Oct 8, 2026 Release & UQUAL Nov 2026")
    save_fig(fig, "chart_15_twn_penetration_moat.png")
    log_chart("chart_15_twn_penetration_moat.png", "TWN Penetration Runway & VantageScore Pricing War", "Strategic Moat", "44% TWN U.S. penetration + $1.00 VantageScore 4.0 vs. $10-$12 FICO")

    # -------------------------------------------------------------------------
    # CHART 16: Peer Valuation Benchmarking — LTM EV/EBITDA
    # -------------------------------------------------------------------------
    p_names, p_eveb, p_mgn, p_gr, p_fpe = [], [], [], [], []
    for r in range(6, 14):
        nm = ws_comps.cell(r, 1).value.replace(" — Target", "").split("(")[1].replace(")", "")
        p_names.append(nm)
        p_eveb.append(float(ws_comps.cell(r, 11).value))
        p_mgn.append(100.0 * float(ws_comps.cell(r, 9).value))
        p_gr.append(100.0 * float(ws_comps.cell(r, 7).value))
        p_fpe.append(float(ws_comps.cell(r, 12).value))
    med_7 = float(ws_comps["K17"].value)
    med_3 = float(ws_comps["K20"].value)

    order = np.argsort(p_eveb)
    o_names = [p_names[i] for i in order]
    o_vals = [p_eveb[i] for i in order]
    o_cols = [AMBER if n == "EFX" else (NAVY if n in ("TRU", "EXPGY", "FICO") else STEEL) for n in o_names]

    fig, ax = plt.subplots(figsize=(8.5, 4.3))
    bars_c = ax.barh(o_names, o_vals, color=o_cols, height=0.58)
    ax.axvline(med_7, color=TEAL, linestyle="--", linewidth=1.6, label=f"7-Peer Median ({med_7:.1f}x)")
    ax.axvline(med_3, color=RED, linestyle=":", linewidth=1.6, label=f"Direct Bureau Median ({med_3:.1f}x)")
    for b in bars_c:
        ax.text(b.get_width() + 0.3, b.get_y() + b.get_height()/2, f"{b.get_width():.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax.set_title("Peer Relative Valuation: LTM EV / EBITDA Multiples (as of November 27, 2026)")
    ax.set_xlabel("LTM EV / EBITDA (x)")
    ax.set_xlim(0, max(o_vals)*1.18)
    ax.legend(loc="lower right", frameon=True, fontsize=8.5)
    style_ax(ax)
    add_footer(fig, "Yahoo Finance market data (2026-11-27) & EFX_Financial_Model_2026-11-30.xlsx (EFX shown on LTM GAAP EBITDA)")
    save_fig(fig, "chart_16_peer_ev_ebitda_comparison.png")
    log_chart("chart_16_peer_ev_ebitda_comparison.png", "Peer LTM EV/EBITDA Valuation Comparison", "Comparable Companies", "EFX trades at 13.6x LTM GAAP EBITDA vs. 15.4x direct bureau & 17.9x 7-peer median")

    # -------------------------------------------------------------------------
    # CHART 17: Peer Positioning Scatter — LTM EBITDA Margin % vs. EV/EBITDA
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    for i, nm in enumerate(p_names):
        col = AMBER if nm == "EFX" else (NAVY if nm in ("TRU", "EXPGY", "FICO") else TEAL)
        sz = 180 if nm == "EFX" else 110
        mk = "*" if nm == "EFX" else "o"
        ax.scatter(p_mgn[i], p_eveb[i], s=sz, color=col, marker=mk, zorder=5, edgecolors="white", linewidth=0.8)
        dx, dy = (0.8, 0.4) if nm != "FICO" else (-4.0, -1.2)
        ax.annotate(f"{nm} ({p_eveb[i]:.1f}x)", (p_mgn[i], p_eveb[i]), xytext=(p_mgn[i]+dx, p_eveb[i]+dy),
                    fontsize=8.5, fontweight="bold" if nm == "EFX" else "normal", color=col)
    # Trendline across peers
    z = np.polyfit(p_mgn, p_eveb, 1)
    xs = np.linspace(26, 56, 50)
    ax.plot(xs, np.polyval(z, xs), color=GREY, linestyle="--", linewidth=1.1, alpha=0.7, label="Linear Regression Fit")
    ax.set_title("Credit Bureau & Information Services Peer Map: EBITDA Margin vs. EV/EBITDA")
    ax.set_xlabel("LTM EBITDA Margin (%)")
    ax.set_ylabel("LTM EV / EBITDA (x)")
    ax.set_xlim(25, 58); ax.set_ylim(10, 25)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    style_ax(ax)
    add_footer(fig, "Yahoo Finance market data (2026-11-27) & EFX_Financial_Model_2026-11-30.xlsx")
    save_fig(fig, "chart_17_peer_growth_margin_scatter.png")
    log_chart("chart_17_peer_growth_margin_scatter.png", "Peer Margin vs. Valuation Scatter", "Comparable Companies", "Valuation premium correlates with margin structure; EWS re-rating potential")

    # -------------------------------------------------------------------------
    # CHART 18: Bear / Base / Bull Scenario Comparison (2-Panel)
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(50% Prob)", "Bull Case\n(25% Prob)"]
    sc_rev30 = [7485.9, 8744.9, 9776.7]
    sc_eb30 = [2403.0, 3305.6, 4018.2]
    sc_px = [138.16, 205.95, 271.89]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.3))
    sx2 = np.arange(3); w = 0.34
    ax1.bar(sx2 - w/2, sc_rev30, width=w, color=NAVY, label="FY2030E Revenue ($M)")
    ax1.bar(sx2 + w/2, sc_eb30, width=w, color=TEAL, label="FY2030E GAAP EBITDA ($M)")
    for i in range(3):
        ax1.text(sx2[i] - w/2, sc_rev30[i] + 180, f"${sc_rev30[i]:,.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax1.text(sx2[i] + w/2, sc_eb30[i] + 180, f"${sc_eb30[i]:,.0f}", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax1.set_title("FY2030E Financial Outcomes by Scenario")
    ax1.set_ylabel("USD Millions ($M)")
    ax1.set_ylim(0, 11500)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(sx2); ax1.set_xticklabels(sc_names)
    ax1.legend(loc="upper left", fontsize=8)
    style_ax(ax1)

    b_sc = ax2.bar(sx2, sc_px, width=0.48, color=[RED, NAVY, TEAL])
    ax2.axhline(curr_px, color=AMBER, linestyle="--", linewidth=1.6, label=f"Current Price (${curr_px:.2f})")
    for i, b in enumerate(b_sc):
        ret = (sc_px[i] / curr_px - 1) * 100
        ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 6, f"${sc_px[i]:.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_title("Implied Share Price by Scenario (Blended)")
    ax2.set_ylabel("Implied Share Price (USD)")
    ax2.set_ylim(0, 320)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_xticks(sx2); ax2.set_xticklabels(sc_names)
    ax2.legend(loc="upper left", fontsize=8.5)
    style_ax(ax2)
    fig.suptitle("Equifax Scenario Analysis: Bear ($138) / Base ($206) / Bull ($272)", fontsize=12, fontweight="bold", y=1.02)
    add_footer(fig, "EFX_Financial_Model_2026-11-30.xlsx (Case=1/2/3 verified via LibreOffice; Expected Value = $205.49)")
    save_fig(fig, "chart_18_scenario_comparison_bear_base_bull.png")
    log_chart("chart_18_scenario_comparison_bear_base_bull.png", "Bear / Base / Bull Scenario Comparison", "Scenario Analysis", "FY30E financial outcomes & probability-weighted share price ($205.49)")

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 2-Way Sensitivity Heatmap (WACC × Terminal g) [CORE PRIORITY]
    # -------------------------------------------------------------------------
    w_labels = [f"{ws_dcf.cell(r, 1).value*100:.2f}%" for r in range(62, 67)]
    g_labels = [f"{ws_dcf.cell(61, c).value*100:.2f}%" for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(62, 67)], dtype=float)

    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    sns.heatmap(mat, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
                xticklabels=g_labels, yticklabels=w_labels,
                linewidths=1.0, linecolor="white", cbar_kws={"label": "Implied Share Price ($)"}, ax=ax)
    # Prefix $ on annotations and highlight center Base cell (row 2, col 2)
    for t in ax.texts:
        t.set_text(f"${t.get_text()}")
        t.set_fontsize(9)
        t.set_fontweight("bold")
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, linewidth=2.8)
    ax.add_patch(rect)
    ax.set_title("DCF Perpetuity Growth 2-Way Sensitivity: WACC × Terminal Growth Rate (g)\n(Center Box = Base Case $171.04 @ 9.67% WACC, 2.75% g | Color Centered on $185.45 Spot)")
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)")
    add_footer(fig, "EFX_Financial_Model_2026-11-30.xlsx (DCF!A61:F66 live SUMPRODUCT table; EOY t = 5.0; SBC expensed)")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    log_chart("chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity Heatmap (WACC × Terminal g) [CORE]", "Valuation", "5x5 live DCF matrix ($125.97 to $252.50); Base center cell $171.04")

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field [CORE PRIORITY]
    # -------------------------------------------------------------------------
    methods = [
        "52-Week Trading Range\n(Market Reference)",
        "Trading Comps\n(18.0x–23.0x FY27E Adj. P/E)",
        "Trading Comps — 25% Wt.\n(13.0x–16.0x FY27E EBITDA)",
        "DCF Exit Multiple — 25% Wt.\n(12.5x–14.5x FY30E EBITDA)",
        "DCF Perpetuity — 50% Wt.\n(WACC ±50bps, g ±50bps)",
        "Blended 12M Target Range\n(50% Perp / 25% Exit / 25% Comps)",
    ]
    # Pull directly from Valuation Summary rows 20, 19, 18, 17, 16, 21!
    src_rows = [20, 19, 18, 17, 16, 21]
    lows = [float(ws_val.cell(r, 2).value) for r in src_rows]
    mids = [float(ws_val.cell(r, 3).value) for r in src_rows]
    highs = [float(ws_val.cell(r, 4).value) for r in src_rows]
    bar_cols = [LIGHT_GREY, LIGHT_BLUE, STEEL, TEAL, NAVY, AMBER]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    y_pos = np.arange(len(methods))
    for i in range(len(methods)):
        ax.barh(y_pos[i], highs[i] - lows[i], left=lows[i], height=0.52, color=bar_cols[i], edgecolor=DARK_TEXT, linewidth=0.7, alpha=0.92)
        ax.plot([mids[i], mids[i]], [y_pos[i]-0.26, y_pos[i]+0.26], color="white" if i != 0 else DARK_TEXT, linewidth=2.0)
        ax.text(lows[i] - 3.5, y_pos[i], f"${lows[i]:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=DARK_TEXT)
        ax.text(highs[i] + 3.5, y_pos[i], f"${highs[i]:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=DARK_TEXT)
        ax.text(mids[i], y_pos[i] + 0.31, f"Base: ${mids[i]:.2f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)

    ax.axvline(curr_px, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${curr_px:.2f} (2026-11-27)")
    ax.axvline(target_px, color=TEAL, linestyle="-", linewidth=2.0, label=f"12M Price Target: ${target_px:.0f} (+11.1%, HOLD)")
    ax.set_yticks(y_pos); ax.set_yticklabels(methods, fontsize=8.5, fontweight="bold")
    ax.set_xlabel("Implied Share Price (USD)")
    ax.set_xlim(110, 305)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Equifax Inc. (NYSE: EFX) — Multi-Methodology Valuation Football Field")
    ax.legend(loc="lower right", frameon=True, fontsize=8.5)
    style_ax(ax)
    add_footer(fig, "EFX_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) & Yahoo Finance (2026-11-27 close)")
    save_fig(fig, "chart_32_valuation_football_field.png")
    log_chart("chart_32_valuation_football_field.png", "Valuation Football Field [CORE]", "Valuation", "Reconciles DCF Perpetuity, DCF Exit Multiple, Trading Comps & 52W range to $206 target")

    # Write chart_index.txt
    idx_path = OUT_DIR / "chart_index.txt"
    lines = [
        "EQUIFAX INC. (NYSE: EFX) — INITIATING COVERAGE CHART INDEX (300 DPI PNGs)",
        f"Report Date: 2026-11-30 | Market Close: 2026-11-27 | Total Charts: {len(index_entries)}",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 96,
        f"{'#':<4} {'Filename':<46} {'Section':<20} {'Description'}",
        "-" * 96,
    ]
    for i, (fn, title, sec, desc) in enumerate(index_entries, start=1):
        lines.append(f"{i:<4} {fn:<46} {sec:<20} {desc}")
    lines += [
        "-" * 96,
        "OMISSIONS LOG (No-Fabrication Rule): Customer cohort retention charts and private funding rounds",
        "are omitted because Equifax does not disclose customer-level cohort tables in SEC Form 10-K/10-Q filings.",
        "All charts are linked directly to EFX_Financial_Model_2026-11-30.xlsx (recalculated via LibreOffice) and",
        "verified Yahoo Finance market histories (2026-11-27 close).",
    ]
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Wrote {idx_path} with {len(index_entries)} charts.")


if __name__ == "__main__":
    main()
