#!/usr/bin/env python3
"""
Task 4: Generate 20 institutional-grade 300 DPI PNG charts for Cardinal Health, Inc. (NYSE: CAH)
Reads audited values directly from CAH_Financial_Model_2026-11-30.xlsx and yfinance market CSVs.
Saves PNGs + chart_index.txt into research/companies/CAH/reports/charts/.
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
import matplotlib.dates as mdates
import seaborn as sns

ROOT = Path("research/companies/CAH")
MODEL_PATH = ROOT / "models" / "CAH_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette & Typography (Calibri)
NAVY = "#1F4E79"
DARK_BLUE = "#0F2C59"
MED_BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#1B8A6B"
GOLD = "#D49B27"
CORAL = "#C55A11"
RED = "#C00000"
GREY = "#7F7F7F"
LIGHT_GREY = "#D9D9D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def save_fig(fig, filename, source_text):
    fig.text(0.01, 0.01, f"Source: {source_text}", fontsize=7.5, style="italic", color="#595959")
    fig.tight_layout(rect=[0, 0.035, 1, 0.96])
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    cah_px = pd.read_csv(DATA_DIR / "cah_price_history.csv", parse_dates=["Date"]).set_index("Date")
    sp_px = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"]).set_index("Date")
    mck_px = pd.read_csv(DATA_DIR / "mck_price_history.csv", parse_dates=["Date"]).set_index("Date")
    cor_px = pd.read_csv(DATA_DIR / "cor_price_history.csv", parse_dates=["Date"]).set_index("Date")

    # Normalize tz-aware indices cleanly
    for df in (cah_px, sp_px, mck_px, cor_px):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)

    # Helper to pull row series
    def row_vals(ws, row, cols):
        return [float(ws.cell(row, c).value) for c in cols]

    # Years for IS/CF/BS (exclude LTM stub for clean annual charts: FY23A-FY26A, FY27E-FY31E -> cols 3,4,5,6, 8,9,10,11,12)
    ann_cols_is = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_yrs_is = ["FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    # Revenue Model annual cols (FY24A-FY26A, FY27E-FY31E -> cols 3,4,5, 7,8,9,10,11)
    ann_cols_rev = [3, 4, 5, 7, 8, 9, 10, 11]
    ann_yrs_rev = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    index_entries = []

    # -------------------------------------------------------------------------
    # CHART 01 (Figure 1 on Page 1): 2-Year Stock Price Performance vs. S&P 500, MCK, COR
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    idx_cah = cah_px["Close"] / cah_px["Close"].iloc[0] * 100
    idx_sp = sp_px["Close"].reindex(cah_px.index, method="ffill") / sp_px["Close"].iloc[0] * 100
    idx_mck = mck_px["Close"].reindex(cah_px.index, method="ffill") / mck_px["Close"].iloc[0] * 100
    idx_cor = cor_px["Close"].reindex(cah_px.index, method="ffill") / cor_px["Close"].iloc[0] * 100

    ax.plot(idx_cah.index, idx_cah, color=NAVY, lw=2.4, label=f"Cardinal Health (CAH): ${cah_px['Close'].iloc[-1]:.2f} ({idx_cah.iloc[-1]-100:+.0f}%)")
    ax.plot(idx_mck.index, idx_mck, color=TEAL, lw=1.6, ls="--", label=f"McKesson (MCK): {idx_mck.iloc[-1]-100:+.0f}%")
    ax.plot(idx_cor.index, idx_cor, color=GOLD, lw=1.6, ls="-.", label=f"Cencora (COR): {idx_cor.iloc[-1]-100:+.0f}%")
    ax.plot(idx_sp.index, idx_sp, color=GREY, lw=1.4, ls=":", label=f"S&P 500 (^GSPC): {idx_sp.iloc[-1]-100:+.0f}%")
    ax.axhline(100, color="#999999", lw=0.7)
    # Annotate key Oct 1, 2026 CVS LOI & Nov 5, 2026 Q1 Beat
    cvs_dt = pd.Timestamp("2026-10-01")
    if cvs_dt <= idx_cah.index[-1]:
        v_cvs = idx_cah.asof(cvs_dt)
        ax.annotate("Oct 1, 2026:\nCVS Renewal\nto June 2032", xy=(cvs_dt, v_cvs),
                    xytext=(pd.Timestamp("2026-04-15"), v_cvs + 14),
                    fontsize=8, fontweight="bold", color=NAVY,
                    arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
                    bbox=dict(boxstyle="round,pad=0.3", fc="#EEF4FA", ec=NAVY, lw=0.7))
    ax.set_title("CAH 2-Year Indexed Performance vs. Big-3 Peers & S&P 500 (Nov 2024 = 100)", fontsize=10.5, fontweight="bold", color=DARK_BLUE, pad=10)
    ax.set_ylabel("Indexed Price (Nov 27, 2024 = 100)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white", framealpha=0.9)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes (2024-11-27 to 2026-11-27); CAH Form 8-K (2026-10-01).")
    index_entries.append(("chart_01_stock_price_performance.png", "Figure 1: 2-Year Indexed Stock Performance (CAH vs. MCK, COR, S&P 500)", "Page 1 Tearsheet"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth Trajectory (FY23A–FY31E)
    # -------------------------------------------------------------------------
    rev_b = [v / 1000.0 for v in row_vals(ws_is, 6, ann_cols_is)]
    rev_g = [None] + [(rev_b[i] / rev_b[i-1] - 1) * 100 for i in range(1, len(rev_b))]
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    colors = [NAVY]*4 + [LIGHT_BLUE]*5
    bars = ax1.bar(ann_yrs_is, rev_b, color=colors, width=0.58, edgecolor="white", zorder=3)
    for b, val in zip(bars, rev_b):
        ax1.text(b.get_x() + b.get_width()/2, val + 5, f"${val:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_BLUE)
    ax1.set_ylabel("Consolidated Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=DARK_BLUE)
    ax1.set_ylim(0, max(rev_b) * 1.22)
    ax1.axvline(3.5, color=CORAL, ls="--", lw=1.0)
    ax1.text(3.55, max(rev_b)*1.12, "Forecast [ASSUMPTION] →", fontsize=8, color=CORAL, fontweight="bold")

    ax2 = ax1.twinx()
    ax2.plot(ann_yrs_is[1:], rev_g[1:], color=CORAL, marker="o", lw=2.0, markersize=5, label="YoY Revenue Growth %")
    ax2.axhline(0, color="#AAAAAA", lw=0.6)
    for x, g in zip(ann_yrs_is[1:], rev_g[1:]):
        ax2.text(x, g + 1.0, f"{g:+.1f}%", ha="center", va="bottom", fontsize=7.8, color=CORAL, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=CORAL)
    ax2.set_ylim(-6, 22)
    ax2.grid(False)
    ax1.set_title("Consolidated Revenue ($B) & YoY Growth Trajectory (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_02_revenue_and_growth.png", "CAH FY2026 Form 10-K (2026-08-11), SEC XBRL, and internal Base Case draft estimates [ASSUMPTION].")
    index_entries.append(("chart_02_revenue_and_growth.png", "Consolidated Revenue ($B) & YoY Growth (FY23A–FY31E)", "Financial Analysis"))

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY ⭐): Revenue by Reportable Segment (Stacked Area)
    # -------------------------------------------------------------------------
    pharma_b = [v / 1000.0 for v in row_vals(ws_rev, 7, ann_cols_rev)]
    gmpd_b = [v / 1000.0 for v in row_vals(ws_rev, 9, ann_cols_rev)]
    other_b = [v / 1000.0 for v in row_vals(ws_rev, 14, ann_cols_rev)]
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(ann_yrs_rev))
    ax.stackplot(x, pharma_b, gmpd_b, other_b,
                 labels=["Pharmaceutical & Specialty Solutions (~92%)", "Global Medical Products & Distribution (~5%)", "Other: NPHS, at-Home & OptiFreight (~3%→3.5%)"],
                 colors=[NAVY, LIGHT_BLUE, TEAL], alpha=0.92)
    ax.axvline(2.5, color=CORAL, ls="--", lw=1.1)
    ax.text(2.58, 305, "Forecast [ASSUMPTION] →", fontsize=8.5, color=CORAL, fontweight="bold")
    totals = [p + g + o for p, g, o in zip(pharma_b, gmpd_b, other_b)]
    for i in [0, 2, 3, 7]:
        ax.text(i, totals[i] + 5, f"${totals[i]:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_rev, fontsize=9)
    ax.set_ylabel("Segment Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 365)
    ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    ax.set_title("Revenue by Reportable Segment — Stacked Area (FY2024A–FY2031E)", fontsize=11, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_03_revenue_by_segment_stacked_area.png", "CAH FY2026 Form 10-K Note 13 (2026-08-11) and internal Base Case draft estimates [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_segment_stacked_area.png", "[CORE PRIORITY] Revenue by Reportable Segment — Stacked Area (FY24A–FY31E)", "Financial Analysis"))

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY ⭐): Revenue by Geography (Stacked Bar — US vs. International)
    # -------------------------------------------------------------------------
    us_b = [v / 1000.0 for v in row_vals(ws_rev, 39, ann_cols_rev)]
    intl_b = [v / 1000.0 for v in row_vals(ws_rev, 40, ann_cols_rev)]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ann_yrs_rev))
    ax.bar(x, us_b, color=NAVY, width=0.58, label="United States (~99.3% of Segment Revenue)")
    ax.bar(x, intl_b, bottom=us_b, color=GOLD, width=0.58, label="International (~0.7% of Segment Revenue)")
    for i, (u, it) in enumerate(zip(us_b, intl_b)):
        ax.text(i, u + it + 4, f"${u+it:.1f}B\n(Int'l ${it:.2f}B)", ha="center", va="bottom", fontsize=7.5, color=DARK_BLUE, fontweight="bold")
    ax.axvline(2.5, color=CORAL, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_rev, fontsize=9)
    ax.set_ylabel("Segment Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 380)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    ax.set_title("Revenue by Geographic Region — U.S. vs. International (FY2024A–FY2031E)", fontsize=11, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "CAH FY2026 Form 10-K Note 13 (2026-08-11) and internal Base Case draft estimates [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "[CORE PRIORITY] Revenue by Geography — Stacked Bar (FY24A–FY31E)", "Financial Analysis"))

    # -------------------------------------------------------------------------
    # CHART 05: Segment Profit Dollar Mix & Transformation (Pharma vs. GMPD vs. Other)
    # -------------------------------------------------------------------------
    sp_ph = row_vals(ws_rev, 28, ann_cols_rev)
    sp_gm = row_vals(ws_rev, 30, ann_cols_rev)
    sp_ot = row_vals(ws_rev, 32, ann_cols_rev)
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(ann_yrs_rev))
    ax.bar(x, sp_ph, color=NAVY, width=0.58, label="Pharma & Specialty Solutions")
    ax.bar(x, sp_gm, bottom=sp_ph, color=GOLD, width=0.58, label="GMPD (FY26A incl. $100M IEEPA refund)")
    bot_ot = [p + g for p, g in zip(sp_ph, sp_gm)]
    ax.bar(x, sp_ot, bottom=bot_ot, color=TEAL, width=0.58, label="Other: NPHS, at-Home & OptiFreight (10.4%→12.0% margin)")
    for i, (p, g, o) in enumerate(zip(sp_ph, sp_gm, sp_ot)):
        tot = p + g + o
        ax.text(i, tot + 70, f"${tot:,.0f}M\n(Other {o/tot:.0%})", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=DARK_BLUE)
    ax.axvline(2.5, color=CORAL, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_rev)
    ax.set_ylabel("Segment Profit ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 6800)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
    ax.set_title("Total Segment Profit Dollar Expansion & Mix Shift Toward 'Other' Crown Jewels (FY24A–FY31E)", fontsize=10.5, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_05_segment_profit_mix.png", "CAH FY2026 Form 10-K Note 13 (2026-08-11), Q1 FY27 8-K, and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_05_segment_profit_mix.png", "Segment Profit Dollar Mix & Transformation (FY24A–FY31E)", "Investment Thesis / Financial Analysis"))

    # -------------------------------------------------------------------------
    # CHART 06: "Other" Operating Segments Disaggregated Growth (NPHS, at-Home, OptiFreight)
    # -------------------------------------------------------------------------
    nphs = row_vals(ws_rev, 11, ann_cols_rev)
    athome = row_vals(ws_rev, 12, ann_cols_rev)
    opti = row_vals(ws_rev, 13, ann_cols_rev)
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ann_yrs_rev))
    ax.bar(x, athome, color=MED_BLUE, width=0.58, label="at-Home Solutions (Edgepark / ADSG / Strive / AdaptHealth)")
    ax.bar(x, nphs, bottom=athome, color=TEAL, width=0.58, label="Nuclear & Precision Health Solutions (NPHS Theranostics)")
    ax.bar(x, opti, bottom=[a+n for a, n in zip(athome, nphs)], color=GOLD, width=0.58, label="OptiFreight Logistics")
    for i, (a, n, o) in enumerate(zip(athome, nphs, opti)):
        tot = a + n + o
        ax.text(i, tot + 180, f"${tot:,.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_BLUE)
    ax.axvline(2.5, color=CORAL, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_rev)
    ax.set_ylabel("Other Segments Revenue ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 13000)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
    ax.set_title("High-Growth 'Other' Operating Units Disaggregated Revenue (FY2024A–FY2031E)", fontsize=11, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_06_other_segments_growth.png", "CAH FY2026 Form 10-K Note 13 (2026-08-11) and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_06_other_segments_growth.png", "'Other' Growth Crown Jewels Revenue Disaggregation (FY24A–FY31E)", "Company Overview / Growth Drivers"))

    # -------------------------------------------------------------------------
    # CHART 07: Segment Margin Comparison Across Businesses (FY24A–FY31E)
    # -------------------------------------------------------------------------
    m_ph = [v * 100 for v in row_vals(ws_rev, 29, ann_cols_rev)]
    m_gm = [v * 100 for v in row_vals(ws_rev, 31, ann_cols_rev)]
    m_ot = [v * 100 for v in row_vals(ws_rev, 33, ann_cols_rev)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
    ax1.plot(ann_yrs_rev, m_ph, marker="o", color=NAVY, lw=2.2, label="Pharma & Specialty (%)")
    ax1.plot(ann_yrs_rev, m_gm, marker="s", color=GOLD, lw=2.2, label="GMPD (%)")
    ax1.axvline(2.5, color=CORAL, ls="--", lw=0.9)
    ax1.set_title("Pharma & GMPD Segment Margins (%)", fontsize=10, fontweight="bold", color=DARK_BLUE)
    ax1.set_ylabel("Segment Profit Margin (%)")
    ax1.tick_params(axis="x", rotation=45, labelsize=8)
    ax1.legend(loc="upper left", fontsize=8)
    ax1.set_ylim(0, 3.2)

    ax2.plot(ann_yrs_rev, m_ot, marker="D", color=TEAL, lw=2.4, label="Other (NPHS/at-Home/OptiFreight)")
    ax2.axvline(2.5, color=CORAL, ls="--", lw=0.9)
    for i in [0, 2, 3, 7]:
        ax2.text(i, m_ot[i] + 0.25, f"{m_ot[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax2.set_title("'Other' High-Margin Growth Segments (%)", fontsize=10, fontweight="bold", color=DARK_BLUE)
    ax2.set_ylabel("Segment Profit Margin (%)")
    ax2.tick_params(axis="x", rotation=45, labelsize=8)
    ax2.legend(loc="upper left", fontsize=8)
    ax2.set_ylim(8.0, 13.5)
    fig.suptitle("Segment Operating Margin Divergence & Expansion Trajectory (FY2024A–FY2031E)", fontsize=11, fontweight="bold", color=DARK_BLUE, y=0.99)
    save_fig(fig, "chart_07_segment_margins.png", "CAH FY2026 Form 10-K Note 13 and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_07_segment_margins.png", "Segment Profit Margin Trajectory Across All 3 Segments (FY24A–FY31E)", "Financial Analysis"))

    # -------------------------------------------------------------------------
    # CHART 08: Consolidated Margin Progression (Gross, GAAP EBITDA, GAAP EBIT)
    # -------------------------------------------------------------------------
    gm_pct = [v * 100 for v in row_vals(ws_is, 10, ann_cols_is)]
    ebitda_pct = [v * 100 for v in row_vals(ws_is, 36, ann_cols_is)]
    ebit_pct = [v * 100 for v in row_vals(ws_is, 19, ann_cols_is)]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(ann_yrs_is, gm_pct, marker="o", color=NAVY, lw=2.4, label="GAAP Gross Margin %")
    ax.plot(ann_yrs_is, ebitda_pct, marker="s", color=TEAL, lw=2.2, label="GAAP EBITDA Margin % (SBC Expensed)")
    ax.plot(ann_yrs_is, ebit_pct, marker="^", color=CORAL, lw=2.2, label="GAAP Operating (EBIT) Margin %")
    ax.axvline(3.5, color="#888888", ls="--", lw=1.0)
    for i in [0, 3, 4, 8]:
        ax.text(i, gm_pct[i] + 0.12, f"{gm_pct[i]:.2f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, ebit_pct[i] - 0.25, f"{ebit_pct[i]:.2f}%", ha="center", fontsize=8, fontweight="bold", color=CORAL)
    ax.set_ylabel("Margin (% of Consolidated Revenue)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 4.8)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    ax.set_title("Consolidated GAAP Profitability Margin Expansion (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_08_margin_progression.png", "CAH FY2026 Form 10-K (2026-08-11) and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_08_margin_progression.png", "Consolidated GAAP Gross, EBITDA & EBIT Margin Expansion (FY23A–FY31E)", "Financial Analysis"))

    # -------------------------------------------------------------------------
    # CHART 09: GAAP vs. Non-GAAP Diluted EPS Bridge & Trajectory (Explicit Separation!)
    # -------------------------------------------------------------------------
    gaap_eps = row_vals(ws_is, 31, ann_cols_is)
    ng_eps = row_vals(ws_is, 40, ann_cols_is)
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ann_yrs_is))
    w = 0.36
    b1 = ax.bar(x - w/2, gaap_eps, width=w, color=NAVY, label="GAAP Diluted EPS ($/sh)")
    b2 = ax.bar(x + w/2, ng_eps, width=w, color=LIGHT_BLUE, label="Non-GAAP Diluted EPS (Management Guidance Basis)")
    for i in range(len(x)):
        ax.text(x[i] - w/2, gaap_eps[i] + 0.3, f"${gaap_eps[i]:.2f}", ha="center", va="bottom", fontsize=7.2, color=DARK_BLUE, fontweight="bold")
        ax.text(x[i] + w/2, ng_eps[i] + 0.3, f"${ng_eps[i]:.2f}", ha="center", va="bottom", fontsize=7.2, color=MED_BLUE, fontweight="bold")
    ax.axvline(3.5, color=CORAL, ls="--", lw=1.0)
    ax.annotate("FY27 Raised Guidance:\n$12.80–$13.00 (Base $12.94)", xy=(4 + w/2, ng_eps[4]), xytext=(2.2, 17.5),
                fontsize=8, fontweight="bold", color=NAVY, arrowprops=dict(arrowstyle="->", color=NAVY),
                bbox=dict(boxstyle="round,pad=0.3", fc="#EEF4FA", ec=NAVY, lw=0.7))
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_is)
    ax.set_ylabel("Diluted EPS ($ per share)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 24.5)
    ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    ax.set_title("GAAP vs. Non-GAAP Diluted EPS Trajectory (Explicit Reconciliation; FY2023A–FY2031E)", fontsize=10.8, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_09_gaap_vs_nongaap_eps.png", "CAH FY2026 10-K, Q1 FY2027 8-K (2026-11-05), and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_09_gaap_vs_nongaap_eps.png", "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY23A–FY31E)", "Financial Analysis"))

    # -------------------------------------------------------------------------
    # CHART 10: Specialty M&A Capital Deployment Timeline ($7.4B+ FY24–FY27E)
    # -------------------------------------------------------------------------
    deals = [
        ("Specialty Networks\n(Mar 2024)", 1200, NAVY),
        ("ION Oncology\n(Dec 2024)", 1100, NAVY),
        ("GI Alliance 73%\n(Jan 2025)", 2800, MED_BLUE),
        ("ADSG Diabetes\n(Apr 2025)", 1000, TEAL),
        ("Urology America\n(May 2025)", 381, MED_BLUE),
        ("Solaris Health*\n(Nov 2025)", 1900, MED_BLUE),
        ("Strive + AdaptHealth\n(Q1–Q3 FY27E)", 384, TEAL),
    ]
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    labels = [d[0] for d in deals]
    vals = [d[1] for d in deals]
    cols = [d[2] for d in deals]
    bars = ax.bar(labels, vals, color=cols, width=0.58)
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width()/2, v + 55, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_BLUE)
    ax.set_ylabel("Cash Purchase Price ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 3300)
    ax.tick_params(axis="x", labelsize=8)
    from matplotlib.patches import Patch
    ax.legend(handles=[
        Patch(facecolor=NAVY, label="Specialty GPO / Oncology MSO"),
        Patch(facecolor=MED_BLUE, label="The Specialty Alliance (GI & Urology MSOs)"),
        Patch(facecolor=TEAL, label="at-Home Solutions (Diabetes & Urology DME)"),
    ], loc="upper right", fontsize=8.2, frameon=True, facecolor="white")
    ax.set_title("Strategic M&A Capital Deployment: ~$8.8B Cash Deployed Across Specialty & at-Home (FY24–FY27E)", fontsize=10.3, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_10_ma_capital_deployment.png", "CAH FY2026 Form 10-K Note 2, Q1 FY2027 10-Q, AdaptHealth 8-K (2026-07-20). *Solaris excl. ~$500M Specialty Alliance rollover units.")
    index_entries.append(("chart_10_ma_capital_deployment.png", "Strategic M&A Capital Deployment Across Specialty & at-Home (FY24–FY27E)", "Company History / Strategy"))

    # -------------------------------------------------------------------------
    # CHART 11: Customer & GPO Revenue Concentration (FY2026A — 10-K Item 1)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.0))
    ax1.pie([28, 15, 57], labels=["CVS Health\n(28% — Locked to 2032)", "Next 4 Largest\nCustomers (15%)", "All Other Customers\n(57%)"],
            colors=[NAVY, LIGHT_BLUE, LIGHT_GREY], autopct="%1.0f%%", startangle=140,
            textprops={"fontsize": 8.3, "fontweight": "bold"})
    ax1.set_title("FY2026 Revenue by Top Customers", fontsize=10, fontweight="bold", color=DARK_BLUE)

    ax2.pie([29, 71], labels=["Vizient & Premier\nGPO Members (29%)", "Non-Vizient/Premier\nChannels (71%)"],
            colors=[TEAL, PALE_BLUE], autopct="%1.0f%%", startangle=140,
            textprops={"fontsize": 8.3, "fontweight": "bold"})
    ax2.set_title("FY2026 Revenue via Top 2 Hospital GPOs", fontsize=10, fontweight="bold", color=DARK_BLUE)
    fig.suptitle("Customer & GPO Revenue Concentration Profile (FY2026A; CVS Extended to June 2032)", fontsize=10.8, fontweight="bold", color=DARK_BLUE, y=0.98)
    save_fig(fig, "chart_11_customer_gpo_concentration.png", "CAH FY2026 Form 10-K Item 1 (p. 27, filed 2026-08-11) & Form 8-K CVS LOI (2026-10-01).")
    index_entries.append(("chart_11_customer_gpo_concentration.png", "Customer & Hospital GPO Revenue Concentration (FY2026A)", "Customers & Go-to-Market"))

    # -------------------------------------------------------------------------
    # CHART 12: Cash Flow Generation — GAAP CFO, GAAP FCF & Non-GAAP Adjusted FCF
    # -------------------------------------------------------------------------
    cfo = row_vals(ws_cf, 14, ann_cols_is)
    gfcf = row_vals(ws_cf, 33, ann_cols_is)
    afcf = row_vals(ws_cf, 34, ann_cols_is)
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ann_yrs_is))
    w = 0.27
    ax.bar(x - w, cfo, width=w, color=NAVY, label="GAAP Operating Cash Flow (CFO)")
    ax.bar(x, gfcf, width=w, color=MED_BLUE, label="GAAP Levered FCF (CFO - CapEx)")
    ax.bar(x + w, afcf, width=w, color=TEAL, label="Non-GAAP Adjusted FCF (Excl. Opioid & Spec. Units)")
    for i in [3, 4, 8]:
        ax.text(x[i] + w, afcf[i] + 100, f"${afcf[i]:,.0f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.axvline(3.5, color=CORAL, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_is)
    ax.set_ylabel("Cash Flow ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 6200)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
    ax.set_title("Operating Cash Flow & Free Cash Flow Generation (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_12_cash_flow_fcf.png", "CAH FY2026 10-K, FY2026 8-K Schedule 6, and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_12_cash_flow_fcf.png", "GAAP CFO, GAAP FCF & Non-GAAP Adjusted FCF (FY23A–FY31E)", "Financial Analysis"))

    # -------------------------------------------------------------------------
    # CHART 13: Structural Negative Working Capital Float (AP vs. AR + Inventory)
    # -------------------------------------------------------------------------
    ar = [v / 1000.0 for v in row_vals(ws_bs, 8, ann_cols_is)]
    inv = [v / 1000.0 for v in row_vals(ws_bs, 9, ann_cols_is)]
    ap = [v / 1000.0 for v in row_vals(ws_bs, 19, ann_cols_is)]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ann_yrs_is))
    w = 0.36
    ax.bar(x - w/2, ar, width=w, color=LIGHT_BLUE, label="Trade Receivables (DSO ~19.8d)")
    ax.bar(x - w/2, inv, bottom=ar, width=w, color=GOLD, label="Inventories (DIO ~25.8d)")
    ax.bar(x + w/2, ap, width=w, color=NAVY, label="Accounts Payable (DPO ~57.0d — Supplier Float)")
    for i in [0, 3, 8]:
        flt = ap[i] - (ar[i] + inv[i])
        ax.text(x[i] + w/2, ap[i] + 1.0, f"${ap[i]:.1f}B\n(+${flt:.1f}B float)", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=DARK_BLUE)
    ax.axvline(3.5, color=CORAL, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_is)
    ax.set_ylabel("Balance Sheet Working Capital ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 62)
    ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    ax.set_title("Structural Negative Working Capital Advantage: Accounts Payable vs. AR + Inventory (FY23A–FY31E)", fontsize=10.2, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_13_working_capital_float.png", "CAH FY2026 Form 10-K Balance Sheets and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_13_working_capital_float.png", "Structural Working Capital Float: AP vs. AR + Inventory (FY23A–FY31E)", "Financial Analysis / Balance Sheet"))

    # -------------------------------------------------------------------------
    # CHART 14: Capital Allocation & Shareholder Returns (Buybacks, Dividends, CapEx, Debt)
    # -------------------------------------------------------------------------
    buybacks = [-v for v in row_vals(ws_cf, 22, ann_cols_is)]
    divs = [-v for v in row_vals(ws_cf, 23, ann_cols_is)]
    capex_v = [-v for v in row_vals(ws_cf, 16, ann_cols_is)]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ann_yrs_is))
    ax.bar(x, buybacks, color=NAVY, width=0.58, label="Share Repurchases ($6.4B Auth. as of Aug 2026)")
    ax.bar(x, divs, bottom=buybacks, color=TEAL, width=0.58, label="Common Dividends (Dividend Aristocrat)")
    ax.bar(x, capex_v, bottom=[b+d for b, d in zip(buybacks, divs)], color=GOLD, width=0.58, label="Capital Expenditures (DC Automation & IT)")
    for i, (b, d, c) in enumerate(zip(buybacks, divs, capex_v)):
        ax.text(i, b + d + c + 60, f"${b+d+c:,.0f}M", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_BLUE)
    ax.axvline(3.5, color=CORAL, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_is)
    ax.set_ylabel("Capital Deployed ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 3600)
    ax.legend(loc="upper left", fontsize=8.3, frameon=True, facecolor="white")
    ax.set_title("Organic Capital Allocation: Share Repurchases, Dividends & CapEx (FY2023A–FY2031E)", fontsize=10.8, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_14_capital_allocation.png", "CAH FY2026 Form 10-K, Q1 FY2027 10-Q, and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_14_capital_allocation.png", "Capital Allocation: Buybacks, Dividends & CapEx (FY23A–FY31E)", "Financial Analysis / Capital Allocation"))

    # -------------------------------------------------------------------------
    # CHART 15: Balance Sheet Deleveraging & Opioid Settlement Liability Run-Off (FY23A–FY31E)
    # -------------------------------------------------------------------------
    gdebt = row_vals(ws_bs, 36, ann_cols_is)
    cash_v = row_vals(ws_bs, 7, ann_cols_is)
    ndebt = row_vals(ws_bs, 37, ann_cols_is)
    opioid_b = row_vals(ws_bs, 41, ann_cols_is)
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(ann_yrs_is))
    ax.plot(x, [v/1000 for v in gdebt], marker="o", color=NAVY, lw=2.3, label="Total Gross Financial Debt ($B)")
    ax.plot(x, [v/1000 for v in cash_v], marker="s", color=TEAL, lw=2.2, label="Cash & Equivalents ($B)")
    ax.plot(x, [v/1000 for v in ndebt], marker="^", color=CORAL, lw=2.2, ls="--", label="Net Financial Debt ($B)")
    ax.plot(x, [v/1000 for v in opioid_b], marker="D", color=GOLD, lw=2.0, ls="-.", label="Accrued Opioid Liability (Undiscounted, $B)")
    ax.axhline(0, color="#666666", lw=0.8)
    ax.axvline(3.5, color="#888888", ls="--", lw=0.9)
    ax.set_xticks(x)
    ax.set_xticklabels(ann_yrs_is)
    ax.set_ylabel("Balance Sheet Value ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(-6.5, 14.5)
    ax.legend(loc="upper left", fontsize=8.0, frameon=True, facecolor="white", ncol=2)
    ax.set_title("Balance Sheet Deleveraging Trajectory & Opioid Settlement Accrual Run-Off (FY23A–FY31E)", fontsize=10.3, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_15_deleveraging_opioid_runoff.png", "CAH FY2026 Form 10-K Note 6 & Note 7, Q1 FY2027 10-Q, and internal Base Case estimates [ASSUMPTION].")
    index_entries.append(("chart_15_deleveraging_opioid_runoff.png", "Balance Sheet Deleveraging & Opioid Accrual Run-Off (FY23A–FY31E)", "Balance Sheet & Risk"))

    # -------------------------------------------------------------------------
    # CHART 16: Debt Maturity Profile (FY2026 Form 10-K Note 6)
    # -------------------------------------------------------------------------
    mat_yrs = ["FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "Thereafter\n(2032–2054)"]
    mat_vals = [1882, 741, 678, 771, 611, 4203]
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    bars = ax.bar(mat_yrs, mat_vals, color=[CORAL, MED_BLUE, MED_BLUE, MED_BLUE, MED_BLUE, NAVY], width=0.55)
    for b, v in zip(bars, mat_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 90, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_BLUE)
    ax.set_ylabel("Scheduled Principal Maturities ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 4900)
    ax.set_title("Debt Maturity Schedule as of June 30, 2026 (Total $8,886M; $4.0B 5Y Revolver + $5.26B Q1 Cash)", fontsize=10.2, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_16_debt_maturity_profile.png", "CAH FY2026 Form 10-K Note 6 (filed 2026-08-11) & Q1 FY2027 Form 10-Q (2026-11-05).")
    index_entries.append(("chart_16_debt_maturity_profile.png", "Long-Term Debt Maturity Schedule (FY2027–2054)", "Balance Sheet & Liquidity"))

    # -------------------------------------------------------------------------
    # CHART 17: Bear / Base / Bull Scenario Comparison (Blended & DCF Values + FY31E Revenue/EBIT)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.2))
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    blended_v = [ws_val["F36"].value, ws_val["F37"].value, ws_val["F38"].value]
    dcf_v = [ws_val["E36"].value, ws_val["E37"].value, ws_val["E38"].value]
    x = np.arange(3)
    w = 0.35
    ax1.bar(x - w/2, blended_v, width=w, color=[CORAL, NAVY, TEAL], label="Blended Target ($/sh)")
    ax1.bar(x + w/2, dcf_v, width=w, color=PALE_BLUE, edgecolor=NAVY, label="DCF Perpetuity ($/sh)")
    ax1.axhline(282.86, color=RED, ls="--", lw=1.2, label="Current Price ($282.86)")
    for i in range(3):
        ax1.text(x[i] - w/2, blended_v[i] + 8, f"${blended_v[i]:.0f}", ha="center", fontsize=8.3, fontweight="bold", color=DARK_BLUE)
        ax1.text(x[i] + w/2, dcf_v[i] + 8, f"${dcf_v[i]:.0f}", ha="center", fontsize=8.0, color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(sc_names, fontsize=8.5)
    ax1.set_ylabel("Implied Share Price ($/sh)")
    ax1.set_ylim(0, 560)
    ax1.legend(loc="upper left", fontsize=7.5)
    ax1.set_title("Implied Equity Value by Scenario", fontsize=10, fontweight="bold", color=DARK_BLUE)

    cagrs = [ws_val["C36"].value*100, ws_val["C37"].value*100, ws_val["C38"].value*100]
    ebitms = [ws_val["D36"].value*100, ws_val["D37"].value*100, ws_val["D38"].value*100]
    ax2.bar(x - w/2, cagrs, width=w, color=MED_BLUE, label="FY26–31E Rev CAGR (%)")
    ax2.bar(x + w/2, ebitms, width=w, color=GOLD, label="FY31E GAAP EBIT Margin (%)")
    for i in range(3):
        ax2.text(x[i] - w/2, cagrs[i] + 0.15, f"{cagrs[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax2.text(x[i] + w/2, ebitms[i] + 0.15, f"{ebitms[i]:.2f}%", ha="center", fontsize=8.2, fontweight="bold", color="#9C6500")
    ax2.set_xticks(x)
    ax2.set_xticklabels(sc_names, fontsize=8.5)
    ax2.set_ylabel("Rate / Margin (%)")
    ax2.set_ylim(0, 8.0)
    ax2.legend(loc="upper left", fontsize=7.5)
    ax2.set_title("Operating Growth & Margin Assumptions", fontsize=10, fontweight="bold", color=DARK_BLUE)
    fig.suptitle("Bear / Base / Bull Scenario Valuation & Fundamental Comparison (Prob.-Wtd EV: $284.03)", fontsize=10.5, fontweight="bold", color=DARK_BLUE, y=0.99)
    save_fig(fig, "chart_17_scenario_comparison.png", "Internal draft financial model (CAH_Financial_Model_2026-11-30.xlsx, Scenarios & Valuation Summary) [ASSUMPTION].")
    index_entries.append(("chart_17_scenario_comparison.png", "Bear / Base / Bull Scenario Comparison & Probability-Weighted Value", "Scenario Analysis"))

    # -------------------------------------------------------------------------
    # CHART 18: Peer Trading Multiples Comparison (EV/EBITDA & Forward P/E)
    # -------------------------------------------------------------------------
    p_tkrs = [ws_comp.cell(r, 2).value for r in range(6, 14)] + ["CAH*"]
    p_evebitda = [ws_comp.cell(r, 12).value for r in range(6, 14)] + [ws_val["G10"].value / ws_is["H35"].value] # CAH FY27E GAAP EV/EBITDA 16.9x
    p_fpe = [ws_comp.cell(r, 13).value for r in range(6, 14)] + [ws_comp.cell(15, 13).value]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.5, 4.3))
    c_bar = [LIGHT_BLUE]*8 + [NAVY]
    ax1.barh(p_tkrs[::-1], p_evebitda[::-1], color=c_bar[::-1])
    ax1.axvline(ws_comp["L19"].value, color=CORAL, ls="--", lw=1.2, label=f"Peer Median ({ws_comp['L19'].value:.1f}x)")
    for i, v in enumerate(p_evebitda[::-1]):
        ax1.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=DARK_BLUE)
    ax1.set_xlim(0, 24)
    ax1.set_title("EV / EBITDA (Peers LTM; CAH* FY27E GAAP)", fontsize=9.5, fontweight="bold", color=DARK_BLUE)
    ax1.legend(loc="lower right", fontsize=7.8)

    ax2.barh(p_tkrs[::-1], p_fpe[::-1], color=c_bar[::-1])
    ax2.axvline(ws_comp["M22"].value, color=TEAL, ls="--", lw=1.2, label=f"Big-3 Avg ({ws_comp['M22'].value:.1f}x)")
    for i, v in enumerate(p_fpe[::-1]):
        ax2.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=DARK_BLUE)
    ax2.set_xlim(0, 31)
    ax2.set_title("Forward P/E (Peers NTM; CAH* FY27E Non-GAAP)", fontsize=9.5, fontweight="bold", color=DARK_BLUE)
    ax2.legend(loc="lower right", fontsize=7.8)
    fig.suptitle("Peer Valuation Multiples Benchmarking: Pharma Distribution & Medical Supply Peers", fontsize=10.8, fontweight="bold", color=DARK_BLUE, y=0.99)
    save_fig(fig, "chart_18_peer_multiples_comparison.png", "Yahoo Finance (yfinance) as of 2026-11-27 close; CAH* from internal draft model (FY27E GAAP EBITDA & Non-GAAP EPS).")
    index_entries.append(("chart_18_peer_multiples_comparison.png", "Peer Valuation Multiples Benchmarking (EV/EBITDA & Forward P/E)", "Valuation Analysis / Comps"))

    # -------------------------------------------------------------------------
    # CHART 19: Sum-of-the-Parts (SOTP) Enterprise-to-Equity Value Waterfall
    # -------------------------------------------------------------------------
    wf_labels = ["Pharma &\nSpecialty", "GMPD\nSegment", "Other\n(NPHS/Home)", "Unalloc.\nCorp Drag", "Total SOTP\nEV", "Net Fin.\nDebt & NCI", "Opioid PV &\nSpec. Units", "SOTP Equity\nValue"]
    v_ph = ws_val["G15"].value / 1000.0
    v_gm = ws_val["G16"].value / 1000.0
    v_ot = ws_val["G17"].value / 1000.0
    v_co = ws_val["G18"].value / 1000.0
    v_ev = ws_val["G19"].value / 1000.0
    v_nd = -(ws_dcf["C13"].value + ws_dcf["C15"].value - ws_dcf["C16"].value) / 1000.0
    v_op = -(ws_dcf["G18"].value + ws_dcf["G19"].value) / 1000.0
    v_eq = v_ev + v_nd + v_op

    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    bottoms = [0, v_ph, v_ph+v_gm, v_ph+v_gm+v_ot+v_co, 0, v_ev+v_nd, v_ev+v_nd+v_op, 0]
    heights = [v_ph, v_gm, v_ot, abs(v_co), v_ev, abs(v_nd), abs(v_op), v_eq]
    wcols = [NAVY, GOLD, TEAL, RED, MED_BLUE, CORAL, RED, DARK_BLUE]
    bars = ax.bar(wf_labels, heights, bottom=bottoms, color=wcols, width=0.58)
    raw_lbls = [f"+${v_ph:.1f}B", f"+${v_gm:.1f}B", f"+${v_ot:.1f}B", f"-${abs(v_co):.1f}B", f"${v_ev:.1f}B", f"-${abs(v_nd):.1f}B", f"-${abs(v_op):.1f}B", f"${v_eq:.1f}B\n(${ws_val['G21'].value:.2f}/sh)"]
    for b, bot, h, txt in zip(bars, bottoms, heights, raw_lbls):
        ax.text(b.get_x() + b.get_width()/2, bot + h + 1.2, txt, ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=DARK_BLUE)
    ax.set_ylabel("Value ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 88)
    ax.tick_params(axis="x", labelsize=8)
    ax.set_title("Sum-of-the-Parts (SOTP) Valuation Bridge — Including Opioid PV & Specialty Units ($283.49/sh)", fontsize=10.3, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_19_sotp_waterfall.png", "Internal draft model (CAH_Financial_Model_2026-11-30.xlsx, Valuation Summary & DCF tabs) [ASSUMPTION].")
    index_entries.append(("chart_19_sotp_waterfall.png", "Sum-of-the-Parts (SOTP) Valuation Waterfall ($283.49/sh)", "Valuation Analysis / SOTP"))

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY ⭐): DCF Sensitivity 2-Way Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    w_labels = [f"{ws_dcf.cell(r, 1).value:.2%}" for r in range(62, 67)]
    g_labels = [f"{ws_dcf.cell(61, c).value:.2%}" for c in range(2, 7)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(62, 67)])
    fig, ax = plt.subplots(figsize=(7.6, 4.6))
    sns.heatmap(mat, annot=True, fmt=".2f", cmap="RdYlGn", center=282.86,
                xticklabels=g_labels, yticklabels=w_labels, ax=ax,
                linewidths=0.8, linecolor="white", cbar_kws={"label": "Implied Share Price ($/sh)"},
                annot_kws={"size": 9.5, "weight": "bold"})
    # Format cell annotations with '$' prefix
    for t in ax.texts:
        t.set_text("$" + t.get_text())
    # Highlight center cell (2,2) with bold navy border
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=DARK_BLUE, lw=3.0))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10, fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", labelpad=8)
    ax.set_title("DCF Perpetuity Implied Share Price Sensitivity: WACC vs. Terminal Growth (Base Center = $305.99)", fontsize=10.3, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft model (CAH_Financial_Model_2026-11-30.xlsx, DCF tab). Color centered on $282.86 spot price [ASSUMPTION].")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "[CORE PRIORITY] DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth g)", "Valuation Analysis / DCF"))

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY ⭐): Valuation Football Field (Horizontal Range Bar)
    # -------------------------------------------------------------------------
    ff_rows = [
        ("DCF Perpetuity Growth\n(40% Weight; ±50bps WACC/g)", ws_val["B26"].value, ws_val["C26"].value, ws_val["D26"].value, NAVY),
        ("DCF Exit Multiple (EOY)\n(20% Weight; 12.5x–14.5x)", ws_val["B27"].value, ws_val["C27"].value, ws_val["D27"].value, MED_BLUE),
        ("Trading Comps (50/50)\n(25% Weight; Big-3 Band)", ws_val["B28"].value, ws_val["C28"].value, ws_val["D28"].value, TEAL),
        ("Sum-of-the-Parts (SOTP)\n(15% Weight; 3 Segments)", ws_val["B29"].value, ws_val["C29"].value, ws_val["D29"].value, GOLD),
        ("52-Week Trading Range\n(0% Weight; Market Ref.)", ws_val["B30"].value, ws_val["C30"].value, ws_val["D30"].value, GREY),
        ("BLENDED 12M TARGET\n(100% Weighted Range)", ws_val["B31"].value, ws_val["C31"].value, ws_val["D31"].value, DARK_BLUE),
    ]
    fig, ax = plt.subplots(figsize=(8.4, 4.8))
    y_pos = np.arange(len(ff_rows))[::-1]
    for y, (lbl, lo, ba, hi, col) in zip(y_pos, ff_rows):
        ax.barh(y, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor="white")
        ax.plot(ba, y, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lo - 4, y, f"${lo:.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color=DARK_BLUE)
        ax.text(hi + 4, y, f"${hi:.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color=DARK_BLUE)
        ax.text(ba, y + 0.31, f"${ba:.2f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#222222")

    ax.axvline(282.86, color=RED, ls="--", lw=1.6, label="Current Price: $282.86 (2026-11-27)")
    ax.axvline(282.00, color=NAVY, ls="-", lw=1.6, label="12M Price Target: $282.00 (HOLD, -0.3%)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.6, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($ per share)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(145, 420)
    ax.legend(loc="lower right", fontsize=8.3, frameon=True, facecolor="white")
    ax.set_title("Cardinal Health (NYSE: CAH) — Valuation Football Field & 12-Month Target Price ($282.00)", fontsize=10.8, fontweight="bold", color=DARK_BLUE, pad=10)
    save_fig(fig, "chart_32_valuation_football_field.png", "Internal draft model (CAH_Financial_Model_2026-11-30.xlsx, Valuation Summary) & yfinance (2026-11-27) [ASSUMPTION].")
    index_entries.append(("chart_32_valuation_football_field.png", "[CORE PRIORITY] Valuation Football Field ($282.00 Target vs. $282.86 Current)", "Valuation Summary"))

    # Write chart_index.txt
    lines = [
        "CARDINAL HEALTH, INC. (NYSE: CAH) — CHART INDEX (TASK 4)",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "Report Date: 2026-11-30 | Resolution: 300 DPI PNG | Font: Calibri",
        f"Total Charts Generated: {len(index_entries)} (Includes all 4 Core Priority Charts)",
        "=" * 88,
        "",
    ]
    for i, (fn, title, sec) in enumerate(index_entries, start=1):
        lines.append(f"{i:2d}. {fn:<46s} | {title} [{sec}]")
    lines += [
        "",
        "DISCLOSURE-DRIVEN OMISSIONS (No-Fabrication Compliance):",
        "- Customer cohort retention / SaaS ARR / LTV-CAC charts omitted: Cardinal Health is a B2B",
        "  healthcare wholesaler/MSO/DME distributor and does not report SaaS cohort metrics.",
        "- Private funding / VC valuation step-up chart omitted: CAH has been publicly traded since 1983.",
        "- Detailed product-line SKU pricing / hospital contract-level margin splits omitted: not",
        "  disclosed in primary FY2026 Form 10-K / Q1 FY2027 Form 10-Q filings.",
    ]
    (CHART_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(index_entries)} charts + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
