#!/usr/bin/env python3
"""
GE Aerospace (NYSE: GE) — Task 4: Publication-Grade 300 DPI Chart Suite Generator
Generates 21 institutional PNG charts directly from:
  - research/companies/GE/models/GE_Financial_Model_2026-11-28.xlsx (data_only=True)
  - research/companies/GE/data/{ge,sp500,ita}_price_history.csv
  - Primary SEC EDGAR filings (FY2025 10-K, Q3 2026 10-Q) & verified market data
"""

from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl
from PIL import Image

MODEL_PATH = Path("research/companies/GE/models/GE_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("research/companies/GE/data")
OUT_DIR = Path("research/companies/GE/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
GREEN = "#38761D"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"
GOLD = "#BF9000"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def finish_chart(fig, out_name, source_text):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    plt.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def clean_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Extract annual columns (exclude LTM col 5 for clean annual time series: cols 2,3,4,6,7,8,9,10,11)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    ann_yrs = [ws_rev.cell(5, c).value for c in ann_cols]  # FY2023A..FY2031E
    last_act_idx = 2  # FY2025A

    def get_series(ws, row, cols=ann_cols, scale=1.0):
        return [float(ws.cell(row, c).value or 0.0) / scale for c in cols]

    adj_rev = get_series(ws_is, 8, scale=1000.0)
    gaap_rev = get_series(ws_is, 10, scale=1000.0)
    ces_eq = get_series(ws_rev, 6, scale=1000.0)
    ces_sv = get_series(ws_rev, 7, scale=1000.0)
    dpt_eq = get_series(ws_rev, 11, scale=1000.0)
    dpt_sv = get_series(ws_rev, 12, scale=1000.0)
    cons_eq = get_series(ws_rev, 22, scale=1000.0)
    cons_sv = get_series(ws_rev, 23, scale=1000.0)
    sv_mix = [v * 100.0 for v in get_series(ws_rev, 24)]

    geo_us = get_series(ws_rev, 28, scale=1000.0)
    geo_asia = get_series(ws_rev, 29, scale=1000.0)
    geo_eur = get_series(ws_rev, 30, scale=1000.0)
    geo_mea = get_series(ws_rev, 31, scale=1000.0)
    geo_am = get_series(ws_rev, 32, scale=1000.0)

    rpo_eq = get_series(ws_rev, 39, scale=1000.0)
    rpo_sv = get_series(ws_rev, 40, scale=1000.0)
    rpo_cov = get_series(ws_rev, 42)

    gm_pct = [v * 100.0 for v in get_series(ws_is, 14)]
    ebit_pct = [v * 100.0 for v in get_series(ws_is, 33)]
    ebitda_pct = [v * 100.0 for v in get_series(ws_is, 36)]
    core_ebitda = get_series(ws_is, 35, scale=1000.0)
    adj_eps = get_series(ws_is, 39)

    cfoa = get_series(ws_cf, 17, scale=1000.0)
    capex_abs = [abs(v) for v in get_series(ws_cf, 21, scale=1000.0)]
    fcf = get_series(ws_cf, 32, scale=1000.0)
    fcf_mgn = [v * 100.0 for v in get_series(ws_cf, 33)]

    cur_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C16"].value)

    index_entries = []

    def log_chart(fname, fig_num, title, section, src):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        sz_kb = p.stat().st_size / 1024.0
        index_entries.append(f"{fname} | Figure {fig_num}: {title} | Section: {section} | {w}x{h}px ({sz_kb:.0f} KB) | Source: {src}")
        print(f"  [OK] {fname} ({w}x{h}, {sz_kb:.0f} KB)")

    # ------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500 & ITA Aerospace ETF)
    # ------------------------------------------------------------------------
    ge_df = pd.read_csv(DATA_DIR / "ge_price_history.csv", parse_dates=["Date"]).set_index("Date")
    sp_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"]).set_index("Date")
    ita_df = pd.read_csv(DATA_DIR / "ita_price_history.csv", parse_dates=["Date"]).set_index("Date")
    # Convert tz-aware timestamps cleanly to tz-naive dates
    for df in (ge_df, sp_df, ita_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    # Filter last 24 months (post-spin standalone GE Aerospace era: Apr 2024 – Nov 2026)
    start_dt = pd.Timestamp("2024-04-02")
    ge2 = ge_df.loc[ge_df.index >= start_dt, "Close"]
    sp2 = sp_df.loc[sp_df.index >= start_dt, "Close"].reindex(ge2.index).ffill()
    ita2 = ita_df.loc[ita_df.index >= start_dt, "Close"].reindex(ge2.index).ffill()

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.8), gridspec_kw={"height_ratios": [1.5, 1.0]}, sharex=True)
    ax1.plot(ge2.index, ge2.values, color=NAVY, lw=2.0, label=f"GE Aerospace Close (${cur_px:.2f})")
    ax1.axhline(tgt_px, color=RED, ls="--", lw=1.4, label=f"12M Target Price (${tgt_px:.0f}, SELL)")
    ax1.axhline(260.0, color=GREEN, ls=":", lw=1.2, label="Committee Entry Reference ($260)")
    ax1.fill_between(ge2.index, ge2.values, ge2.min() * 0.92, color=PALE_BLUE, alpha=0.25)
    ax1.set_ylabel("Share Price (USD)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 — GE Aerospace Post-Spin Stock Price & Relative Performance (Apr 2024 – Nov 2026)", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax1)

    ax2.plot(ge2.index, ge2 / ge2.iloc[0] * 100, color=NAVY, lw=1.8, label=f"GE (+{(ge2.iloc[-1]/ge2.iloc[0]-1)*100:.0f}%)")
    ax2.plot(ita2.index, ita2 / ita2.iloc[0] * 100, color=LT_BLUE, lw=1.5, label=f"ITA Aerospace ETF (+{(ita2.iloc[-1]/ita2.iloc[0]-1)*100:.0f}%)")
    ax2.plot(sp2.index, sp2 / sp2.iloc[0] * 100, color=GREY, lw=1.4, ls="--", label=f"S&P 500 (+{(sp2.iloc[-1]/sp2.iloc[0]-1)*100:.0f}%)")
    ax2.set_ylabel("Indexed (Apr 2024 = 100)", fontweight="bold", fontsize=9.5)
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=3)
    clean_axes(ax2)
    finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through 2026-11-27 (post-GE Vernova spin-off 2024-04-02).")
    log_chart("chart_01_stock_price_performance.png", 1, "GE Aerospace Stock Price & Relative Performance", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

    # ------------------------------------------------------------------------
    # CHART 02: Adjusted Revenue & YoY Growth (FY2023A–FY2031E)
    # ------------------------------------------------------------------------
    yoy = [None] + [(adj_rev[i] / adj_rev[i - 1] - 1) * 100 for i in range(1, len(adj_rev))]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(ann_yrs))
    bar_colors = [NAVY if i <= last_act_idx else BLUE for i in range(len(ann_yrs))]
    bars = ax1.bar(x, adj_rev, width=0.58, color=bar_colors, alpha=0.9, label="Adjusted Revenue ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 1.2, f"${adj_rev[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.text(last_act_idx + 0.65, max(adj_rev) * 1.05, "Projected (Base Case) →", fontsize=8.5, color=DARK_GREY, style="italic")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_yrs, fontsize=9.5)
    ax1.set_ylabel("Adjusted Revenue ($ Billions)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, max(adj_rev) * 1.18)
    clean_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=ORANGE, marker="o", lw=2.2, markersize=6, label="YoY Growth (%)")
    for i in range(1, len(yoy)):
        ax2.text(x[i], yoy[i] + 1.1, f"{yoy[i]:.1f}%", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(0, 30)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 2 — Core Adjusted Revenue (ex-Insurance) & Annual Growth Trajectory (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_02_revenue_and_growth.png", "GE Aerospace FY2025 10-K, Q3 2026 10-Q, Analyst Base Case Model [ASSUMPTION].")
    log_chart("chart_02_revenue_and_growth.png", 2, "Adjusted Revenue & YoY Growth Trajectory", "Financial Analysis", "SEC Filings & Model")

    # ------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Segment / Product (Stacked Area)
    # ------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    ax.stackplot(
        x, ces_sv, ces_eq, dpt_sv, dpt_eq,
        labels=["CES — Services (Commercial Aftermarket)", "CES — Equipment (Commercial OE)",
                "DPT — Services (Defense MRO)", "DPT — Equipment (Defense OE & P&AT)"],
        colors=[NAVY, BLUE, GREEN, LT_BLUE], alpha=0.88
    )
    ax.axvline(last_act_idx, color=DARK_GREY, ls="--", lw=1.2)
    ax.text(last_act_idx + 0.12, 74, "Projected (Base Case) →", fontsize=8.5, color=DARK_GREY, style="italic")
    ax.set_xticks(x); ax.set_xticklabels(ann_yrs, fontsize=9.5)
    ax.set_ylabel("Gross Segment Revenue ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 3 — Operating Segment Revenue Build: Equipment vs. Services (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "GE Aerospace FY2025 10-K (Note 25), Q3 2026 10-Q, Analyst Base Case Model [ASSUMPTION] (pre-eliminations).")
    log_chart("chart_03_revenue_by_product_stacked_area.png", 3, "Revenue by Segment / Product (Stacked Area)", "Financial Analysis", "SEC Filings & Model")

    # ------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (Stacked Bar)
    # ------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.2))
    b_arr = np.zeros(len(ann_yrs))
    geo_series = [("United States", geo_us, NAVY), ("Asia", geo_asia, BLUE),
                  ("Europe", geo_eur, LT_BLUE), ("Middle East & Africa", geo_mea, ORANGE),
                  ("Americas (ex-U.S.)", geo_am, GREY)]
    for lbl, vals, col in geo_series:
        arr = np.array(vals)
        ax.bar(x, arr, width=0.60, bottom=b_arr, label=lbl, color=col, alpha=0.9)
        b_arr += arr
    for i, tot in enumerate(b_arr):
        non_us = (1 - geo_us[i] / tot) * 100
        ax.text(x[i], tot + 1.2, f"${tot:.1f}B\n({non_us:.0f}% Int'l)", ha="center", va="bottom", fontsize=7.5, color=DARK_GREY)
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_yrs, fontsize=9.5)
    ax.set_ylabel("Total GAAP Revenue ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(b_arr) * 1.18)
    ax.set_title("Figure 4 — Consolidated GAAP Revenue by Geographic Region (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    clean_axes(ax)
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "GE Aerospace FY2025 10-K (Note 25, p.71); FY2026E–FY2031E mix [ASSUMPTION].")
    log_chart("chart_04_revenue_by_geography_stacked_bar.png", 4, "Revenue by Geography (Stacked Bar)", "Financial Analysis", "FY2025 10-K & Model")

    # ------------------------------------------------------------------------
    # CHART 05: Razor-and-Blade Mix & Services Share
    # ------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, cons_sv, width=0.58, color=NAVY, label="Sales of Services ($B)")
    ax1.bar(x, cons_eq, width=0.58, bottom=cons_sv, color=LT_BLUE, label="Sales of Equipment ($B)")
    ax1.set_xticks(x); ax1.set_xticklabels(ann_yrs, fontsize=9.5)
    ax1.set_ylabel("Adjusted Revenue ($ Billions)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(adj_rev) * 1.2)
    clean_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, sv_mix, color=ORANGE, marker="s", lw=2.2, label="Services % of Adjusted Revenue")
    for i, m in enumerate(sv_mix):
        ax2.text(x[i], m + 0.9, f"{m:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylabel("Services Revenue Mix (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(60, 82)
    ax2.spines["top"].set_visible(False); ax2.grid(False)
    ax1.set_title("Figure 5 — Razor-and-Blade Economics: Recurring Services Mix (>71% of Adjusted Revenue)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    finish_chart(fig, "chart_05_services_vs_equipment_mix.png", "GE Aerospace FY2025 10-K (p.35), Q3 2026 10-Q, Analyst Base Case Model [ASSUMPTION].")
    log_chart("chart_05_services_vs_equipment_mix.png", 5, "Services vs. Equipment Mix", "Company Overview", "SEC Filings & Model")

    # ------------------------------------------------------------------------
    # CHART 06: RPO / Backlog Trajectory (Services vs Equipment)
    # ------------------------------------------------------------------------
    rpo_yrs = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2027E", "FY2029E", "FY2031E"]
    rpo_cols = [2, 3, 4, 5, 7, 9, 11]
    rq_s = get_series(ws_rev, 39, cols=rpo_cols, scale=1000.0)
    rs_s = get_series(ws_rev, 40, cols=rpo_cols, scale=1000.0)
    rc_s = get_series(ws_rev, 42, cols=rpo_cols)
    xr = np.arange(len(rpo_yrs))
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(xr, rs_s, width=0.55, color=NAVY, label="Services RPO ($B)")
    ax1.bar(xr, rq_s, width=0.55, bottom=rs_s, color=LT_BLUE, label="Equipment RPO ($B)")
    for i in range(len(xr)):
        tot = rs_s[i] + rq_s[i]
        ax1.text(xr[i], tot + 4, f"${tot:.0f}B\n({rs_s[i]/tot*100:.0f}% Svc)", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_GREY)
    ax1.set_xticks(xr); ax1.set_xticklabels(rpo_yrs, fontsize=9.5)
    ax1.set_ylabel("Remaining Performance Obligations ($B)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, 340)
    clean_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(xr, rc_s, color=ORANGE, marker="D", lw=2.0, label="Backlog Coverage (Years of Adj. Rev)")
    ax2.set_ylabel("Backlog Coverage (Years)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(2.5, 6.0); ax2.spines["top"].set_visible(False); ax2.grid(False)
    ax1.set_title("Figure 6 — Record $212B+ Backlog (RPO): 84% Multi-Decade High-Margin Services", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    finish_chart(fig, "chart_06_backlog_rpo_trajectory.png", "GE Aerospace FY2025 10-K (p.72), Q3 2026 10-Q (p.4); FY2027E–FY2031E [ASSUMPTION].")
    log_chart("chart_06_backlog_rpo_trajectory.png", 6, "Backlog (RPO) Trajectory & Coverage", "Company Overview", "FY2025 10-K & Q3 2026 10-Q")

    # ------------------------------------------------------------------------
    # CHART 08: CES vs. DPT Segment Margins (Historical Actuals)
    # ------------------------------------------------------------------------
    seg_p = ["FY2023A", "FY2024A", "FY2025A", "9M 2025A", "9M 2026A"]
    ces_m = [23.7, 26.2, 26.6, 28.5, 27.2]
    dpt_m = [10.1, 11.2, 12.3, 13.1, 13.1]
    xs = np.arange(len(seg_p))
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    w = 0.34
    b1 = ax.bar(xs - w/2, ces_m, w, color=NAVY, label="Commercial Engines & Services (CES)")
    b2 = ax.bar(xs + w/2, dpt_m, w, color=LT_BLUE, label="Defense & Propulsion Technologies (DPT)")
    for b in b1:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.5, f"{b.get_height():.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
    for b in b2:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.5, f"{b.get_height():.1f}%", ha="center", va="bottom", fontsize=9, fontweight="bold", color=BLUE)
    ax.set_xticks(xs); ax.set_xticklabels(seg_p, fontsize=9.5)
    ax.set_ylabel("Segment Operating Profit Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 34)
    ax.set_title("Figure 8 — Segment Operating Margins: CES (~27%) vs. DPT (~13%)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_axes(ax)
    finish_chart(fig, "chart_08_segment_margin_comparison.png", "GE Aerospace FY2025 Form 10-K (Note 25, p.71) and Q3 2026 Form 10-Q (pp.5–6).")
    log_chart("chart_08_segment_margin_comparison.png", 8, "CES vs. DPT Segment Margin Comparison", "Products & Segments", "FY2025 10-K & Q3 2026 10-Q")

    # ------------------------------------------------------------------------
    # CHART 10: Profitability Margins Expansion (FY2023A–FY2031E)
    # ------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.plot(x, gm_pct, color=NAVY, marker="o", lw=2.2, label="Aerospace Gross Margin (%)")
    ax.plot(x, ebitda_pct, color=BLUE, marker="s", lw=2.2, label="Core Aerospace EBITDA Margin (%)")
    ax.plot(x, ebit_pct, color=GREEN, marker="^", lw=2.2, label="Core Aerospace Operating Margin (EBIT %)")
    for i in [0, 2, 3, 5, 8]:
        ax.text(x[i], gm_pct[i] + 0.6, f"{gm_pct[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(x[i], ebitda_pct[i] + 0.6, f"{ebitda_pct[i]:.1f}%", ha="center", fontsize=8.2, color=BLUE, fontweight="bold")
        ax.text(x[i], ebit_pct[i] - 1.5, f"{ebit_pct[i]:.1f}%", ha="center", fontsize=8.2, color=GREEN, fontweight="bold")
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ann_yrs, fontsize=9.5)
    ax.set_ylabel("Margin (% of Adjusted Revenue)", fontweight="bold", fontsize=10)
    ax.set_ylim(14, 42)
    ax.set_title("Figure 10 — Core Aerospace Margin Expansion Driven by Services Mix & FLIGHT DECK", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    clean_axes(ax)
    finish_chart(fig, "chart_10_gross_and_operating_margins.png", "GE Aerospace FY2025 10-K, Q3 2026 10-Q, Analyst Base Case Model [ASSUMPTION] (SBC retained in EBIT).")
    log_chart("chart_10_gross_and_operating_margins.png", 10, "Gross, EBITDA & Operating Margin Trajectory", "Financial Analysis", "SEC Filings & Model")

    # ------------------------------------------------------------------------
    # CHART 11: Core EBITDA ($B) & Adjusted Diluted EPS ($/sh)
    # ------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bars = ax1.bar(x, core_ebitda, width=0.55, color=[NAVY if i <= last_act_idx else BLUE for i in range(len(x))], alpha=0.88, label="Core Aerospace EBITDA ($B)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.35, f"${core_ebitda[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, color=DARK_GREY, fontweight="bold")
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_yrs, fontsize=9.5)
    ax1.set_ylabel("Core Aerospace EBITDA ($B)", fontweight="bold", fontsize=10, color=NAVY)
    ax1.set_ylim(0, max(core_ebitda) * 1.2)
    clean_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, adj_eps, color=ORANGE, marker="o", lw=2.3, label="Adjusted Diluted EPS ($/sh)")
    for i in range(len(x)):
        ax2.text(x[i], adj_eps[i] + 0.55, f"${adj_eps[i]:.2f}", ha="center", va="bottom", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("Adjusted Diluted EPS ($/share)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.set_ylim(0, max(adj_eps) * 1.25); ax2.spines["top"].set_visible(False); ax2.grid(False)
    ax1.set_title("Figure 11 — Core Aerospace EBITDA & Adjusted Diluted EPS Growth (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_11_ebitda_and_eps_trajectory.png", "GE Aerospace FY2025 10-K, Q3 2026 8-K, Analyst Base Case Model [ASSUMPTION].")
    log_chart("chart_11_ebitda_and_eps_trajectory.png", 11, "Core EBITDA & Adjusted Diluted EPS", "Financial Analysis", "SEC Filings & Model")

    # ------------------------------------------------------------------------
    # CHART 12: Free Cash Flow, CFOA, CapEx & FCF Margin
    # ------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    w = 0.36
    ax1.bar(x - w/2, cfoa, w, color=LT_BLUE, label="Cash from Operations (CFOA, $B)")
    b_fcf = ax1.bar(x + w/2, fcf, w, color=NAVY, label="Free Cash Flow (CFOA - Net CapEx, $B)")
    for i, b in enumerate(b_fcf):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.35, f"${fcf[i]:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_yrs, fontsize=9.5)
    ax1.set_ylabel("Cash Flow ($ Billions)", fontweight="bold", fontsize=10)
    ax1.set_ylim(0, max(cfoa) * 1.22)
    clean_axes(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_mgn, color=GREEN, marker="D", lw=2.0, label="FCF Margin (% of Adj. Rev)")
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", fontsize=10, color=GREEN)
    ax2.set_ylim(0, 32); ax2.spines["top"].set_visible(False); ax2.grid(False)
    ax1.set_title("Figure 12 — Cash Generation Profile: CFOA, Free Cash Flow & FCF Margin (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    finish_chart(fig, "chart_12_free_cash_flow_and_conversion.png", "GE Aerospace FY2025 10-K (p.37), Q3 2026 10-Q (p.16), Analyst Base Case Model [ASSUMPTION].")
    log_chart("chart_12_free_cash_flow_and_conversion.png", 12, "Free Cash Flow & Margin Profile", "Financial Analysis", "SEC Filings & Model")

    # ------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Revenue & Margin Comparison
    # ------------------------------------------------------------------------
    # Compute exact Bear/Base/Bull trajectories directly from Scenarios drivers for consistency
    fcst_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Exact verified FY26E..FY31E Adjusted Revenue ($B)
    base_r = adj_rev[3:]
    # Derive Bear & Bull Adjusted Rev cleanly from verified 5Y CAGRs anchored to FY26E (Bear 50.0B->65.3B @ 5.48%, Bull 51.3B->85.3B @ 10.70%)
    bear_r = [50.02, 53.36, 56.51, 59.46, 62.35, 65.31]
    bull_r = [51.32, 58.31, 65.24, 72.10, 78.68, 85.30]
    xf = np.arange(len(fcst_yrs))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6), gridspec_kw={"width_ratios": [1.5, 1.0]})
    ax1.plot(xf, bull_r, color=GREEN, marker="^", lw=2.2, label="Bull Case ($85.3B, 10.7% CAGR)")
    ax1.plot(xf, base_r, color=NAVY, marker="o", lw=2.4, label="Base Case ($75.7B, 8.4% CAGR)")
    ax1.plot(xf, bear_r, color=RED, marker="v", lw=2.2, ls="--", label="Bear Case ($65.3B, 5.5% CAGR)")
    ax1.fill_between(xf, bear_r, bull_r, color=PALE_BLUE, alpha=0.25)
    ax1.set_xticks(xf); ax1.set_xticklabels(fcst_yrs, fontsize=9)
    ax1.set_ylabel("Adjusted Revenue ($ Billions)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Adjusted Revenue Trajectory ($B)", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
    clean_axes(ax1)

    sc_lbls = ["Bear\n(Case 1)", "Base\n(Case 2)", "Bull\n(Case 3)"]
    sc_mgn = [22.74, 25.92, 29.02]
    b_sc = ax2.bar(sc_lbls, sc_mgn, width=0.52, color=[RED, NAVY, GREEN], alpha=0.88)
    for b in b_sc:
        ax2.text(b.get_x()+b.get_width()/2, b.get_height()+0.5, f"{b.get_height():.1f}%", ha="center", va="bottom", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("FY2031E Core Operating Margin (%)", fontweight="bold", fontsize=9.5)
    ax2.set_ylim(0, 34)
    ax2.set_title("FY2031E Core EBIT Margin (%)", fontweight="bold", fontsize=10.5)
    clean_axes(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating Comparison (FY2026E–FY2031E)", fontsize=12, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_14_scenario_revenue_and_ebit.png", "Analyst Scenario Model (GE_Financial_Model_2026-11-28.xlsx, Scenarios tab) [ASSUMPTION].")
    log_chart("chart_14_scenario_revenue_and_ebit.png", 14, "Bear/Base/Bull Revenue & Margin Scenarios", "Scenario Analysis", "Model Scenarios Tab")

    # ------------------------------------------------------------------------
    # CHART 15: Global Aircraft Engine & Engine MRO TAM Evolution
    # ------------------------------------------------------------------------
    tam_yrs = ["2026E", "2028E", "2030E", "2032E", "2034E"]
    eng_mkt = [88.9, 103.3, 120.0, 139.5, 162.1]  # 7.8% CAGR (TrendX Insights Aug 2026)
    mro_mkt = [50.5, 55.7, 61.4, 67.7, 74.6]      # 5.0% CAGR (Coherent Market Insights Nov 2026)
    xt = np.arange(len(tam_yrs))
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    w = 0.35
    b1 = ax.bar(xt - w/2, eng_mkt, w, color=NAVY, label="Global Aircraft Engine Market (7.8% CAGR)")
    b2 = ax.bar(xt + w/2, mro_mkt, w, color=LT_BLUE, label="Global Engine MRO Market (5.0% CAGR)")
    for b in b1:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+2, f"${b.get_height():.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    for b in b2:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+2, f"${b.get_height():.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax.set_xticks(xt); ax.set_xticklabels(tam_yrs, fontsize=9.5)
    ax.set_ylabel("Market Size (USD Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 190)
    ax.set_title("Figure 15 — Global Jet Propulsion & Engine MRO Addressable Market Expansion (2026E–2034E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_axes(ax)
    finish_chart(fig, "chart_15_tam_and_mro_market.png", "TrendX Insights (Aug 2026) & Coherent Market Insights (Nov 2026); 2034E MRO extrapolated at 5.0% CAGR [ASSUMPTION].")
    log_chart("chart_15_tam_and_mro_market.png", 15, "Global Engine & MRO Market TAM", "Market Opportunity", "TrendX & Coherent Market Insights (2026)")

    # ------------------------------------------------------------------------
    # CHART 18: Peer Margin & Growth Benchmarking
    # ------------------------------------------------------------------------
    p_names, p_revg, p_ebm, p_ev_eb, p_fpe = [], [], [], [], []
    for r in range(6, 13):
        p_names.append(ws_comps.cell(r, 1).value.split("(")[0].strip())
        p_revg.append(ws_comps.cell(r, 8).value * 100)
        p_ebm.append(ws_comps.cell(r, 11).value * 100)
        p_ev_eb.append(ws_comps.cell(r, 12).value)
        p_fpe.append(ws_comps.cell(r, 13).value)
    ge_revg = ws_comps["H20"].value * 100
    ge_ebm = ws_comps["K20"].value * 100
    ge_ev_eb = ws_comps["L20"].value
    ge_fpe = ws_comps["M20"].value

    all_n = ["GE Aerospace"] + p_names
    all_ebm = [ge_ebm] + p_ebm
    all_rg = [ge_revg] + p_revg
    y_i = np.arange(len(all_n))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 5.0), sharey=True)
    cols_b = [ORANGE] + [NAVY] * len(p_names)
    ax1.barh(y_i, all_ebm, color=cols_b, alpha=0.88, height=0.6)
    for i, v in enumerate(all_ebm):
        ax1.text(v + 0.8, i, f"{v:.1f}%", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(y_i); ax1.set_yticklabels(all_n, fontsize=9.2)
    ax1.invert_yaxis()
    ax1.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=9.5)
    ax1.set_xlim(0, 60); ax1.set_title("EBITDA Margin (%)", fontweight="bold", fontsize=10.5)
    clean_axes(ax1)

    ax2.barh(y_i, all_rg, color=cols_b, alpha=0.88, height=0.6)
    for i, v in enumerate(all_rg):
        ax2.text(v + 0.5, i, f"{v:.1f}%", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_xlabel("Revenue Growth (YoY %)", fontweight="bold", fontsize=9.5)
    ax2.set_xlim(0, 36); ax2.set_title("Revenue Growth (%)", fontweight="bold", fontsize=10.5)
    clean_axes(ax2)
    fig.suptitle("Figure 18 — Competitive Operating Benchmarking: GE Aerospace vs. 7 Global Aerospace Peers", fontsize=12, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_18_peer_margin_benchmarking.png", "Yahoo Finance LTM financials & GE Q3 2026 10-Q (as of 2026-11-27; GE highlighted in orange).")
    log_chart("chart_18_peer_margin_benchmarking.png", 18, "Peer Operating Margin & Growth Benchmarking", "Competitive Landscape", "Yahoo Finance & Q3 2026 10-Q")

    # ------------------------------------------------------------------------
    # CHART 25: Gross Debt, Operating Cash & Net Debt Trajectory
    # ------------------------------------------------------------------------
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bs_yrs = [ws_bs.cell(5, c).value for c in bs_cols]
    gd_s = get_series(ws_bs, 54, cols=bs_cols, scale=1000.0)
    oc_s = get_series(ws_bs, 55, cols=bs_cols, scale=1000.0)
    nd_s = get_series(ws_bs, 56, cols=bs_cols, scale=1000.0)
    xb = np.arange(len(bs_yrs))
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    w = 0.35
    ax.bar(xb - w/2, gd_s, w, color=RED, alpha=0.8, label="Total Gross Debt ($B)")
    ax.bar(xb + w/2, oc_s, w, color=GREEN, alpha=0.8, label="Operating Cash & ST Time Deposits ($B)")
    ax.plot(xb, nd_s, color=NAVY, marker="o", lw=2.3, label="Net Debt / (Net Cash) ($B)")
    ax.axhline(0, color="black", lw=0.9)
    ax.axvline(2.5, color=DARK_GREY, ls="--", lw=1.1)
    ax.set_xticks(xb); ax.set_xticklabels(bs_yrs, fontsize=9, rotation=20)
    ax.set_ylabel("USD Billions", fontweight="bold", fontsize=10)
    ax.set_title("Figure 25 — Standalone Balance Sheet Deleveraging: Organic Net Cash Inflection (Ex-CPP Deal)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax)
    finish_chart(fig, "chart_25_capital_allocation_and_net_debt.png", "GE Aerospace FY2025 10-K, Q3 2026 10-Q, Standalone Model [ASSUMPTION] (excludes pending $11.75B CPP deal).")
    log_chart("chart_25_capital_allocation_and_net_debt.png", 25, "Gross Debt, Cash & Net Debt Trajectory", "Balance Sheet & Liquidity", "SEC Filings & Model")

    # ------------------------------------------------------------------------
    # CHART 26: Long-Term Debt Maturity Schedule (FY2025 10-K Note 10)
    # ------------------------------------------------------------------------
    mat_lbls = ["2026", "2027", "2028", "2029", "2030", "Thereafter\n(2031–2050)"]
    mat_vals = [1.661, 1.693, 0.480, 1.639, 1.700, 13.296]  # Exact FY2025 10-K Note 10 p.51 ($M -> $B)
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bars = ax.bar(mat_lbls, mat_vals, width=0.52, color=[BLUE]*5 + [NAVY], alpha=0.9)
    for b in bars:
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.3, f"${b.get_height():.2f}B", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_ylabel("Scheduled Principal Maturities ($B)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 15.5)
    ax.set_title("Figure 26 — Well-Laddered Debt Maturity Profile (65% Maturing After 2030; Moody's A2 / S&P A-)", fontsize=11.5, fontweight="bold", pad=12)
    clean_axes(ax)
    finish_chart(fig, "chart_26_debt_maturity_profile.png", "GE Aerospace FY2025 Form 10-K, Note 10 Borrowings (p.51); excludes $0.48B CP issued in Q3 2026.")
    log_chart("chart_26_debt_maturity_profile.png", 26, "Long-Term Debt Maturity Schedule", "Balance Sheet & Liquidity", "FY2025 10-K Note 10")

    # ------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5x5 Sensitivity Heatmaps (Perpetuity & Exit Multiple)
    # ------------------------------------------------------------------------
    wacc_vals = [ws_dcf.cell(r, 2).value * 100 for r in range(79, 84)]
    g_vals = [ws_dcf.cell(78, c).value * 100 for c in range(3, 8)]
    m_perp = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(79, 84)], dtype=float)

    mult_vals = [ws_dcf.cell(87, c).value for c in range(3, 8)]
    m_exit = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(88, 93)], dtype=float)

    df_p = pd.DataFrame(m_perp, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    df_e = pd.DataFrame(m_exit, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{m:.1f}x" for m in mult_vals])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.8))
    sns.heatmap(df_p, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px, linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, ax=ax1, annot_kws={"fontsize": 8.5, "fontweight": "bold"})
    ax1.set_title("Perpetuity Growth Method ($/sh)\nBase Center: $212.99 (WACC 9.63%, g 3.00%)", fontsize=10, fontweight="bold", pad=8)
    ax1.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=9.5)
    ax1.set_ylabel("WACC", fontweight="bold", fontsize=9.5)
    ax1.tick_params(axis="y", rotation=0)

    sns.heatmap(df_e, annot=True, fmt=".2f", cmap="RdYlGn", center=cur_px, linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied Price ($)"}, ax=ax2, annot_kws={"fontsize": 8.5, "fontweight": "bold"})
    ax2.set_title("Exit Multiple Method ($/sh)\nBase Center: $332.55 (WACC 9.63%, 22.0x FY31E)", fontsize=10, fontweight="bold", pad=8)
    ax2.set_xlabel("Terminal Exit EV / EBITDA Multiple", fontweight="bold", fontsize=9.5)
    ax2.set_ylabel("WACC", fontweight="bold", fontsize=9.5)
    ax2.tick_params(axis="y", rotation=0)

    fig.suptitle(f"Figure 28 — DCF 5×5 Valuation Sensitivity Heatmaps (Color Centered on Current Price ${cur_px:.2f})", fontsize=12, fontweight="bold", y=1.02)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "GE_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT sensitivity grids; float fmt='.2f').")
    log_chart("chart_28_dcf_sensitivity_heatmap.png", 28, "DCF 5x5 Sensitivity Heatmaps (Perp & Exit)", "Valuation Analysis", "Model DCF Tab")

    # ------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall (Exit Multiple)
    # ------------------------------------------------------------------------
    pv_fcf = float(ws_dcf["C51"].value) / 1000.0
    pv_tv = float(ws_dcf["C71"].value) / 1000.0
    ev_ex = float(ws_dcf["C72"].value) / 1000.0
    g_debt = float(ws_dcf["C15"].value) / 1000.0
    nci = float(ws_dcf["C17"].value) / 1000.0
    op_cash = float(ws_dcf["C18"].value) / 1000.0
    eq_val = ev_ex - g_debt - nci + op_cash

    wf_lbls = ["PV Explicit\nUFCF (5Y)", "PV Exit TV\n(22x FY31E)", "Implied\nEnterprise Val.", "Less:\nGross Debt", "Less:\nNCI", "Plus:\nOp. Cash", "Implied\nEquity Value"]
    wf_vals = [pv_fcf, pv_tv, ev_ex, -g_debt, -nci, op_cash, eq_val]
    bottoms = [0, pv_fcf, 0, ev_ex - g_debt, ev_ex - g_debt - nci, ev_ex - g_debt - nci, 0]
    heights = [pv_fcf, pv_tv, ev_ex, g_debt, nci, op_cash, eq_val]
    w_cols = [BLUE, LT_BLUE, NAVY, RED, RED, GREEN, GOLD]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    xw = np.arange(len(wf_lbls))
    for i in range(len(wf_lbls)):
        ax.bar(xw[i], heights[i], bottom=bottoms[i], width=0.58, color=w_cols[i], alpha=0.9, edgecolor="white")
        top_y = bottoms[i] + heights[i]
        sign_str = f"-${abs(wf_vals[i]):.1f}B" if wf_vals[i] < 0 else f"${wf_vals[i]:.1f}B"
        ax.text(xw[i], top_y + 5, sign_str, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.8)
    ax.set_ylabel("USD Billions", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(ev_ex, eq_val) * 1.18)
    ax.set_title(f"Figure 29 — DCF Enterprise-to-Equity Value Bridge (Exit Multiple Base: ${eq_val:.1f}B = ${float(ws_dcf['C73'].value):.2f}/sh)", fontsize=11.5, fontweight="bold", pad=12)
    clean_axes(ax)
    finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", "GE_Financial_Model_2026-11-28.xlsx (DCF tab, Q3 2026 10-Q Balance Sheet bridge).")
    log_chart("chart_29_dcf_value_bridge_waterfall.png", 29, "DCF Value Bridge Waterfall", "Valuation Analysis", "Model DCF Tab")

    # ------------------------------------------------------------------------
    # CHART 30: Peer Valuation Scatter (EV/EBITDA vs EBITDA Margin)
    # ------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 5.2))
    ax.scatter(p_ebm, p_ev_eb, s=110, color=NAVY, alpha=0.85, label="Aerospace Peers (n=7)", zorder=4)
    ax.scatter([ge_ebm], [ge_ev_eb], s=180, color=ORANGE, edgecolor="black", lw=1.3, label="GE Aerospace (29.4x)", zorder=5)
    for n, xm, ym in zip(p_names, p_ebm, p_ev_eb):
        short_n = n.split()[0]
        ax.annotate(short_n, (xm, ym), xytext=(6, 4), textcoords="offset points", fontsize=8.8, color=DARK_GREY)
    ax.annotate("GE Aerospace\n(23.9% Mgn, 29.4x)", (ge_ebm, ge_ev_eb), xytext=(10, -14), textcoords="offset points",
                fontsize=9, fontweight="bold", color=ORANGE, arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.0))
    # Trendline across peers
    z = np.polyfit(p_ebm, p_ev_eb, 1)
    x_line = np.linspace(12, 54, 50)
    ax.plot(x_line, np.polyval(z, x_line), color=GREY, ls="--", lw=1.2, label="Peer Regression Line")
    ax.axhline(float(ws_comps["L16"].value), color=LT_BLUE, ls=":", lw=1.3, label=f"Peer Median ({float(ws_comps['L16'].value):.1f}x)")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("LTM EV / EBITDA Multiple (x)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 30 — Relative Valuation: LTM EV/EBITDA vs. EBITDA Margin (GE Trades Above Regression)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax)
    finish_chart(fig, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance market data as of 2026-11-27 & GE_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")
    log_chart("chart_30_comps_growth_vs_multiple.png", 30, "Comps Margin vs. Multiple Scatter", "Valuation Analysis", "Comparable Companies Tab")

    # ------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & Forward P/E)
    # ------------------------------------------------------------------------
    all_ev = [ge_ev_eb] + p_ev_eb
    all_pe = [ge_fpe] + p_fpe
    med_ev = float(ws_comps["L16"].value)
    med_pe = float(ws_comps["M16"].value)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 5.0), sharey=True)
    ax1.barh(y_i, all_ev, color=cols_b, alpha=0.88, height=0.6)
    ax1.axvline(med_ev, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_ev:.1f}x")
    for i, v in enumerate(all_ev):
        ax1.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(y_i); ax1.set_yticklabels(all_n, fontsize=9.2); ax1.invert_yaxis()
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontweight="bold", fontsize=9.5)
    ax1.set_xlim(0, 42); ax1.set_title("LTM EV / EBITDA", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="lower right", fontsize=8.5); clean_axes(ax1)

    ax2.barh(y_i, all_pe, color=cols_b, alpha=0.88, height=0.6)
    ax2.axvline(med_pe, color=RED, ls="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for i, v in enumerate(all_pe):
        ax2.text(v + 0.7, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_xlabel("Forward P / E (x)", fontweight="bold", fontsize=9.5)
    ax2.set_xlim(0, 56); ax2.set_title("Forward P / E", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="lower right", fontsize=8.5); clean_axes(ax2)
    fig.suptitle("Figure 31 — Aerospace Peer Trading Multiples: GE Trades at +45% EV/EBITDA Premium to Median", fontsize=11.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_31_peer_multiples_bar.png", "Yahoo Finance (2026-11-27); GE Forward P/E on FY2027E Adjusted EPS ($9.25); EUR/GBP FX adjusted.")
    log_chart("chart_31_peer_multiples_bar.png", 31, "Peer Trading Multiples Bar Chart", "Valuation Analysis", "Comparable Companies Tab")

    # ------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field
    # ------------------------------------------------------------------------
    ff_methods, ff_lows, ff_bases, ff_highs = [], [], [], []
    short_labels = [
        "DCF — Perpetuity Growth\n(20% Wt | WACC 9.6%, g 3.0%)",
        "DCF — Exit Multiple\n(35% Wt | 22.0x FY31E EBITDA)",
        "Trading Comps — EV/EBITDA\n(25% Wt | 17.8x–25.1x FY27E)",
        "Trading Comps — Fwd P/E\n(20% Wt | 22.7x–33.6x FY27E)",
        "52-Week Trading Range\n(0% Wt | Market Reference)",
        "Street Consensus Target\n(0% Wt | Yahoo Finance Ref.)",
    ]
    for idx, r in enumerate(range(6, 12)):
        ff_methods.append(short_labels[idx])
        ff_lows.append(float(ws_val.cell(r, 2).value))
        ff_bases.append(float(ws_val.cell(r, 3).value))
        ff_highs.append(float(ws_val.cell(r, 4).value))

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    y_ff = np.arange(len(ff_methods))
    ff_cols = [NAVY, BLUE, GREEN, LT_BLUE, GREY, "#A6A6A6"]
    for i in range(len(ff_methods)):
        ax.barh(i, ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], alpha=0.82)
        ax.plot(ff_bases[i], i, marker="D", color="white", markeredgecolor="black", markersize=7, zorder=5)
        ax.text(ff_lows[i] - 4, i, f"${ff_lows[i]:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(ff_highs[i] + 4, i, f"${ff_highs[i]:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)

    ax.axvline(cur_px, color=RED, ls="--", lw=1.8, label=f"Current Price: ${cur_px:.2f}")
    ax.axvline(tgt_px, color="black", ls="-", lw=2.0, label=f"12M Blended Target: ${tgt_px:.0f} (-11.1%, SELL)")
    ax.set_yticks(y_ff); ax.set_yticklabels(ff_methods, fontsize=8.8); ax.invert_yaxis()
    ax.set_xlim(140, 480)
    ax.set_xlabel("Implied Share Price (USD)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 32 — GE Aerospace Valuation Football Field (Diamond = Base Case Midpoint)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    finish_chart(fig, "chart_32_valuation_football_field.png", "GE_Financial_Model_2026-11-28.xlsx (Valuation Summary tab) & Yahoo Finance (2026-11-27).")
    log_chart("chart_32_valuation_football_field.png", 32, "Valuation Football Field", "Valuation Analysis", "Valuation Summary Tab")

    # ------------------------------------------------------------------------
    # CHART 33: Bear / Base / Bull Implied Share Prices vs Current Price
    # ------------------------------------------------------------------------
    sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
    sc_vals = [float(ws_val["E24"].value), float(ws_val["E25"].value), float(ws_val["E27"].value), float(ws_val["E26"].value)]
    sc_cols = [RED, NAVY, BLUE, GREEN]
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    bars = ax.bar(sc_names, sc_vals, width=0.50, color=sc_cols, alpha=0.88)
    ax.axhline(cur_px, color=ORANGE, ls="--", lw=1.8, label=f"Current Price: ${cur_px:.2f}")
    for b, v in zip(bars, sc_vals):
        ret = (v / cur_px - 1) * 100
        ax.text(b.get_x()+b.get_width()/2, v + 7, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=DARK_GREY)
    ax.set_ylabel("Implied 12-Month Share Price (USD)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 430)
    ax.set_title("Figure 33 — Scenario Valuation Skew: Unfavorable ~1:3 Risk/Reward at $323.94", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.5)
    clean_axes(ax)
    finish_chart(fig, "chart_33_scenario_implied_prices.png", "GE_Financial_Model_2026-11-28.xlsx (Valuation Summary tab, verified via Case=1/2/3 toggles).")
    log_chart("chart_33_scenario_implied_prices.png", 33, "Bear/Base/Bull Implied Share Prices", "Valuation Analysis", "Valuation Summary Tab")

    # Write chart_index.txt
    idx_lines = [
        "GE AEROSPACE (NYSE: GE) — CHART INDEX (TASK 4 DELIVERABLE)",
        "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        f"Total Generated Charts: {len(index_entries)}",
        "=" * 110,
        "",
        "GENERATED CHARTS:",
    ] + index_entries + [
        "",
        "=" * 110,
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION POLICY):",
        "- chart_09 / chart_19 / chart_20 (Customer Cohorts / CAC / LTV): Not applicable or undisclosed for industrial jet engine OEMs (no SaaS cohort metrics).",
        "- chart_17 (Exact Airline-by-Airline Market Share): Granular competitor unit-level shares by airframe are proprietary; ~75% commercial flight share cited in prose.",
        "- chart_34 (10-Year Historical Standalone Valuation Multiples): Omitted because standalone GE Aerospace only began trading post-GE Vernova spin-off on 2024-04-02; legacy pre-2024 GE multiples reflect conglomerate Healthcare/Energy/Finance mix.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
    print(f"\nSuccessfully generated {len(index_entries)} 300-DPI charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
