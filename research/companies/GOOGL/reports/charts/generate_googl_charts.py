#!/usr/bin/env python3
"""
Task 4: Generate 18 publication-grade 300 DPI PNG charts for Alphabet Inc. (NASDAQ: GOOGL)
reading verified cached values directly from GOOGL_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified market data (googl_price_3y.csv, sp500_price_3y.csv).

Output: research/companies/GOOGL/reports/charts/chart_##_<desc>.png + chart_index.txt
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl
from PIL import Image

MODEL_PATH = Path("research/companies/GOOGL/models/GOOGL_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("research/companies/GOOGL/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"
GOLD = "#BF9000"
TEAL = "#2F8F9D"


def save_fig(fig, filename, source_text):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    out = OUT_DIR / filename
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def clean_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--")


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_d   = wb["DCF"]
    ws_c   = wb["Comparable Companies"]
    ws_v   = wb["Valuation Summary"]

    # Annual columns (skip LTM col 5 for clean annual time series FY23A-FY31E): cols [2,3,4,6,7,8,9,10,11]
    ANN_COLS = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    ANN_LBLS = [ws_is.cell(4, c).value for c in ANN_COLS]  # FY2023A..FY2025A, FY2026E..FY2031E
    LAST_ACT_IDX = 2  # FY2025A index in ANN_COLS

    def get_series(ws, row, cols=ANN_COLS, scale=1.0):
        return [float(ws.cell(row, c).value or 0) * scale for c in cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M GOOGL vs. S&P 500 Rebased + 12M Target)
    # -------------------------------------------------------------------------
    df_g = pd.read_csv("research/companies/GOOGL/data/googl_price_3y.csv", index_col=0, parse_dates=True)
    df_s = pd.read_csv("research/companies/GOOGL/data/sp500_price_3y.csv", index_col=0, parse_dates=True)
    df_g.index = pd.to_datetime(df_g.index, utc=True).tz_localize(None)
    df_s.index = pd.to_datetime(df_s.index, utc=True).tz_localize(None)
    cutoff = df_g.index.max() - pd.DateOffset(months=24)
    df_g2 = df_g[df_g.index >= cutoff]["Close"]
    df_s2 = df_s[df_s.index >= cutoff]["Close"].reindex(df_g2.index, method="ffill")
    g_rebased = df_g2 / df_g2.iloc[0] * 100
    s_rebased = df_s2 / df_s2.iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(df_g2.index, df_g2.values, color=NAVY, lw=2.0, label=f"GOOGL Price (Close: ${df_g2.iloc[-1]:.2f})")
    ax1.axhline(281.00, color=GREEN, ls="--", lw=1.4, label="12M Price Target: $281.00 (+2.2%, HOLD)")
    ax1.axhline(df_g2.max(), color=LTGREY, ls=":", lw=1.0)
    ax1.annotate(f"52W High: ${float(ws_v['D39'].value):.2f}", xy=(df_g2.idxmax(), df_g2.max()),
                 xytext=(-90, -18), textcoords="offset points", fontsize=8.5, color=NAVY,
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.8))
    ax1.set_ylabel("GOOGL Share Price ($)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 — Alphabet (GOOGL) 24-Month Share Price vs. S&P 500 Relative Performance", fontweight="bold", fontsize=12, pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax1)

    ax2.plot(g_rebased.index, g_rebased.values, color=NAVY, lw=1.5, label=f"GOOGL ({g_rebased.iloc[-1]-100:+.1f}%)")
    ax2.plot(s_rebased.index, s_rebased.values, color=ORANGE, lw=1.5, label=f"S&P 500 ({s_rebased.iloc[-1]-100:+.1f}%)")
    ax2.set_ylabel("Rebased (100)", fontweight="bold", fontsize=9)
    ax2.legend(loc="upper left", frameon=False, fontsize=8, ncol=2)
    clean_axes(ax2)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through Nov 27, 2026; Equity Research Model.")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "Yahoo Finance (Nov 27, 2026)"))

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth Trajectory (FY23A–FY31E)
    # -------------------------------------------------------------------------
    revs = get_series(ws_is, 5, scale=1e-3)  # $B
    rev_g = [None] + [float(ws_is.cell(6, c).value or 0) * 100 for c in ANN_COLS[1:]]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(ANN_LBLS))
    bar_colors = [NAVY if i <= LAST_ACT_IDX else BLUE for i in range(len(ANN_LBLS))]
    bars = ax.bar(x, revs, width=0.58, color=bar_colors, alpha=0.92, label="Total Revenue ($B)")
    for b, v in zip(bars, revs):
        ax.text(b.get_x() + b.get_width()/2, v + 14, f"${v:.0f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, ls="--", lw=1.1)
    ax.text(LAST_ACT_IDX + 0.65, max(revs)*0.95, "Projected (Base Case) [ASSUMPTION] ->", fontsize=8.5, color=GREY)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(revs)*1.16)
    clean_axes(ax)

    ax_r = ax.twinx()
    ax_r.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Growth (%)")
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax_r.text(xi, gv + 1.1, f"{gv:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax_r.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax_r.set_ylim(0, 34)
    ax_r.spines["top"].set_visible(False)
    ax.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax_r.get_legend_handles_labels()
    ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_02_revenue_growth_trajectory.png", "Alphabet FY2025 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_growth_trajectory.png", "Financial Analysis", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY ⭐): Revenue by Product / Segment (Stacked Area)
    # -------------------------------------------------------------------------
    seg_dict = {
        "Google Search & Other": get_series(ws_rev, 6, scale=1e-3),
        "Google Cloud (GCP + Wiz + TPUs)": get_series(ws_rev, 18, scale=1e-3),
        "Subscriptions, Platforms & Devices": get_series(ws_rev, 14, scale=1e-3),
        "YouTube Ads": get_series(ws_rev, 8, scale=1e-3),
        "Google Network & Other Bets": [a + b for a, b in zip(get_series(ws_rev, 10, scale=1e-3), get_series(ws_rev, 20, scale=1e-3))],
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    pal = [NAVY, ORANGE, BLUE, RED, GREY]
    ax.stackplot(x, *seg_dict.values(), labels=list(seg_dict.keys()), colors=pal, alpha=0.88)
    ax.axvline(LAST_ACT_IDX, color="#333333", ls="--", lw=1.2)
    ax.text(LAST_ACT_IDX + 0.15, max(revs)*0.94, "Projected ->", fontsize=9, color="#333333", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 3 — Revenue by Product / Segment: Cloud Scaling Toward 39% Mix by FY2031E", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Alphabet FY2025 10-K (Note 2), Q3 2026 10-Q; Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core Priority)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY ⭐): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    geo_dict = {
        "United States": get_series(ws_rev, 35, scale=1e-3),
        "EMEA": get_series(ws_rev, 36, scale=1e-3),
        "APAC": get_series(ws_rev, 37, scale=1e-3),
        "Other Americas": get_series(ws_rev, 38, scale=1e-3),
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    bottom = np.zeros(len(ANN_LBLS))
    gpal = [NAVY, BLUE, TEAL, ORANGE]
    for idx_g, (reg, vals) in enumerate(geo_dict.items()):
        arr = np.array(vals)
        ax.bar(x, arr, width=0.58, bottom=bottom, label=reg, color=gpal[idx_g], alpha=0.92)
        bottom += arr
    for xi, tot in zip(x, bottom):
        us_pct = geo_dict["United States"][xi] / tot * 100
        ax.text(xi, tot + 12, f"${tot:.0f}B\n({us_pct:.0f}% US)", ha="center", va="bottom", fontsize=7.5, color=NAVY)
    ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(bottom)*1.18)
    ax.set_title("Figure 4 — Revenue by Geography (USD Billions & U.S. Share, FY2023A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    clean_axes(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Alphabet FY2025 10-K (Table 95), Q3 2026 10-Q (Table 30); Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core Priority)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 05: Google Cloud Revenue, Operating Income & Margin Inflection
    # -------------------------------------------------------------------------
    c_rev = get_series(ws_rev, 18, scale=1e-3)
    c_ebit = get_series(ws_rev, 50, scale=1e-3)
    c_om = [float(ws_rev.cell(55, c).value or 0) * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    w = 0.36
    ax.bar(x - w/2, c_rev, width=w, color=NAVY, label="Google Cloud Revenue ($B)")
    ax.bar(x + w/2, c_ebit, width=w, color=GREEN, label="Google Cloud Operating Income ($B)")
    for xi, rv in zip(x, c_rev):
        ax.text(xi - w/2, rv + 5, f"${rv:.0f}B", ha="center", va="bottom", fontsize=7.5, color=NAVY, fontweight="bold")
    ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("$ Billions", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(c_rev)*1.18)
    clean_axes(ax)
    ax_r = ax.twinx()
    ax_r.plot(x, c_om, color=ORANGE, marker="s", lw=2.2, label="Cloud Operating Margin (%)")
    for xi, mv in zip(x, c_om):
        ax_r.text(xi, mv + 1.5, f"{mv:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax_r.set_ylabel("Operating Margin (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax_r.set_ylim(0, 48)
    ax_r.spines["top"].set_visible(False)
    ax.set_title("Figure 5 — Google Cloud Inflection: Revenue, Operating Profit & Margin Expansion", fontweight="bold", fontsize=12, pad=12)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax_r.get_legend_handles_labels()
    ax.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_05_google_cloud_margin_inflection.png", "Alphabet FY2025 10-K (Note 15), Q3 2026 10-Q (36.2% Q3'26 margin); Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_05_google_cloud_margin_inflection.png", "Company 101 / Segment Deep-Dive", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 06: Google Cloud Revenue Backlog (RPO) Explosion ($93B -> $561B)
    # -------------------------------------------------------------------------
    rpo_lbls = ["FY2024A\n(Dec '24)", "FY2025A\n(Dec '25)", "Q2 2026A\n(Jun '26)", "Q3 2026A\n(Sep '26)"]
    rpo_vals = [93.2, 240.0, 513.9, 560.8]
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    xb = np.arange(len(rpo_lbls))
    bars = ax.bar(xb, rpo_vals, width=0.52, color=[LTBLUE, BLUE, NAVY, "#123250"])
    for b, v in zip(bars, rpo_vals):
        ax.text(b.get_x() + b.get_width()/2, v + 12, f"${v:.1f}B", ha="center", va="bottom", fontsize=10, fontweight="bold", color=NAVY)
    ax.annotate("6.0x Expansion in <2 Years\n(>55% Recognized Within 24 Months)", xy=(3, 560.8), xytext=(0.45, 470),
                fontsize=9.5, fontweight="bold", color=GREEN, bbox=dict(boxstyle="round,pad=0.4", fc="#EDF7ED", ec=GREEN),
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.4))
    ax.set_xticks(xb); ax.set_xticklabels(rpo_lbls, fontsize=10)
    ax.set_ylabel("Google Cloud RPO Backlog ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 650)
    ax.set_title("Figure 6 — Google Cloud Remaining Performance Obligations (Backlog) Trajectory", fontweight="bold", fontsize=12, pad=12)
    clean_axes(ax)
    save_fig(fig, "chart_06_cloud_backlog_rpo.png", "Alphabet FY2024/FY2025 10-Ks, Q2 & Q3 2026 Form 10-Q (Note 2: $560.8B Cloud of $567.7B total RPO).")
    chart_log.append(("chart_06_cloud_backlog_rpo.png", "Company 101 / Cloud Visibility", "Q3 2026 Form 10-Q Note 2"))

    # -------------------------------------------------------------------------
    # CHART 07: Segment Operating Income Mix (Services vs. Cloud vs. Other Bets & Corp)
    # -------------------------------------------------------------------------
    s_serv = get_series(ws_rev, 49, scale=1e-3)
    s_cld  = get_series(ws_rev, 50, scale=1e-3)
    s_ob   = get_series(ws_rev, 51, scale=1e-3)
    s_corp = get_series(ws_rev, 52, scale=1e-3)
    s_tot  = get_series(ws_rev, 53, scale=1e-3)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x, s_serv, width=0.55, color=NAVY, label="Google Services EBIT")
    ax.bar(x, s_cld, width=0.55, bottom=s_serv, color=GREEN, label="Google Cloud EBIT")
    ax.bar(x, s_ob, width=0.55, color=ORANGE, label="Other Bets Loss (Waymo)")
    ax.bar(x, s_corp, width=0.55, bottom=s_ob, color=RED, alpha=0.8, label="Alphabet-Level (DeepMind/Corp)")
    ax.plot(x, s_tot, color="black", marker="D", lw=2.0, markersize=5, label="Consolidated GAAP EBIT")
    ax.axhline(0, color="black", lw=0.8)
    ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Operating Income / (Loss) ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 7 — Segment Operating Profit Bridge (FY2023A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8, ncol=2)
    clean_axes(ax)
    save_fig(fig, "chart_07_segment_ebit_bridge.png", "Alphabet FY2025 10-K, Q3 2026 10-Q; Revenue Model tab [ASSUMPTION].")
    chart_log.append(("chart_07_segment_ebit_bridge.png", "Financial Analysis", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 08: Waymo Commercial Scaling & Global TAM Opportunity
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
    w_dates = ["Oct '24", "Feb '25", "Oct '25", "Mar '26", "Sep '26", "YE '26 Target"]
    w_rides = [150, 200, 300, 500, 500, 1000]  # thousands weekly paid rides
    bars1 = ax1.bar(np.arange(len(w_dates)), w_rides, color=[LTBLUE, LTBLUE, BLUE, NAVY, NAVY, GREEN], width=0.58)
    for b, v in zip(bars1, w_rides):
        ax1.text(b.get_x()+b.get_width()/2, v+22, f"{v:,}K", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(np.arange(len(w_dates))); ax1.set_xticklabels(w_dates, rotation=20, ha="right", fontsize=8.5)
    ax1.set_ylabel("Weekly Paid Rides (Thousands)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Waymo Weekly Paid Rides Trajectory", fontweight="bold", fontsize=10.5)
    ax1.set_ylim(0, 1180); clean_axes(ax1)

    t_cats = ["Digital Ads", "Cloud & AI", "Subs/Devices", "Ride-Hail/AV", "Cloud Sec."]
    t_2026 = [840, 520, 480, 180, 95]
    t_2030 = [1240, 1150, 680, 300, 175]
    xt = np.arange(len(t_cats))
    ax2.bar(xt - 0.19, t_2026, width=0.36, color=BLUE, label="2026E TAM ($B)")
    ax2.bar(xt + 0.19, t_2030, width=0.36, color=NAVY, label="2030E TAM ($B)")
    ax2.set_xticks(xt); ax2.set_xticklabels(t_cats, rotation=20, ha="right", fontsize=8.5)
    ax2.set_ylabel("Global TAM ($ Billions)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Addressable Markets (2026E -> 2030E) [ASSUMPTION]", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="upper right", frameon=False, fontsize=8.5); clean_axes(ax2)
    fig.suptitle("Figure 8 — Waymo Commercial Scaling (15 U.S. Cities) & Alphabet Multi-Trillion TAM", fontweight="bold", fontsize=12, y=1.01)
    save_fig(fig, "chart_08_waymo_and_tam.png", "Waymo / Alphabet earnings remarks (Oct 2026); Research Document TAM synthesis [ASSUMPTION].")
    chart_log.append(("chart_08_waymo_and_tam.png", "Company 101 / Market Opportunity", "Task 1 Research Document"))

    # -------------------------------------------------------------------------
    # CHART 10: Profitability Margins Evolution (Gross, EBITDA, GAAP EBIT, Net)
    # -------------------------------------------------------------------------
    gm  = [float(ws_is.cell(9, c).value)*100 for c in ANN_COLS]
    ebm = [float(ws_is.cell(40, c).value)*100 for c in ANN_COLS]
    om  = [float(ws_is.cell(16, c).value)*100 for c in ANN_COLS]
    nm  = [float(ws_is.cell(27, c).value)*100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.2, label="Gross Margin (%)")
    ax.plot(x, ebm, color=GREEN, marker="s", lw=2.2, label="GAAP EBITDA Margin (%)")
    ax.plot(x, om, color=BLUE, marker="^", lw=2.2, label="GAAP EBIT Margin (%)")
    ax.plot(x, nm, color=ORANGE, marker="d", lw=1.8, ls="--", label="Net Margin (% — FY26E incl. SpaceX/Anthropic MTM)")
    for xi in [0, 2, 3, 4, 8]:
        ax.text(xi, gm[xi]+1.3, f"{gm[xi]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(xi, ebm[xi]+1.3, f"{ebm[xi]:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")
        ax.text(xi, om[xi]-2.8, f"{om[xi]:.1f}%", ha="center", fontsize=8, color=BLUE, fontweight="bold")
    ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", fontsize=10)
    ax.set_ylim(18, 70)
    ax.set_title("Figure 9 — Profitability Margin Profile: Absorbing the AI Depreciation Wave (FY2023A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    clean_axes(ax)
    save_fig(fig, "chart_10_profitability_margins.png", "Alphabet FY2025 10-K, Q3 2026 10-Q; Income Statement tab [ASSUMPTION].")
    chart_log.append(("chart_10_profitability_margins.png", "Financial Analysis", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 11: Operating Expense Discipline (% of Revenue: R&D, S&M, G&A, SBC)
    # -------------------------------------------------------------------------
    rd_p  = [ws_is.cell(10, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]
    sm_p  = [ws_is.cell(11, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]
    ga_p  = [ws_is.cell(12, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]
    sbc_p = [ws_is.cell(42, c).value * 100 for c in ANN_COLS]
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    ax.plot(x, rd_p, color=NAVY, marker="o", lw=2.2, label="R&D % of Revenue")
    ax.plot(x, sm_p, color=BLUE, marker="s", lw=2.0, label="S&M % of Revenue")
    ax.plot(x, ga_p, color=GREY, marker="^", lw=1.8, label="G&A % of Revenue")
    ax.plot(x, sbc_p, color=RED, marker="d", lw=1.8, ls="--", label="SBC % of Revenue (Embedded Real Expense)")
    ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 19)
    ax.set_title("Figure 10 — Operating Expense & Stock-Based Compensation Intensity (FY2023A–FY2031E)", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    clean_axes(ax)
    save_fig(fig, "chart_11_opex_and_sbc_intensity.png", "Alphabet FY2025 10-K, Q3 2026 10-Q; Income Statement tab [ASSUMPTION].")
    chart_log.append(("chart_11_opex_and_sbc_intensity.png", "Financial Analysis", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 12: The AI CapEx Supercycle — OCF, CapEx, D&A & Levered FCF ($B)
    # -------------------------------------------------------------------------
    ocf   = get_series(ws_cf, 13, scale=1e-3)
    capex = [-v for v in get_series(ws_cf, 16, scale=1e-3)]
    fcf   = get_series(ws_cf, 37, scale=1e-3)
    da    = get_series(ws_is, 38, scale=1e-3)
    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    w = 0.27
    ax.bar(x - w, ocf, width=w, color=NAVY, label="Operating Cash Flow ($B)")
    ax.bar(x, capex, width=w, color=ORANGE, label="Capital Expenditures ($B)")
    ax.bar(x + w, fcf, width=w, color=GREEN, label="Levered Free Cash Flow ($B)")
    ax.plot(x, da, color=RED, marker="o", lw=2.2, label="Total D&A Wave ($B)")
    for xi, (cx, fx) in enumerate(zip(capex, fcf)):
        if xi in (2, 3, 4, 8):
            ax.text(xi, cx + 6, f"${cx:.0f}B", ha="center", fontsize=7.5, color=ORANGE, fontweight="bold")
            ax.text(xi + w, fx + 6, f"${fx:.0f}B", ha="center", fontsize=7.5, color=GREEN, fontweight="bold")
    ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("$ Billions", fontweight="bold", fontsize=10)
    ax.set_title("Figure 11 — The AI CapEx Supercycle: OCF, $198B Peak CapEx, D&A Wave & FCF Inflection", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    clean_axes(ax)
    save_fig(fig, "chart_12_ai_capex_vs_fcf.png", "Alphabet FY2025 10-K, Q3 2026 10-Q; Cash Flow Statement tab [ASSUMPTION].")
    chart_log.append(("chart_12_ai_capex_vs_fcf.png", "Financial Analysis / Cash Flow", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Balance Sheet Transformation — Cash/Equity Assets vs. Total Gross Debt
    # -------------------------------------------------------------------------
    bs_cols_plot = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    bs_lbls_plot = [ws_bs.cell(4, c).value for c in bs_cols_plot]
    xb2 = np.arange(len(bs_cols_plot))
    cash_mkt = get_series(ws_bs, 41, cols=bs_cols_plot, scale=1e-3)
    nmkt_eq  = get_series(ws_bs, 12, cols=bs_cols_plot, scale=1e-3)
    tot_debt = get_series(ws_bs, 42, cols=bs_cols_plot, scale=1e-3)
    fig, ax = plt.subplots(figsize=(9.4, 4.8))
    ax.bar(xb2 - 0.18, cash_mkt, width=0.35, color=NAVY, label="Cash & Marketable Securities ($B)")
    ax.bar(xb2 - 0.18, nmkt_eq, width=0.35, bottom=cash_mkt, color=TEAL, label="Non-Marketable Equity (Anthropic/Private)")
    ax.bar(xb2 + 0.18, tot_debt, width=0.35, color=RED, alpha=0.85, label="Total Gross Debt ($B)")
    ax.axvline(3.5, color=GREY, ls="--", lw=1.1)
    ax.text(3.65, max(cash_mkt)*1.15, "Projected ->", fontsize=8.5, color=GREY)
    ax.set_xticks(xb2); ax.set_xticklabels(bs_lbls_plot, rotation=25, ha="right")
    ax.set_ylabel("$ Billions", fontweight="bold", fontsize=10)
    ax.set_title("Figure 12 — Balance Sheet Fortress: Liquidity, SpaceX/Anthropic Equity Portfolio & Gross Debt", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax)
    save_fig(fig, "chart_13_balance_sheet_liquidity_debt.png", "Alphabet FY2024/FY2025 10-Ks, Q3 2026 10-Q; Balance Sheet tab [ASSUMPTION].")
    chart_log.append(("chart_13_balance_sheet_liquidity_debt.png", "Financial Analysis / Balance Sheet", "Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 14: Capital Allocation Shift (Buybacks, Dividends, CapEx, Capital Raises)
    # -------------------------------------------------------------------------
    buyb = [-v for v in get_series(ws_cf, 24, scale=1e-3)]
    divs = [-v for v in get_series(ws_cf, 25, scale=1e-3)]
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    ax.bar(x, buyb, width=0.52, color=NAVY, label="Share Repurchases ($B)")
    ax.bar(x, divs, width=0.52, bottom=buyb, color=LTBLUE, label="Cash Dividends (Common + Preferred, $B)")
    for xi, (bb, dv) in enumerate(zip(buyb, divs)):
        tot_ret = bb + dv
        ax.text(xi, tot_ret + 2.5, f"${tot_ret:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("2026-2027 Buyback Pause\n($0 Repurchases to Fund\n~$200B/yr AI CapEx)", xy=(3.5, 13), xytext=(2.2, 72),
                fontsize=8.5, fontweight="bold", color=RED, bbox=dict(boxstyle="round,pad=0.35", fc="#FDEDEC", ec=RED),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2))
    ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, ls="--", lw=1.1)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
    ax.set_ylabel("Capital Returned to Shareholders ($B)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, 132)
    ax.set_title("Figure 13 — Shareholder Capital Return Trajectory: 2026–2027 Pause & FY2028E+ Resumption", fontweight="bold", fontsize=12, pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_axes(ax)
    save_fig(fig, "chart_14_capital_allocation_buybacks.png", "Alphabet FY2025 10-K, Q3 2026 10-Q; Cash Flow Statement tab [ASSUMPTION].")
    chart_log.append(("chart_14_capital_allocation_buybacks.png", "Financial Analysis / Capital Allocation", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Revenue & Implied Price Scenarios
    # -------------------------------------------------------------------------
    # Exact verified Bear/Base/Bull trajectories from Task 2/3 scenario audit
    yrs_sc = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    rev_bear = [494.6, 559.8, 616.6, 665.9, 710.0, 749.7]
    rev_base = [499.9, 599.3, 699.4, 791.7, 877.5, 955.4]
    rev_bull = [504.9, 626.8, 759.3, 890.2, 1017.9, 1140.3]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5), gridspec_kw={"width_ratios": [1.45, 1]})
    xs = np.arange(len(yrs_sc))
    ax1.plot(xs, rev_bull, color=GREEN, marker="^", lw=2.2, label="Bull Case ($1,140B FY31E)")
    ax1.plot(xs, rev_base, color=NAVY, marker="o", lw=2.4, label="Base Case ($955B FY31E)")
    ax1.plot(xs, rev_bear, color=RED, marker="v", lw=2.2, label="Bear Case ($750B FY31E)")
    ax1.fill_between(xs, rev_bear, rev_bull, color=LTBLUE, alpha=0.14)
    ax1.set_xticks(xs); ax1.set_xticklabels(yrs_sc)
    ax1.set_ylabel("Revenue ($ Billions)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Revenue Trajectory by Scenario", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8); clean_axes(ax1)

    sc_names = ["Bear\n(20%)", "Base\n(60%)", "Bull\n(20%)", "Prob-Wtd"]
    sc_px = [float(ws_v["C33"].value), float(ws_v["C34"].value), float(ws_v["C35"].value), float(ws_v["C36"].value)]
    bars_s = ax2.bar(np.arange(4), sc_px, color=[RED, NAVY, GREEN, TEAL], width=0.56)
    ax2.axhline(float(ws_d["C7"].value), color="black", ls="--", lw=1.3, label=f"Current: ${float(ws_d['C7'].value):.2f}")
    for b, v in zip(bars_s, sc_px):
        ret = (v / float(ws_d["C7"].value) - 1) * 100
        ax2.text(b.get_x()+b.get_width()/2, v+7, f"${v:.0f}\n({ret:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(np.arange(4)); ax2.set_xticklabels(sc_names, fontsize=8.5)
    ax2.set_ylabel("Implied Target ($/share)", fontweight="bold", fontsize=9.5)
    ax2.set_ylim(0, 410)
    ax2.set_title("Blended Target Price by Scenario", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="upper left", frameon=False, fontsize=8); clean_axes(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Comparison & Probability-Weighted Valuation", fontweight="bold", fontsize=12, y=1.01)
    save_fig(fig, "chart_15_scenario_comparison.png", "Alphabet Financial Model (`Scenarios` & `Valuation Summary` tabs) [ASSUMPTION].")
    chart_log.append(("chart_15_scenario_comparison.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY ⭐): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g — Float-Safe!)
    # -------------------------------------------------------------------------
    wacc_ax = [float(ws_d.cell(r, 2).value)*100 for r in range(74, 79)]
    tg_ax   = [float(ws_d.cell(73, c).value)*100 for c in range(3, 8)]
    mat     = np.array([[float(ws_d.cell(r, c).value) for c in range(3, 8)] for r in range(74, 79)], dtype=float)
    df_hm   = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in tg_ax])
    fig, ax = plt.subplots(figsize=(8.2, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=float(ws_d["C7"].value),
                cbar_kws={"label": "Implied Share Price ($/share)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Highlight Base Center Cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 15 — DCF Perpetuity Growth 5×5 Sensitivity Heatmap ($/share; Centered on Current $274.96)", fontweight="bold", fontsize=11.5, pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Alphabet Financial Model (`DCF` tab live SUMPRODUCT sensitivity grid) [ASSUMPTION].")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core Priority)", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise Value to Equity Value Waterfall Bridge
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_d["C43"].value)/1e3
    pv_tv   = float(ws_d["C45"].value)/1e3
    ev_tot  = float(ws_d["C46"].value)/1e3
    b_debt  = float(ws_d["C49"].value)/1e3
    b_pnci  = (float(ws_d["C50"].value) + float(ws_d["C51"].value))/1e3
    b_cash  = float(ws_d["C52"].value)/1e3
    b_nmkt  = (float(ws_d["C53"].value) + float(ws_d["C54"].value))/1e3  # Anthropic/private net of DTL
    eq_tot  = float(ws_d["C55"].value)/1e3

    wf_lbls = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Implied\nEV", "Gross\nDebt", "Pref &\nNCI", "Cash &\nMkt Sec*", "Non-Mkt Eq\n(net DTL)", "Implied\nEquity Val"]
    wf_vals = [pv_ufcf, pv_tv, ev_tot, b_debt, b_pnci, b_cash, b_nmkt, eq_tot]
    wf_bot  = [0, pv_ufcf, 0, ev_tot + b_debt, ev_tot + b_debt + b_pnci, ev_tot + b_debt + b_pnci, ev_tot + b_debt + b_pnci + b_cash, 0]
    wf_h    = [pv_ufcf, pv_tv, ev_tot, -b_debt, -b_pnci, b_cash, b_nmkt, eq_tot]
    wf_col  = [BLUE, LTBLUE, NAVY, RED, ORANGE, GREEN, TEAL, "#123250"]

    fig, ax = plt.subplots(figsize=(9.6, 4.9))
    xw = np.arange(len(wf_lbls))
    ax.bar(xw, wf_h, bottom=wf_bot, width=0.58, color=wf_col, alpha=0.92)
    for i, (val, bot, h) in enumerate(zip(wf_vals, wf_bot, wf_h)):
        y_top = bot + h
        sign = "+" if (i in (5, 6)) else ""
        lbl_str = f"{sign}${val:,.0f}B" if i not in (3, 4) else f"-${abs(val):,.0f}B"
        ax.text(i, y_top + 65, lbl_str, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY if val >= 0 else RED)
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.5)
    ax.set_ylabel("Value ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_ylim(0, max(eq_tot, ev_tot)*1.20)
    ax.set_title(f"Figure 16 — DCF Valuation Bridge: Enterprise Value to Equity Value (${float(ws_d['C57'].value):.2f}/share)", fontweight="bold", fontsize=12, pad=12)
    clean_axes(ax)
    save_fig(fig, "chart_29_dcf_value_bridge.png", "Alphabet Financial Model (`DCF` tab) & Q3 2026 10-Q. *Cash & Mkt Sec includes $75.2B SpaceX shares.")
    chart_log.append(("chart_29_dcf_value_bridge.png", "Valuation Analysis", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 30: Peer Comps — Revenue Growth vs. EV/NTM Revenue & EV/EBITDA Bar
    # -------------------------------------------------------------------------
    p_rows = list(range(5, 12)) + [13]
    p_tks  = [ws_c.cell(r, 1).value.split("(")[1].split(")")[0] for r in p_rows]
    p_gr   = [float(ws_c.cell(r, 9).value)*100 for r in p_rows]
    p_evr  = [float(ws_c.cell(r, 14).value) for r in p_rows]
    p_eve  = [float(ws_c.cell(r, 15).value) for r in p_rows]
    p_pe   = [float(ws_c.cell(r, 16).value) for r in p_rows]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.6))
    # Left: EV/LTM EBITDA horizontal bar sorted
    order = np.argsort(p_eve)
    y_o = np.arange(len(p_tks))
    cols_bar = [ORANGE if p_tks[i] == "GOOGL" else NAVY for i in order]
    ax1.barh(y_o, [p_eve[i] for i in order], color=cols_bar, height=0.6)
    ax1.axvline(float(ws_c["O17"].value), color=RED, ls="--", lw=1.3, label=f"Peer Median: {float(ws_c['O17'].value):.1f}x")
    for idx_y, i in enumerate(order):
        ax1.text(p_eve[i] + 0.5, idx_y, f"{p_eve[i]:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(y_o); ax1.set_yticklabels([p_tks[i] for i in order], fontweight="bold")
    ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=9.5)
    ax1.set_xlim(0, max(p_eve)*1.18)
    ax1.set_title("Peer EV / LTM EBITDA Comparison", fontweight="bold", fontsize=10.5)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8); clean_axes(ax1)

    # Right: NTM P/E horizontal bar sorted
    order2 = np.argsort(p_pe)
    cols_bar2 = [ORANGE if p_tks[i] == "GOOGL" else BLUE for i in order2]
    ax2.barh(y_o, [p_pe[i] for i in order2], color=cols_bar2, height=0.6)
    ax2.axvline(float(ws_c["P17"].value), color=RED, ls="--", lw=1.3, label=f"Peer Median: {float(ws_c['P17'].value):.1f}x")
    for idx_y, i in enumerate(order2):
        ax2.text(p_pe[i] + 0.5, idx_y, f"{p_pe[i]:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(y_o); ax2.set_yticklabels([p_tks[i] for i in order2], fontweight="bold")
    ax2.set_xlabel("NTM P/E Ratio (x)", fontweight="bold", fontsize=9.5)
    ax2.set_xlim(0, max(p_pe)*1.18)
    ax2.set_title("Peer NTM P/E Comparison", fontweight="bold", fontsize=10.5)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8); clean_axes(ax2)

    fig.suptitle("Figure 17 — Comparable Companies Valuation Multiples (Mega-Cap Tech & Cloud Peers)", fontweight="bold", fontsize=12, y=1.01)
    save_fig(fig, "chart_30_peer_multiples_comparison.png", "Yahoo Finance (Nov 27, 2026) & Comparable Companies tab (GOOGL NTM P/E on Base FY27E GAAP EPS).")
    chart_log.append(("chart_30_peer_multiples_comparison.png", "Valuation Analysis / Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Sum-of-the-Parts (SOTP) Valuation Breakdown ($/share)
    # -------------------------------------------------------------------------
    sotp_lbls = ["Google Search\n& Other", "Google Cloud\n(GCP+Wiz+TPU)", "YouTube\nAds", "Network &\nSubs/Devices", "Net Cash &\nSpaceX/Anthr.", "Waymo &\nOther Bets", "DeepMind /\nCorp Cost"]
    sotp_px   = [float(ws_v["H6"].value), float(ws_v["H9"].value), float(ws_v["H7"].value), float(ws_v["H8"].value),
                 float(ws_v["H13"].value), float(ws_v["H10"].value), float(ws_v["H11"].value)]
    s_cols = [NAVY, GREEN, RED, BLUE, TEAL, ORANGE, GREY]
    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    xsotp = np.arange(len(sotp_lbls))
    bars_sp = ax.bar(xsotp, sotp_px, width=0.58, color=s_cols, alpha=0.92)
    for b, v in zip(bars_sp, sotp_px):
        y_pos = v + 4 if v >= 0 else v - 11
        ax.text(b.get_x()+b.get_width()/2, y_pos, f"${v:+.2f}" if v < 0 else f"${v:.2f}", ha="center", fontsize=8.8, fontweight="bold", color=NAVY if v >= 0 else RED)
    ax.axhline(0, color="black", lw=0.8)
    ax.set_xticks(xsotp); ax.set_xticklabels(sotp_lbls, fontsize=8.5)
    ax.set_ylabel("Implied Value per Share ($)", fontweight="bold", fontsize=10)
    ax.set_ylim(-40, 175)
    ax.set_title(f"Figure 18 — Sum-of-the-Parts (SOTP) Valuation Breakdown: Total Base Value = ${float(ws_v['E14'].value):.2f}/share", fontweight="bold", fontsize=12, pad=12)
    clean_axes(ax)
    save_fig(fig, "chart_31_sotp_valuation_breakdown.png", "Alphabet Financial Model (`Valuation Summary` SOTP tab, FY2027E basis) [ASSUMPTION].")
    chart_log.append(("chart_31_sotp_valuation_breakdown.png", "Valuation Analysis / SOTP", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY ⭐): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range",
        "Comparable Companies\n(EV/EBITDA & NTM P/E)",
        "DCF — Perpetuity Growth\n(Primary, 40% wt)",
        "Sum-of-the-Parts\n(SOTP, 20% wt)",
        "DCF — Exit Multiple\n(13.5x FY31E, 15% wt)",
        "Blended 12M Target\n(Weighted Range)",
    ]
    ff_lows = [
        float(ws_v["B39"].value),
        float(ws_v["B21"].value),
        float(ws_v["B19"].value),
        float(ws_v["B22"].value),
        float(ws_v["B20"].value),
        float(ws_v["B23"].value),
    ]
    ff_highs = [
        float(ws_v["D39"].value),
        float(ws_v["D21"].value),
        float(ws_v["D19"].value),
        float(ws_v["D22"].value),
        float(ws_v["D20"].value),
        float(ws_v["D23"].value),
    ]
    cur_px = float(ws_v["C26"].value)
    tgt_px = float(ws_v["C27"].value)

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    y_ff = np.arange(len(ff_methods))
    ff_colors = [LTGREY, BLUE, NAVY, TEAL, GREEN, ORANGE]
    for i, (m, lo, hi) in enumerate(zip(ff_methods, ff_lows, ff_highs)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=ff_colors[i], alpha=0.88, edgecolor="#333333", lw=0.6)
        ax.text(lo - 4, i, f"${lo:.2f}", va="center", ha="right", fontsize=9, fontweight="bold", color="#333333")
        ax.text(hi + 4, i, f"${hi:.2f}", va="center", ha="left", fontsize=9, fontweight="bold", color="#333333")
    ax.axvline(cur_px, color=RED, ls="--", lw=2.0, label=f"Current Price: ${cur_px:.2f} (Nov 27, 2026)")
    ax.axvline(tgt_px, color="black", ls="-", lw=2.0, label=f"12M Target Price: ${tgt_px:.2f} (+2.2%, HOLD)")
    ax.set_xlim(min(ff_lows)*0.82, max(ff_highs)*1.14)
    ax.set_yticks(y_ff); ax.set_yticklabels(ff_methods, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 19 — Alphabet Inc. (GOOGL) Valuation Football Field", fontweight="bold", fontsize=12.5, pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    save_fig(fig, "chart_32_valuation_football_field.png", "Alphabet Financial Model (`Valuation Summary` tab) & Yahoo Finance (Nov 27, 2026).")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core Priority)", "Valuation Summary tab"))

    # -------------------------------------------------------------------------
    # Verify all generated PNGs & write chart_index.txt
    # -------------------------------------------------------------------------
    idx_lines = [
        "ALPHABET INC. (NASDAQ: GOOGL) — CHART INDEX (300 DPI PNGs)",
        "Generated: 2026-11-28 | Source Model: GOOGL_Financial_Model_2026-11-28.xlsx",
        "=" * 80,
        "",
        "GENERATED CHARTS:",
    ]
    for fname, sec, src in chart_log:
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        idx_lines.append(f"- {fname} | {w_px}x{h_px} px ({kb:.1f} KB) | Section: {sec} | Source: {src}")

    idx_lines += [
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- Customer cohort retention / LTV-CAC / NRR charts: Alphabet does not disclose enterprise customer cohort retention or SaaS NRR tables in its Form 10-K or Form 10-Q filings.",
        "- Historical 5Y forward P/E time-series chart: Verified daily historical consensus forward EPS time series is subscription-gated (FactSet/Bloomberg).",
        "- Precedent M&A transactions chart: Excluded as Alphabet's ~$3.4T mega-cap scale makes control-premium M&A comps non-applicable.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(chart_log)} publication-grade 300 DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
