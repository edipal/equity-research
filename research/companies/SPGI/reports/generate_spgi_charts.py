#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300-DPI Chart Generator for S&P Global Inc. (NYSE: SPGI)
Generates 20 institutional charts directly from the audited Excel model
(SPGI_Financial_Model_2026-11-28.xlsx) and verified market/SEC data.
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
from PIL import Image

MODEL_PATH = Path("research/companies/SPGI/models/SPGI_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("research/companies/SPGI/data")
OUT_DIR = Path("research/companies/SPGI/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LBLUE = "#5B9BD5"
TEAL = "#2E8B8B"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def finish_chart(fig, out_name, source_text, rect=(0, 0.05, 1, 0.96)):
    fig.text(0.01, 0.01, f"Source: {source_text}", fontsize=8, style="italic", color="#595959")
    plt.tight_layout(rect=rect)
    out_path = OUT_DIR / out_name
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def style_axes(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_exec = wb["Executive Summary"]
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_dcf = wb["DCF"]
    ws_cp = wb["Comps & SOTP"]

    # Common annual series: FY23A, FY24A, FY25A, FY26E, FY27E, FY28E, FY29E, FY30E
    yrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_cols = [2, 3, 4, 6, 7, 8, 9, 10]
    rev_cols = [2, 3, 4, 7, 8, 9, 10, 11]
    cf_cols = [2, 3, 4, 7, 8, 9, 10, 11]

    revs = [float(ws_is.cell(6, c).value) for c in is_cols]
    rev_g = [None] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]

    ratings_tot = [float(ws_rev.cell(8, c).value) for c in rev_cols]
    ratings_tr = [float(ws_rev.cell(6, c).value) for c in rev_cols]
    ratings_nt = [float(ws_rev.cell(7, c).value) for c in rev_cols]
    indices_tot = [float(ws_rev.cell(13, c).value) for c in rev_cols]
    indices_al = [float(ws_rev.cell(11, c).value) for c in rev_cols]
    indices_ed = [float(ws_rev.cell(12, c).value) for c in rev_cols]
    energy_tot = [float(ws_rev.cell(16, c).value) for c in rev_cols]
    mi_tot = [float(ws_rev.cell(19, c).value) for c in rev_cols]

    geo_us = [float(ws_rev.cell(36, c).value) for c in rev_cols]
    geo_eu = [float(ws_rev.cell(37, c).value) for c in rev_cols]
    geo_as = [float(ws_rev.cell(38, c).value) for c in rev_cols]
    geo_rw = [float(ws_rev.cell(39, c).value) for c in rev_cols]

    gaap_opm = [float(ws_is.cell(16, c).value) * 100 for c in is_cols]
    rec_ebitm = [float(ws_is.cell(18, c).value) * 100 for c in is_cols]
    ebitdam = [float(ws_is.cell(20, c).value) * 100 for c in is_cols]
    adj_opm = [float(ws_is.cell(37, c).value) * 100 for c in is_cols]

    gaap_eps = [float(ws_is.cell(30, c).value) for c in is_cols]
    adj_eps = [float(ws_is.cell(40, c).value) for c in is_cols]
    dil_sh = [float(ws_is.cell(29, c).value) for c in is_cols]

    fcf_spgi = [float(ws_cf.cell(37, c).value) for c in cf_cols]
    buybacks = [-float(ws_cf.cell(26, c).value) for c in cf_cols]
    dividends = [-float(ws_cf.cell(24, c).value) for c in cf_cols]

    curr_px = float(ws_dcf["B8"].value)
    target_px = float(ws_exec["B7"].value)

    index_entries = []

    def log_chart(fname, fig_num, title, section, source):
        index_entries.append((fig_num, fname, title, section, source))

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (2Y vs S&P 500) + Volume & Key Events
    # -------------------------------------------------------------------------
    prices = pd.read_csv(DATA_DIR / "prices_close.csv", index_col=0, parse_dates=True)
    vol = pd.read_csv(DATA_DIR / "spgi_volume.csv", index_col=0, parse_dates=True).squeeze()
    p2y = prices.loc["2024-11-27":, ["SPGI", "^GSPC"]].dropna()
    v2y = vol.reindex(p2y.index).fillna(0) / 1e6
    spx_rebased = p2y["^GSPC"] / p2y["^GSPC"].iloc[0] * p2y["SPGI"].iloc[0]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.3, 1]}, sharex=True)
    ax1.plot(p2y.index, p2y["SPGI"], color=NAVY, lw=2.0, label=f"SPGI (${curr_px:.2f} close)")
    ax1.plot(p2y.index, spx_rebased, color=LBLUE, lw=1.4, ls="--", label="S&P 500 (Rebased to SPGI)")
    ax1.axhline(target_px, color=GREEN, lw=1.2, ls=":", label=f"12M Target Price (${target_px:.2f}, HOLD)")
    # Annotate key 2025-2026 corporate actions cleanly
    events = [
        ("2025-10-15", "OSTTRA Sale /\nWith Intel Acq.", 28),
        ("2026-07-01", "Mobility Global\nSpin-Off", -46),
        ("2026-10-27", "Q3 Beat &\nCapIQ Review", 28),
    ]
    for dt_s, lbl, yoff in events:
        dt = pd.Timestamp(dt_s)
        idx_pos = p2y.index.get_indexer([dt], method="nearest")[0]
        if 0 <= idx_pos < len(p2y):
            x_dt = p2y.index[idx_pos]
            y_val = p2y["SPGI"].iloc[idx_pos]
            ax1.scatter([x_dt], [y_val], color=RED, s=28, zorder=5)
            ax1.annotate(lbl, xy=(x_dt, y_val), xytext=(0, yoff), textcoords="offset points",
                         ha="center", fontsize=7.5, fontweight="bold", color="#333333",
                         arrowprops=dict(arrowstyle="->", color=GREY, lw=0.8),
                         bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="#CCCCCC", alpha=0.9))
    ax1.set_ylabel("Share Price ($)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 1 — S&P Global (SPGI) 2-Year Share Price Performance vs. S&P 500", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    style_axes(ax1)

    ax2.bar(p2y.index, v2y, color=LBLUE, alpha=0.65, width=1.8)
    ax2.set_ylabel("Vol (M)", fontweight="bold", fontsize=9)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    style_axes(ax2)
    finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through 2026-11-27; SEC Form 8-K filings.")
    log_chart("chart_01_stock_price_performance.png", 1, "SPGI 2-Year Stock Price Performance vs. S&P 500", "Page 1 / Executive Summary", "Yahoo Finance (2026-11-27)")

    # -------------------------------------------------------------------------
    # CHART 02: Consolidated Continuing Operations Revenue & YoY Growth
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    x = np.arange(len(yrs))
    bar_colors = [NAVY if i < 3 else BLUE for i in range(len(yrs))]
    bars = ax1.bar(x, revs, width=0.58, color=bar_colors, alpha=0.9, label="Continuing Ops Revenue ($M)")
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.text(2.6, max(revs) * 1.07, "Projected →", fontsize=9, fontweight="bold", color=GREY)
    for bar, v in zip(bars, revs):
        ax1.text(bar.get_x() + bar.get_width() / 2, v + 260, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10, color=NAVY)
    style_axes(ax1)

    ax2 = ax1.twinx()
    gx = x[1:]
    gy = rev_g[1:]
    ax2.plot(gx, gy, color=ORANGE, marker="o", lw=2.2, ms=6, label="YoY Revenue Growth (%)")
    for xi, yi in zip(gx, gy):
        ax2.text(xi, yi + 0.8, f"{yi:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 20)
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", fontsize=10, color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 2 — Continuing Operations Revenue & YoY Growth (FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_02_revenue_and_growth.png", "SPGI Oct 23, 2026 Form 8-K, Q3 2026 Form 10-Q, Analyst Estimates [ASSUMPTION].")
    log_chart("chart_02_revenue_and_growth.png", 2, "Continuing Operations Revenue & YoY Growth", "Financial Analysis", "SEC Filings & SPGI Financial Model")

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Reportable Division (Stacked Area)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.2))
    ax.stackplot(
        x, ratings_tot, mi_tot, energy_tot, indices_tot,
        labels=["S&P Global Ratings", "Market Intelligence", "S&P Global Energy (Platts/CERA)", "S&P Dow Jones Indices"],
        colors=[NAVY, BLUE, TEAL, GREEN], alpha=0.88
    )
    ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
    ax.text(2.6, 18500, "Projected (Base Case) →", fontsize=9, fontweight="bold", color="#333333")
    gross_totals = [ratings_tot[i] + mi_tot[i] + energy_tot[i] + indices_tot[i] for i in range(len(yrs))]
    for xi, gt in zip(x, gross_totals):
        ax.text(xi, gt + 350, f"${gt/1000:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
    ax.set_ylim(0, max(gross_totals) * 1.15)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Gross Segment Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 3 — Continuing Operations Revenue by Reportable Division (FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    style_axes(ax)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "July 6, 2026 Form 8-K/A Recast, Q3 2026 10-Q Note 11, Analyst Estimates [ASSUMPTION]. Excludes intersegment elim.")
    log_chart("chart_03_revenue_by_product_stacked_area.png", 3, "Revenue by Reportable Division (Stacked Area)", "Segment Analysis", "SEC Filings & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 5.2))
    b1 = np.array(geo_us)
    b2 = np.array(geo_eu)
    b3 = np.array(geo_as)
    b4 = np.array(geo_rw)
    w = 0.58
    ax.bar(x, b1, w, label="United States (~59%)", color=NAVY)
    ax.bar(x, b2, w, bottom=b1, label="European Region (~24%)", color=BLUE)
    ax.bar(x, b3, w, bottom=b1 + b2, label="Asia (~12%)", color=TEAL)
    ax.bar(x, b4, w, bottom=b1 + b2 + b3, label="Rest of World (~5%)", color=LBLUE)
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    for xi, tot in zip(x, b1 + b2 + b3 + b4):
        ax.text(xi, tot + 280, f"${tot:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_ylim(0, max(b1 + b2 + b3 + b4) * 1.15)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 4 — Continuing Operations Revenue by Geographic Region (FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    style_axes(ax)
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Q3 2026 Form 10-Q Note 11 (9M26 actual mix), FY2025 10-K Note 12, Analyst Estimates [ASSUMPTION].")
    log_chart("chart_04_revenue_by_geography_stacked_bar.png", 4, "Revenue by Geography (Stacked Bar)", "Segment Analysis", "Q3 2026 10-Q & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 05: Revenue Durability & Stream Mix (9M 2026A Actuals)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6), gridspec_kw={"width_ratios": [1, 1.35]})
    # Donut: Over-time vs Point-in-time (9M26A: $8,621M vs $2,453M = $11,074M)
    ax1.pie([8621, 2453], labels=["Over-Time / Recurring\n$8,621M (77.8%)", "Point-in-Time / Trans.\n$2,453M (22.2%)"],
            colors=[NAVY, ORANGE], startangle=90, wedgeprops=dict(width=0.42, edgecolor="white"), textprops={"fontsize": 8.8, "fontweight": "bold"})
    ax1.set_title("9M 2026A Timing Mix", fontsize=11, fontweight="bold")

    streams = ["Subscriptions", "Non-Sub / Trans.", "Non-Transaction\n(Surveillance)", "Asset-Linked\n(Indices ETFs)", "Recurring\nVariable (MI)", "Usage-Based\nRoyalties"]
    s_vals = [5042, 2453, 1618, 1062, 518, 381]
    s_cols = [NAVY, ORANGE, BLUE, GREEN, TEAL, LBLUE]
    y_pos = np.arange(len(streams))
    bars = ax2.barh(y_pos, s_vals, color=s_cols, height=0.62)
    ax2.invert_yaxis()
    for bar, v in zip(bars, s_vals):
        ax2.text(v + 90, bar.get_y() + bar.get_height() / 2, f"${v:,}M ({v/11074*100:.1f}%)", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_xlim(0, 6600)
    ax2.set_yticks(y_pos)
    ax2.set_yticklabels(streams, fontsize=8.8)
    ax2.set_xlabel("9M 2026A Revenue ($M)", fontweight="bold", fontsize=9.5)
    ax2.set_title("9M 2026A Revenue by Type ($11,074M)", fontsize=11, fontweight="bold")
    style_axes(ax2)
    fig.suptitle("Figure 5 — S&P Global Continuing Operations Revenue Durability & Type Breakdown", fontsize=12, fontweight="bold", y=0.99)
    finish_chart(fig, "chart_05_revenue_durability_mix.png", "S&P Global Q3 2026 Form 10-Q Note 11 (Nine Months Ended Sept 30, 2026).", rect=(0, 0.05, 1, 0.93))
    log_chart("chart_05_revenue_durability_mix.png", 5, "9M 2026 Revenue Durability & Type Mix", "Company Overview", "Q3 2026 10-Q Note 11")

    # -------------------------------------------------------------------------
    # CHART 06: Ratings Transaction vs Non-Transaction Revenue Build
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    ax1.bar(x, ratings_nt, width=0.56, label="Non-Transaction (Surveillance/Recurring)", color=NAVY)
    ax1.bar(x, ratings_tr, width=0.56, bottom=ratings_nt, label="Transaction (New Debt Issuance)", color=LBLUE)
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    for xi, tot, tr in zip(x, ratings_tot, ratings_tr):
        ax1.text(xi, tot + 120, f"${tot:,.0f}\n({tr/tot*100:.0f}% Tx)", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, max(ratings_tot) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylabel("Ratings Revenue ($M)", fontweight="bold", fontsize=10)
    ax1.set_title("Figure 6 — S&P Global Ratings: Transaction vs. Non-Transaction Revenue (FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax1.legend(loc="upper left", frameon=False, fontsize=9)
    style_axes(ax1)
    finish_chart(fig, "chart_06_ratings_trans_vs_nontrans.png", "FY2025 10-K Note 12, Q3 2026 10-Q Note 11, Analyst Estimates [ASSUMPTION].")
    log_chart("chart_06_ratings_trans_vs_nontrans.png", 6, "Ratings Transaction vs. Non-Transaction Mix", "Segment Analysis", "SEC Filings & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 07: U.S. Corporate Debt Maturity Wall (2026–2030, $6.08T Total)
    # -------------------------------------------------------------------------
    mw_yrs = ["2026", "2027", "2028 (Peak)", "2029", "2030"]
    mw_tot = [908, 1120, 1460, 1330, 1260]  # $B from S&P Global Ratings Credit Trends (2026)
    # Speculative-grade share rises from ~18% in 2026 to ~41% in 2028
    mw_hy_pct = [0.18, 0.28, 0.41, 0.38, 0.34]
    mw_hy = [t * p for t, p in zip(mw_tot, mw_hy_pct)]
    mw_ig = [t - h for t, h in zip(mw_tot, mw_hy)]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    mx = np.arange(len(mw_yrs))
    ax.bar(mx, mw_ig, width=0.55, label="Investment-Grade Maturities ($B)", color=NAVY)
    ax.bar(mx, mw_hy, width=0.55, bottom=mw_ig, label="Speculative-Grade / High-Yield Maturities ($B)", color=ORANGE)
    for xi, tot, hp in zip(mx, mw_tot, mw_hy_pct):
        ax.text(xi, tot + 30, f"${tot:,}B\n({hp*100:.0f}% HY)", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.set_ylim(0, 1750)
    ax.set_xticks(mx)
    ax.set_xticklabels(mw_yrs, fontsize=10, fontweight="bold")
    ax.set_ylabel("Scheduled Maturities ($ Billions)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 7 — S&P-Rated U.S. Corporate Debt Maturity Wall: $6.08 Trillion (2026–2030)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    style_axes(ax)
    finish_chart(fig, "chart_07_us_corporate_maturity_wall.png", "S&P Global Ratings Credit Trends (2026); HY split for 2027/29/30 interpolated from S&P 2026 (18%) & 2028 (41%) disclosures [ASSUMPTION].")
    log_chart("chart_07_us_corporate_maturity_wall.png", 7, "S&P-Rated U.S. Corporate Maturity Wall (2026–2030)", "Industry & Drivers", "S&P Global Ratings Credit Trends (2026)")

    # -------------------------------------------------------------------------
    # CHART 08: S&P Dow Jones Indices Revenue Build (73% SPGI / 27% CME JV)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.9))
    ax.bar(x, indices_al, width=0.56, label="Asset-Linked Fees (ETFs & Mutual Funds)", color=GREEN)
    ax.bar(x, indices_ed, width=0.56, bottom=indices_al, label="ETD Royalties & Data Subscriptions", color=TEAL)
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    for xi, tot in zip(x, indices_tot):
        ax.text(xi, tot + 65, f"${tot:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_ylim(0, max(indices_tot) * 1.16)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Indices Revenue ($M)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 8 — S&P Dow Jones Indices Revenue Growth (Asset-Linked vs. ETD & Data)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    style_axes(ax)
    finish_chart(fig, "chart_08_indices_growth_and_mix.png", "FY2025 10-K Note 12, Q3 2026 10-Q Note 11, Analyst Estimates [ASSUMPTION]. 100% consolidated (27% CME NCI).")
    log_chart("chart_08_indices_growth_and_mix.png", 8, "S&P Dow Jones Indices Revenue Build", "Segment Analysis", "SEC Filings & Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 09: Division Adjusted Operating Margins (FY2025A Recast vs 9M 2026A)
    # -------------------------------------------------------------------------
    segs = ["S&P Dow Jones\nIndices", "S&P Global\nRatings", "S&P Global\nEnergy", "Market\nIntelligence", "Consolidated\nSPGI"]
    m_25 = [70.3, 65.1, 45.9, 33.0, 51.3]  # July 6 8-K/A Recast FY25A
    m_26 = [72.1, 67.2, 47.9, 35.0, 53.6]  # Q3 2026 ER 9M 2026A
    fig, ax = plt.subplots(figsize=(9, 4.8))
    sx = np.arange(len(segs))
    bw = 0.36
    b25 = ax.bar(sx - bw / 2, m_25, bw, label="FY2025A (Recast)", color=LBLUE)
    b26 = ax.bar(sx + bw / 2, m_26, bw, label="9M 2026A (Actual)", color=NAVY)
    for b, v in zip(b25, m_25):
        ax.text(b.get_x() + b.get_width() / 2, v + 1.0, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.5, color="#444444")
    for b, v in zip(b26, m_26):
        ax.text(b.get_x() + b.get_width() / 2, v + 1.0, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 84)
    ax.set_xticks(sx)
    ax.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Non-GAAP Adjusted Operating Margin (%)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 9 — Division Non-GAAP Adjusted Operating Margins: FY2025A Recast vs. 9M 2026A", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9.5)
    style_axes(ax)
    finish_chart(fig, "chart_09_segment_adj_margins.png", "July 6, 2026 Form 8-K/A Recast; Q3 2026 Earnings Release Exhibit 5 (filed 2026-10-27).")
    log_chart("chart_09_segment_adj_margins.png", 9, "Division Adjusted Operating Margin Comparison", "Segment Analysis", "July 6 8-K/A & Q3 2026 ER")

    # -------------------------------------------------------------------------
    # CHART 10: Consolidated Margin Trajectory (GAAP vs Recurring vs Adjusted)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.9))
    ax.plot(x, ebitdam, color=NAVY, marker="o", lw=2.3, label="Recurring GAAP EBITDA Margin (%)")
    ax.plot(x, adj_opm, color=GREEN, marker="s", lw=2.1, ls="--", label="Non-GAAP Adjusted Operating Margin (%)")
    ax.plot(x, rec_ebitm, color=BLUE, marker="^", lw=2.1, label="Recurring GAAP EBIT Margin (incl. Deal Amort & SBC)")
    ax.plot(x, gaap_opm, color=ORANGE, marker="d", lw=1.6, ls=":", label="Reported GAAP Operating Margin (incl. Disp. Gains)")
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    for xi in (0, 2, 3, 7):
        ax.text(xi, ebitdam[xi] + 1.1, f"{ebitdam[xi]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(xi, rec_ebitm[xi] - 2.3, f"{rec_ebitm[xi]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=BLUE)
    ax.set_ylim(28, 62)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 10 — Consolidated Margin Expansion: GAAP vs. Non-GAAP Reconciliation (FY2023A–FY2030E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5)
    style_axes(ax)
    finish_chart(fig, "chart_10_profitability_margins_trend.png", "Oct 23, 2026 Form 8-K, Q3 2026 10-Q, SPGI Financial Model [ASSUMPTION].")
    log_chart("chart_10_profitability_margins_trend.png", 10, "Consolidated Margin Trajectory (GAAP vs. Non-GAAP)", "Financial Analysis", "Income Statement Model")

    # -------------------------------------------------------------------------
    # CHART 11: GAAP vs. Non-GAAP Adjusted Diluted EPS
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9, 4.9))
    bw = 0.36
    b_g = ax.bar(x - bw / 2, gaap_eps, bw, label="GAAP Diluted EPS ($)", color=LBLUE)
    b_a = ax.bar(x + bw / 2, adj_eps, bw, label="Non-GAAP Adjusted Diluted EPS ($)", color=NAVY)
    ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
    for b, v in zip(b_g, gaap_eps):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.45, f"${v:.2f}", ha="center", va="bottom", fontsize=7.5, color="#333333")
    for b, v in zip(b_a, adj_eps):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.45, f"${v:.2f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(adj_eps) * 1.18)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.5)
    ax.set_ylabel("Diluted EPS ($ / Share)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 11 — GAAP vs. Non-GAAP Adjusted Diluted EPS (FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9.5)
    style_axes(ax)
    finish_chart(fig, "chart_11_eps_gaap_vs_adjusted.png", "Oct 23, 2026 Form 8-K, Q3 2026 ER Guidance ($17.70–$17.95 FY26E Adj EPS), Analyst Estimates [ASSUMPTION].")
    log_chart("chart_11_eps_gaap_vs_adjusted.png", 11, "GAAP vs. Non-GAAP Adjusted Diluted EPS", "Financial Analysis", "Income Statement Model")

    # -------------------------------------------------------------------------
    # CHART 12: Free Cash Flow, Capital Returns & Share Count Reduction
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    bw = 0.35
    ax1.bar(x - bw / 2, fcf_spgi, bw, label="FCF Attributable to SPGI ($M)", color=NAVY)
    ax1.bar(x + bw / 2, buybacks, bw, label="Share Repurchases ($M)", color=TEAL)
    ax1.bar(x + bw / 2, dividends, bw, bottom=buybacks, label="Common Dividends ($M)", color=LBLUE)
    ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
    ax1.set_ylim(0, max(max(fcf_spgi), max([b + d for b, d in zip(buybacks, dividends)])) * 1.22)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=9.5)
    ax1.set_ylabel("USD Millions ($M)", fontweight="bold", fontsize=10, color=NAVY)
    style_axes(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="o", lw=2.2, label="Weighted-Avg Diluted Shares (M)")
    for xi, sh in zip(x, dil_sh):
        ax2.text(xi, sh + 2.8, f"{sh:.1f}M", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax2.set_ylim(220, 345)
    ax2.set_ylabel("Diluted Shares (Millions)", fontweight="bold", fontsize=10, color=RED)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    ax1.set_title("Figure 12 — Free Cash Flow, Capital Returns & Diluted Share Reduction (FY2023A–FY2030E)", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.2)
    finish_chart(fig, "chart_12_fcf_and_capital_return.png", "FY2025 10-K, Q3 2026 10-Q (FY26E >$7B buybacks funded by FCF + $1.97B Mobility proceeds), Model [ASSUMPTION].")
    log_chart("chart_12_fcf_and_capital_return.png", 12, "Free Cash Flow, Capital Returns & Share Count", "Cash Flow & Capital Allocation", "Cash Flow Statement Model")

    # -------------------------------------------------------------------------
    # CHART 13: Senior Notes Maturity Wall + Leverage Profile
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6), gridspec_kw={"width_ratios": [1.35, 1]})
    mat_yrs = ["2027", "2028", "2029", "2030", "2031*", "2032-33", "2034-36*", "2037-62"]
    mat_existing = [1748, 774, 2723, 597, 596, 2227, 396, 3301]
    mat_nov26 = [0, 0, 0, 0, 750, 0, 1250, 0]  # Nov 18, 2026 $2.0B Senior Notes
    mx = np.arange(len(mat_yrs))
    ax1.bar(mx, mat_existing, width=0.58, label="Sept 30, 2026 Notes ($12.4B)", color=NAVY)
    ax1.bar(mx, mat_nov26, width=0.58, bottom=mat_existing, label="Nov 18, 2026 Notes ($2.0B)", color=ORANGE)
    for xi, e, n in zip(mx, mat_existing, mat_nov26):
        ax1.text(xi, e + n + 80, f"${(e+n)/1000:.1f}B", ha="center", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, 3900)
    ax1.set_xticks(mx)
    ax1.set_xticklabels(mat_yrs, fontsize=8.5, rotation=20)
    ax1.set_ylabel("Principal ($M)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Senior Notes Maturity Profile ($M)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8)
    style_axes(ax1)

    bs_yrs = ["FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    nd_eb = [float(ws_bs.cell(54, c).value) for c in range(2, 10)]
    gd_eb = [float(ws_bs.cell(53, c).value) for c in range(2, 10)]
    bx = np.arange(len(bs_yrs))
    ax2.plot(bx, gd_eb, color=NAVY, marker="o", lw=2.0, label="Gross Debt / EBITDA")
    ax2.plot(bx, nd_eb, color=TEAL, marker="s", lw=2.0, label="Net Debt / EBITDA")
    ax2.axhspan(2.0, 2.5, color=LGREY, alpha=0.45, label="Target Band (2.0x–2.5x)")
    ax2.axhline(4.0, color=RED, ls=":", lw=1.2, label="Covenant Limit (4.0x)")
    ax2.set_ylim(0.5, 4.4)
    ax2.set_xticks(bx)
    ax2.set_xticklabels(bs_yrs, fontsize=8, rotation=25)
    ax2.set_ylabel("Leverage Ratio (x)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Leverage vs. Target & Covenant", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=7.3)
    style_axes(ax2)
    fig.suptitle("Figure 13 — S&P Global Debt Maturity Wall (incl. Nov 2026 Offering) & Leverage Trajectory", fontsize=11.5, fontweight="bold", y=0.99)
    finish_chart(fig, "chart_13_debt_maturity_profile.png", "Q3 2026 Form 10-Q Note 4; Form 8-K filed 2026-11-17 ($2.0B Senior Notes); Balance Sheet Model.", rect=(0, 0.05, 1, 0.93))
    log_chart("chart_13_debt_maturity_profile.png", 13, "Debt Maturity Wall & Leverage Trajectory", "Balance Sheet & Credit", "Q3 2026 10-Q Note 4 & Nov 2026 8-K")

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Comparison (Verified Model Outputs)
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
    sc_yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # Exact verified scenario revenues from Bear / Base / Bull runs
    rev_base = [13589, 14708, 15815, 16969, 18116, 19259]
    rev_bear = [13589, 14490, 14687, 15115, 15602, 16109]
    rev_bull = [13589, 14898, 16496, 18084, 19660, 21268]
    sx = np.arange(len(sc_yrs))
    ax1.plot(sx, rev_bull, color=GREEN, marker="^", lw=2.2, label="Bull Case (9.4% CAGR)")
    ax1.plot(sx, rev_base, color=NAVY, marker="o", lw=2.3, label="Base Case (7.2% CAGR)")
    ax1.plot(sx, rev_bear, color=RED, marker="v", lw=2.0, ls="--", label="Bear Case (3.5% CAGR)")
    ax1.fill_between(sx, rev_bear, rev_bull, color=LBLUE, alpha=0.14)
    ax1.text(5, rev_bull[-1] + 350, f"${rev_bull[-1]/1000:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax1.text(5, rev_base[-1] + 350, f"${rev_base[-1]/1000:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.text(5, rev_bear[-1] - 900, f"${rev_bear[-1]/1000:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=RED)
    ax1.set_ylim(12000, 23200)
    ax1.set_xticks(sx)
    ax1.set_xticklabels(sc_yrs, fontsize=9)
    ax1.set_ylabel("Continuing Ops Revenue ($M)", fontweight="bold", fontsize=9.5)
    ax1.set_title("Revenue Scenarios ($M)", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    style_axes(ax1)

    sc_labels = ["Bear Case\n(SELL)", "Current\nPrice", "Base Case\n(HOLD)", "Bull Case\n(BUY)"]
    sc_px = [375.21, curr_px, target_px, 545.42]
    sc_cols = [RED, GREY, NAVY, GREEN]
    bars = ax2.bar(np.arange(4), sc_px, width=0.55, color=sc_cols, alpha=0.9)
    for b, v in zip(bars, sc_px):
        pct = (v / curr_px - 1) * 100
        lbl = f"${v:.2f}\n({pct:+.1f}%)" if v != curr_px else f"${v:.2f}\n(Spot)"
        ax2.text(b.get_x() + b.get_width() / 2, v + 12, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax2.set_ylim(0, 640)
    ax2.set_xticks(np.arange(4))
    ax2.set_xticklabels(sc_labels, fontsize=9, fontweight="bold")
    ax2.set_ylabel("Implied 12M Target Price ($/sh)", fontweight="bold", fontsize=9.5)
    ax2.set_title("Scenario Implied Price Targets ($/sh)", fontsize=10.5, fontweight="bold")
    style_axes(ax2)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Analysis: Revenue & Blended Implied Share Prices", fontsize=11.5, fontweight="bold", y=0.99)
    finish_chart(fig, "chart_14_scenario_revenue_eps.png", "SPGI Financial Model (Assumptions & Drivers Case 1/2/3 toggle); Market close 2026-11-27.", rect=(0, 0.05, 1, 0.93))
    log_chart("chart_14_scenario_revenue_eps.png", 14, "Bear / Base / Bull Scenario Comparison", "Scenario Analysis", "SPGI Financial Model (Cases 1–3)")

    # -------------------------------------------------------------------------
    # CHART 15: 3-Year Relative Performance vs Peers (Rebased to 100)
    # -------------------------------------------------------------------------
    p3y = prices.loc["2023-11-27":, ["SPGI", "MCO", "MSCI", "FDS", "VRSK", "ICE", "^GSPC"]].dropna()
    norm = p3y / p3y.iloc[0] * 100
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    styles = [
        ("SPGI", NAVY, 2.5, "-", "SPGI"),
        ("MCO", BLUE, 1.6, "-", "MCO"),
        ("MSCI", GREEN, 1.5, "-", "MSCI"),
        ("ICE", TEAL, 1.5, "-", "ICE"),
        ("^GSPC", "#444444", 1.5, "--", "S&P 500"),
        ("VRSK", ORANGE, 1.3, ":", "VRSK"),
        ("FDS", RED, 1.5, "-.", "FDS"),
    ]
    for col_k, col_c, lw, ls, lbl in styles:
        end_v = norm[col_k].iloc[-1]
        ax.plot(norm.index, norm[col_k], color=col_c, lw=lw, ls=ls, label=f"{lbl} ({end_v-100:+.0f}%)")
    ax.axhline(100, color=GREY, lw=0.8, ls=":")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=6))
    ax.set_ylabel("Indexed Price Performance (Nov 2023 = 100)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 15 — 3-Year Relative Share Price Performance: SPGI vs. Key Peers & S&P 500", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    style_axes(ax)
    finish_chart(fig, "chart_15_relative_share_performance.png", "Yahoo Finance daily closing prices (2023-11-27 to 2026-11-27). Note: SPGI reflects July 1, 2026 Mobility spin-off price adjustment.")
    log_chart("chart_15_relative_share_performance.png", 15, "3-Year Relative Performance vs. Peers", "Competitive Positioning", "Yahoo Finance (2026-11-27)")

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF Sensitivity 5x5 Heatmap (Float-safe fmt='.2f')
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_dcf.cell(81 + i, 2).value) * 100 for i in range(5)]
    tg_vals = [float(ws_dcf.cell(80, 3 + j).value) * 100 for j in range(5)]
    mat = np.array([[float(ws_dcf.cell(81 + i, 3 + j).value) for j in range(5)] for i in range(5)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in tg_vals])

    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(
        df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=curr_px,
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
        annot_kws={"size": 10, "weight": "bold"}, ax=ax
    )
    # Highlight Base center cell border
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title(f"Figure 16 — DCF Perpetuity Sensitivity ($/sh; Base = ${mat[2,2]:.2f} vs. Spot ${curr_px:.2f})", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "SPGI Financial Model (DCF!B80:G85 live SUMPRODUCT formulas). Highlighted cell = Base WACC 9.13% / g 3.00%.")
    log_chart("chart_28_dcf_sensitivity_heatmap.png", 16, "DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal g)", "Valuation Analysis", "SPGI Financial Model (DCF Tab)")

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Valuation Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["B61"].value)
    pv_tv_exit = float(ws_dcf["C62"].value)
    ev_exit = float(ws_dcf["C63"].value)
    g_debt = -float(ws_dcf["B17"].value)
    nci_val = -float(ws_dcf["B21"].value)
    cash_eq = float(ws_dcf["B19"].value) + float(ws_dcf["B20"].value)
    eq_exit = float(ws_dcf["C71"].value)

    wf_labels = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (19.5x)", "Implied\nEV", "Less:\nGross Debt", "Less: CME\n27% NCI", "Plus: Cash &\nEq. Inv.", "Implied\nEquity Val"]
    wf_vals = [pv_ufcf, pv_tv_exit, ev_exit, g_debt, nci_val, cash_eq, eq_exit]
    bottoms = [0, pv_ufcf, 0, ev_exit + g_debt, ev_exit + g_debt + nci_val, ev_exit + g_debt + nci_val, 0]
    heights = [pv_ufcf, pv_tv_exit, ev_exit, -g_debt, -nci_val, cash_eq, eq_exit]
    wf_cols = [BLUE, LBLUE, NAVY, RED, ORANGE, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    wx = np.arange(len(wf_labels))
    bars = ax.bar(wx, heights, bottom=bottoms, width=0.58, color=wf_cols, alpha=0.92, edgecolor="white")
    for xi, (val, bot, h) in enumerate(zip(wf_vals, bottoms, heights)):
        y_txt = bot + h + 2800
        sign_s = f"${val/1000:.1f}B" if val >= 0 else f"-${abs(val)/1000:.1f}B"
        ax.text(xi, y_txt, sign_s, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="#222222")
    ax.set_ylim(0, ev_exit * 1.16)
    ax.set_xticks(wx)
    ax.set_xticklabels(wf_labels, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("USD Millions ($M)", fontweight="bold", fontsize=10)
    ax.yaxis.set_major_formatter(mtick.FuncFormatter(lambda v, _: f"${v/1000:.0f}B"))
    ax.set_title(f"Figure 17 — DCF Enterprise-to-Equity Bridge (Exit Multiple Basis: ${eq_exit/float(ws_dcf['B15'].value):.2f}/sh)", fontsize=11.5, fontweight="bold", pad=12)
    style_axes(ax)
    finish_chart(fig, "chart_29_dcf_value_bridge.png", "SPGI Financial Model (DCF Tab); Balance sheet bridge per Q3 2026 Form 10-Q (Sept 30, 2026).")
    log_chart("chart_29_dcf_value_bridge.png", 17, "DCF Enterprise-to-Equity Valuation Bridge", "Valuation Analysis", "SPGI Financial Model (DCF Tab)")

    # -------------------------------------------------------------------------
    # CHART 30: Peer Comps Scatter — EBITDA Margin vs. NTM EV/EBITDA
    # -------------------------------------------------------------------------
    p_tkrs, p_mgn, p_mult = [], [], []
    for r in range(6, 14):
        p_tkrs.append(ws_cp.cell(r, 2).value)
        p_mgn.append(float(ws_cp.cell(r, 9).value) * 100)
        p_mult.append(float(ws_cp.cell(r, 13).value))
    spgi_mgn = float(ws_cp.cell(20, 9).value) * 100
    spgi_mult = float(ws_cp.cell(20, 13).value)

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    ax.scatter(p_mgn, p_mult, s=110, color=BLUE, alpha=0.85, edgecolors=NAVY, lw=1.0, label="Financial Data & Exchange Peers")
    ax.scatter([spgi_mgn], [spgi_mult], s=180, color=RED, marker="*", zorder=6, label=f"SPGI ({spgi_mgn:.1f}% margin, {spgi_mult:.1f}x NTM)")
    offsets = {"MCO": (7, 6), "MSCI": (-28, 8), "FDS": (8, 5), "VRSK": (-30, 8), "ICE": (8, -12), "NDAQ": (8, 5), "CME": (-28, 7), "TRI": (8, 5)}
    for t, m, mu in zip(p_tkrs, p_mgn, p_mult):
        dx, dy = offsets.get(t, (6, 6))
        ax.annotate(f"{t} ({mu:.1f}x)", xy=(m, mu), xytext=(dx, dy), textcoords="offset points", fontsize=8.8, fontweight="bold", color="#333333")
    ax.annotate(f"SPGI ({spgi_mult:.1f}x)", xy=(spgi_mgn, spgi_mult), xytext=(10, -14), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)

    # Trendline across peers
    z = np.polyfit(p_mgn, p_mult, 1)
    xl = np.linspace(min(p_mgn) - 3, max(p_mgn) + 3, 50)
    ax.plot(xl, np.poly1d(z)(xl), color=GREY, ls="--", lw=1.2, alpha=0.7, label="Peer Regression Line")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10)
    ax.set_ylabel("NTM EV / EBITDA Multiple (x)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 18 — Peer Valuation Benchmarking: LTM EBITDA Margin vs. NTM EV/EBITDA", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    style_axes(ax)
    finish_chart(fig, "chart_30_comps_margin_vs_multiple.png", "Yahoo Finance peer multiples as of 2026-11-27 close; SPGI Continuing Ops per Model (Comps & SOTP Tab).")
    log_chart("chart_30_comps_margin_vs_multiple.png", 18, "Peer Benchmarking: Margin vs. NTM EV/EBITDA", "Comparable Companies", "Yahoo Finance & Comps Tab")

    # -------------------------------------------------------------------------
    # CHART 31: Sum-of-the-Parts (SOTP) Division Valuation & 27% CME NCI Bridge
    # -------------------------------------------------------------------------
    sotp_names = ["Ratings\n(21.0x)", "Indices 100%\n(23.5x)", "Energy\n(19.0x)", "Market Intel.\n(15.0x)", "Corp.\nUnalloc.", "Less: Net Debt\n+ Eq Inv", "Less: CME 27%\nIndices NCI", "SOTP SPGI\nEquity Val"]
    sotp_vals = [
        float(ws_cp["H31"].value), float(ws_cp["H32"].value), float(ws_cp["H33"].value),
        float(ws_cp["H34"].value), float(ws_cp["H35"].value), float(ws_cp["H37"].value),
        float(ws_cp["H38"].value), float(ws_cp["H39"].value)
    ]
    sotp_cols = [NAVY, GREEN, TEAL, BLUE, GREY, RED, ORANGE, "#1B365D"]
    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    sx = np.arange(len(sotp_names))
    bars = ax.bar(sx, [v / 1000 for v in sotp_vals], width=0.58, color=sotp_cols, alpha=0.92)
    ax.axhline(0, color="#333333", lw=0.9)
    for xi, v in enumerate(sotp_vals):
        yb = v / 1000
        va = "bottom" if yb >= 0 else "top"
        off = 2.8 if yb >= 0 else -2.8
        ax.text(xi, yb + off, f"${yb:.1f}B" if yb >= 0 else f"-${abs(yb):.1f}B", ha="center", va=va, fontsize=8.5, fontweight="bold")
    ax.set_ylim(-24, 172)
    ax.set_xticks(sx)
    ax.set_xticklabels(sotp_names, fontsize=8.3, fontweight="bold")
    ax.set_ylabel("Implied Value ($ Billions)", fontweight="bold", fontsize=10)
    sotp_px = float(ws_cp["F40"].value)
    ax.set_title(f"Figure 19 — Sum-of-the-Parts (SOTP) Valuation: ${sotp_px:.2f}/sh (Explicit $11.3B CME 27% Indices NCI)", fontsize=11.3, fontweight="bold", pad=12)
    style_axes(ax)
    finish_chart(fig, "chart_31_sotp_valuation_bridge.png", "SPGI Financial Model (Comps & SOTP Tab, FY27E Segment EBITDA multiples). Deducts full 27% of Indices SOTP EV ($11.1B) + $0.1B other NCI.")
    log_chart("chart_31_sotp_valuation_bridge.png", 19, "Sum-of-the-Parts (SOTP) Valuation & CME NCI Bridge", "Valuation Analysis", "SPGI Financial Model (Comps & SOTP Tab)")

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    ff_methods = [
        "DCF — Perpetuity Growth\n(25% Wt; WACC 9.13%, g 3.0%)",
        "DCF — Exit EV/EBITDA\n(25% Wt; 19.5x FY30E)",
        "Trading Comps — NTM EV/EBITDA\n(20% Wt; 17.5x–20.9x)",
        "Trading Comps — Fwd Adj. P/E\n(15% Wt; 22.2x–24.4x)",
        "Sum-of-the-Parts (SOTP)\n(15% Wt; Post-Spin Pure-Play)",
        "BLENDED 12M PRICE TARGET\n(100% Weighted Base Case)",
    ]
    ff_lows = [float(ws_exec.cell(r, 3).value) for r in (18, 19, 20, 21, 22, 24)]
    ff_mids = [float(ws_exec.cell(r, 4).value) for r in (18, 19, 20, 21, 22, 24)]
    ff_highs = [float(ws_exec.cell(r, 6).value) for r in (18, 19, 20, 21, 22, 24)]
    ff_cols = [BLUE, LBLUE, TEAL, GREEN, ORANGE, NAVY]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y_pos = np.arange(len(ff_methods))
    for i, (lo, mid, hi, col) in enumerate(zip(ff_lows, ff_mids, ff_highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=col, alpha=0.86, edgecolor="white")
        ax.scatter([mid], [i], color="white", edgecolors="#222222", s=42, zorder=5)
        ax.text(lo - 6, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#333333")
        ax.text(hi + 6, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#333333")
        ax.text(mid, i - 0.35, f"Mid: ${mid:.2f}", va="bottom", ha="center", fontsize=7.6, fontweight="bold", color="#111111")

    ax.axvline(curr_px, color=RED, ls="--", lw=1.9, label=f"Current Price: ${curr_px:.2f} (2026-11-27)")
    ax.axvline(target_px, color="#111111", ls="-", lw=1.9, label=f"12M Blended Target: ${target_px:.2f} (HOLD, +2.6%)")
    ax.invert_yaxis()
    ax.set_xlim(250, 665)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(ff_methods, fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($ / Share)", fontweight="bold", fontsize=10)
    ax.set_title("Figure 20 — S&P Global Valuation Football Field Across 5 Institutional Methodologies", fontsize=12, fontweight="bold", pad=26)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.08), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    finish_chart(fig, "chart_32_valuation_football_field.png", "SPGI Financial Model (Executive Summary, DCF, Comps & SOTP Tabs); Market close 2026-11-27.")
    log_chart("chart_32_valuation_football_field.png", 20, "Valuation Football Field (5 Methodologies)", "Valuation Summary", "SPGI Financial Model")

    # Write chart_index.txt & verify every generated PNG via PIL
    idx_lines = [
        "S&P GLOBAL INC. (NYSE: SPGI) — INITIATING COVERAGE CHART INDEX",
        "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 92,
        f"Total Charts Generated: {len(index_entries)}",
        "",
    ]
    for fig_num, fname, title, section, source in index_entries:
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        idx_lines.append(f"Figure {fig_num:02d} | {fname:45s} | {w_px}x{h_px} px | {kb:6.1f} KB | Section: {section} | {title} | Source: {source}")

    idx_lines.extend([
        "",
        "Omitted Optional Catalog Charts (No-Fabrication Compliance):",
        "- Customer Cohort Retention / LTV-CAC: Not disclosed in SPGI primary SEC filings (10-K / 10-Q).",
        "- Precedent M&A Transactions Grid: Omitted from primary valuation weighting because SPGI is not an active M&A takeover target; OSTTRA ($3.1B) and With Intelligence ($1.8B) transactions are documented directly in prose.",
    ])

    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(index_entries)} charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
