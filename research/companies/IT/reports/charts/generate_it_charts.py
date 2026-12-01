#!/usr/bin/env python3
"""
Task 4: Generate 23 Institutional 300 DPI PNG Charts + chart_index.txt for Gartner, Inc. (NYSE: IT)
Reads directly from recalculated IT_Financial_Model_2026-11-30.xlsx (data_only=True) and live yfinance CSV/JSON.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd
import seaborn as sns
from openpyxl import load_workbook
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[5]
MODEL_PATH = REPO_ROOT / "research/companies/IT/models/IT_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/IT/data"
OUT_DIR = REPO_ROOT / "research/companies/IT/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
GREEN = "#4E9A51"
RED = "#C00000"
ORANGE = "#D97724"
GREY = "#7F7F7F"
DARK_GREY = "#404040"


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.01, 0.005, f"Source: {source}", fontsize=8, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify integrity with PIL
    with Image.open(out) as im:
        assert im.size[0] >= 800 and im.size[1] >= 400, f"Low-res chart {filename}: {im.size}"
    return out


def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--")
    ax.grid(axis="x", visible=False)


def main():
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual columns: FY22A(3), FY23A(4), FY24A(5), FY25A(6), FY26E(8), FY27E(9), FY28E(10), FY29E(11), FY30E(12)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]
    last_act_idx = 3  # FY2025A

    def row_vals(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value or 0.0) for c in cols]

    chart_log = []

    # 1. chart_01: 24-Month Stock Price Performance vs S&P 500
    it_df = pd.read_csv(DATA_DIR / "it_price_history.csv", index_col=0, parse_dates=True)
    sp_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True)
    it_df.index = pd.to_datetime(it_df.index, utc=True).tz_localize(None)
    sp_df.index = pd.to_datetime(sp_df.index, utc=True).tz_localize(None)
    cut = pd.Timestamp("2024-11-27")
    df_p = pd.concat([it_df["Close"].rename("IT"), sp_df["Close"].rename("SP500")], axis=1).dropna()
    df_p = df_p[df_p.index >= cut]
    sp_rebased = df_p["SP500"] / df_p["SP500"].iloc[0] * df_p["IT"].iloc[0]

    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(df_p.index, df_p["IT"], color=NAVY, linewidth=2.2, label="Gartner, Inc. (NYSE: IT)")
    ax.plot(df_p.index, sp_rebased, color=GREY, linewidth=1.6, linestyle="--", label="S&P 500 (Rebased to IT Start)")
    ax.axhline(277.0, color=GREEN, linestyle=":", linewidth=1.6, label="12M Target Price: $277.00 (+48.5%)")
    pk_dt = df_p["IT"].idxmax(); pk_val = df_p["IT"].max()
    lo_dt = df_p["IT"].idxmin(); lo_val = df_p["IT"].min()
    ax.scatter([pk_dt, lo_dt, df_p.index[-1]], [pk_val, lo_val, df_p["IT"].iloc[-1]], color=[ORANGE, RED, NAVY], s=40, zorder=5)
    ax.annotate(f"Close Peak: ${pk_val:.2f}\n({pk_dt.strftime('%b %Y')})", xy=(pk_dt, pk_val), xytext=(14, -22), textcoords="offset points", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax.annotate(f"Close Low: ${lo_val:.2f}\n({lo_dt.strftime('%b %Y')})", xy=(lo_dt, lo_val), xytext=(14, -14), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED)
    ax.annotate(f"Close: ${df_p['IT'].iloc[-1]:.2f}", xy=(df_p.index[-1], df_p["IT"].iloc[-1]), xytext=(-85, 28), textcoords="offset points", fontsize=8.8, fontweight="bold", color=NAVY, arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.set_ylabel("Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 — Gartner (IT) 24-Month Share Price Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (2024-11-27 to 2026-11-27 close); Equity Research Estimates.")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance daily closes (2024-11-27 to 2026-11-27)"))

    # 2. chart_02: Total Consolidated Revenue & YoY Growth %
    revs = row_vals(ws_is, 6)
    rev_g = [np.nan] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    x = np.arange(len(ann_lbls))
    colors = [NAVY if i <= last_act_idx else LT_BLUE for i in range(len(ann_lbls))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.9, label="Total Revenue ($M)")
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.text(last_act_idx + 0.65, max(revs) * 1.04, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY)
    for b, val in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, val + 110, f"${val:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_GREY)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.0, label="YoY Growth (%)")
    ax2.axhline(0, color=GREY, linewidth=0.7, linestyle=":")
    for xi, gv in zip(x[1:], rev_g[1:]):
        ax2.text(xi, gv + (0.6 if gv >= 0 else -1.1), f"{gv:+.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax2.set_ylim(-5, 13)
    ax1.set_title("Figure 2 — Consolidated Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    clean_ax(ax1); ax2.spines["top"].set_visible(False)
    lines1, l1 = ax1.get_legend_handles_labels(); lines2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Gartner FY23/FY25 10-K, Q3 2026 10-Q; IT_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab (FY2022A-FY2030E)"))

    # 3. chart_03 (CORE PRIORITY): Revenue by Product / Segment — Stacked Area
    seg_ins = row_vals(ws_rev, 6)
    seg_conf = row_vals(ws_rev, 7)
    seg_cons = row_vals(ws_rev, 8)
    seg_oth = row_vals(ws_rev, 9)
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(
        x, seg_ins, seg_conf, seg_cons, seg_oth,
        labels=["Business & Tech Insights", "Conferences", "Consulting", "Other (Digital Markets — Divested Feb 2026)"],
        colors=[NAVY, BLUE, LT_BLUE, "#BFBFBF"], alpha=0.9,
    )
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.65, max(revs) * 0.96, "Projected [ASSUMPTION] →", fontsize=8.5, color=DARK_GREY)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 — Revenue by Reportable Segment (FY2022A–FY2030E, Stacked Area)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Gartner FY23/FY25 10-K Note 16 & Q3 2026 10-Q; IT_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core)", "Revenue Model tab (Segments FY2022A-FY2030E)"))

    # 4. chart_04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
    geo_us = row_vals(ws_rev, 30)
    geo_emea = row_vals(ws_rev, 31)
    geo_oth = row_vals(ws_rev, 32)
    fig, ax = plt.subplots(figsize=(9, 5.0))
    w = 0.58
    ax.bar(x, geo_us, w, label="United States & Canada", color=NAVY)
    ax.bar(x, geo_emea, w, bottom=geo_us, label="EMEA", color=BLUE)
    ax.bar(x, geo_oth, w, bottom=np.array(geo_us) + np.array(geo_emea), label="Other International (APAC/LATAM)", color=LT_BLUE)
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.2)
    for xi, tot, us in zip(x, revs, geo_us):
        ax.text(xi, tot + 100, f"${tot:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold")
        ax.text(xi, us / 2, f"{us/tot*100:.0f}%", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(revs) * 1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 — Revenue by Primary Geographic Market (FY2022A–FY2030E, Stacked Bar)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Gartner FY23/FY25 10-K Note 9 & Q3 2026 10-Q Note 4; IT_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core)", "Revenue Model tab (Geography FY2022A-FY2030E)"))

    # 5. chart_05: Insights Contract Value (GTS vs GBS)
    cv_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    cv_lbls = [ws_rev.cell(4, c).value.replace("LTM Q3 2026", "Q3 2026A") for c in cv_cols]
    gts_cv = [v / 1000.0 for v in row_vals(ws_rev, 38, cv_cols)]
    gbs_cv = [v / 1000.0 for v in row_vals(ws_rev, 39, cv_cols)]
    tot_cv = [a + b for a, b in zip(gts_cv, gbs_cv)]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    xc = np.arange(len(cv_lbls))
    ax.bar(xc, gts_cv, 0.58, label="Global Technology Sales (GTS)", color=NAVY)
    ax.bar(xc, gbs_cv, 0.58, bottom=gts_cv, label="Global Business Sales (GBS)", color=LT_BLUE)
    ax.axvline(4.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for xi, tv in zip(xc, tot_cv):
        ax.text(xi, tv + 0.12, f"${tv:.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.set_xticks(xc); ax.set_xticklabels(cv_lbls, rotation=20, ha="right", fontsize=8.5)
    ax.set_ylabel("Contract Value ($ Billions, FX-Neutral)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, max(tot_cv) * 1.18)
    ax.set_title("Figure 5 — Insights Contract Value (CV): GTS vs. GBS Growth Trajectory", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_05_contract_value_gts_gbs.png", "Gartner FY23-FY25 10-K, Q3 2026 Earnings Release ($5.3B CV); Base Case [ASSUMPTION].")
    chart_log.append(("chart_05_contract_value_gts_gbs.png", "Company 101 / KPIs", "Revenue Model tab CV schedule (FY2022A-FY2030E)"))

    # 6. chart_06: GTS vs GBS Wallet Retention & Client Retention
    ret_cols = [3, 4, 5, 6, 7]
    ret_lbls = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A"]
    gts_wr = [v * 100 for v in row_vals(ws_rev, 40, ret_cols)]
    gbs_wr = [v * 100 for v in row_vals(ws_rev, 41, ret_cols)]
    gts_cr = [v * 100 for v in row_vals(ws_rev, 42, ret_cols)]
    gbs_cr = [v * 100 for v in row_vals(ws_rev, 43, ret_cols)]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xr = np.arange(len(ret_lbls))
    ax.plot(xr, gbs_wr, marker="s", linewidth=2.2, color=NAVY, label="GBS Wallet Retention (NVR)")
    ax.plot(xr, gts_wr, marker="o", linewidth=2.2, color=BLUE, label="GTS Wallet Retention (NVR)")
    ax.plot(xr, gbs_cr, marker="^", linewidth=1.8, linestyle="--", color=GREEN, label="GBS Client Retention")
    ax.plot(xr, gts_cr, marker="d", linewidth=1.8, linestyle="--", color=ORANGE, label="GTS Client Retention")
    ax.axhline(100, color=GREY, linestyle=":", linewidth=1.0)
    for i in range(len(xr)):
        ax.text(xr[i], gbs_wr[i] + 1.0, f"{gbs_wr[i]:.0f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(xr[i], gts_wr[i] - 2.3, f"{gts_wr[i]:.0f}%", ha="center", fontsize=8, fontweight="bold", color=BLUE)
    ax.set_xticks(xr); ax.set_xticklabels(ret_lbls, fontsize=9.5)
    ax.set_ylabel("Retention Rate (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(78, 118)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 6 — GTS & GBS Wallet Retention and Client Retention Stabilization", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_06_retention_wallet_client.png", "Gartner FY2023–FY2025 Form 10-K & Q3 2026 Form 10-Q MD&A.")
    chart_log.append(("chart_06_retention_wallet_client.png", "Company 101 / KPIs", "FY23-FY25 10-K & Q3 2026 10-Q MD&A"))

    # 7. chart_07: Segment Gross Contribution Margins (FY2025A vs Q3 2026A)
    segs = ["Business & Tech\nInsights", "Conferences\n(Full Year / 9M)", "Consulting", "Digital Markets\n(Divested Feb 2026)"]
    m_fy25 = [3890.185/5072.570*100, 322.844/644.743*100, 186.430/552.499*100, 68.757/227.414*100]
    m_9m26 = [77.6, 50.3, 34.4, 0.0]  # Q3 2026 Insights 77.6%, 9M26 Conf 50.3% (205.6/408.5), 9M26 Cons 34.4% (133.3/387.4)
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    xs = np.arange(len(segs))
    b1 = ax.bar(xs - 0.18, m_fy25, 0.34, label="FY2025A Gross Contribution Margin", color=NAVY)
    b2 = ax.bar(xs + 0.18, m_9m26, 0.34, label="2026 YTD / Q3 Run-Rate", color=LT_BLUE)
    for b in b1:
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 1.2, f"{b.get_height():.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    for i, b in enumerate(b2):
        lbl = "Divested" if i == 3 else f"{b.get_height():.1f}%"
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 1.2, lbl, ha="center", fontsize=8.5, fontweight="bold", color=RED if i == 3 else BLUE)
    ax.set_xticks(xs); ax.set_xticklabels(segs, fontsize=9.5)
    ax.set_ylabel("Segment Gross Contribution Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 92)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 7 — Segment Gross Contribution Margins & Digital Markets Mix Upgrade", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    clean_ax(ax)
    save_fig(fig, "chart_07_segment_contribution_margins.png", "Gartner FY2025 10-K Note 16 & Q3 2026 10-Q MD&A / Earnings Release.")
    chart_log.append(("chart_07_segment_contribution_margins.png", "Company 101 / Segments", "FY2025 10-K Note 16 & Q3 2026 10-Q"))

    # 8. chart_08: Deferred Revenue Negative-NWC Float
    def_rev = row_vals(ws_bs, 23)
    fees_ar = row_vals(ws_bs, 7)
    nwc = [-v for v in row_vals(ws_bs, 48)]  # positive float = -NWC
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.bar(x - 0.18, def_rev, 0.34, label="Deferred Revenues (Prepaid Subscriptions)", color=NAVY)
    ax.bar(x + 0.18, fees_ar, 0.34, label="Fees Receivable, Net", color=PALE_BLUE)
    ax.plot(x, nwc, color=GREEN, marker="o", linewidth=2.2, label="Negative NWC Float (-NWC, Source of Funding)")
    ax.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    for xi, dr in zip(x, def_rev):
        ax.text(xi - 0.18, dr + 60, f"${dr/1000:.2f}B", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, fontsize=9)
    ax.set_ylabel("USD Millions ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(def_rev) * 1.18)
    ax.set_title("Figure 8 — Prepaid Subscription Float: Deferred Revenues vs. Fees Receivable", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_08_deferred_revenue_float.png", "Gartner FY23/FY25 10-K; IT_Financial_Model_2026-11-30.xlsx (Balance Sheet tab [ASSUMPTION]).")
    chart_log.append(("chart_08_deferred_revenue_float.png", "Financial Analysis", "Balance Sheet tab (Deferred Rev & NWC Float)"))

    # 9. chart_10: GAAP Gross Profit & Gross Margin %
    gp = row_vals(ws_is, 9)
    gm = [v * 100 for v in row_vals(ws_is, 10)]
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    ax1.bar(x, gp, 0.56, color=[NAVY if i <= last_act_idx else LT_BLUE for i in range(len(x))], alpha=0.88, label="GAAP Gross Profit ($M)")
    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=GREEN, marker="o", linewidth=2.2, label="GAAP Gross Margin (%)")
    for xi, mv in zip(x, gm):
        ax2.text(xi, mv + 0.35, f"{mv:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("GAAP Gross Profit ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax1.set_ylim(0, max(gp) * 1.22); ax2.set_ylim(64, 75)
    ax1.set_title("Figure 10 — GAAP Gross Profit & Margin Expansion Post-Digital Markets Sale", fontsize=12.5, fontweight="bold", pad=12)
    clean_ax(ax1); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_10_gross_margin_trajectory.png", "Gartner FY23/FY25 10-K; IT_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")
    chart_log.append(("chart_10_gross_margin_trajectory.png", "Financial Analysis", "Income Statement tab (Gross Profit & Margin)"))

    # 10. chart_11: GAAP EBITDA (SBC Expensed) vs Non-GAAP Adjusted EBITDA
    ebitda_g = row_vals(ws_is, 36)
    ebitda_ng = row_vals(ws_is, 40)
    ebm_g = [v * 100 for v in row_vals(ws_is, 37)]
    ebm_ng = [v * 100 for v in row_vals(ws_is, 41)]
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x - 0.18, ebitda_g, 0.34, color=NAVY, label="GAAP EBITDA (SBC Expensed, $M)")
    ax1.bar(x + 0.18, ebitda_ng, 0.34, color=PALE_BLUE, label="Non-GAAP Adj. EBITDA (Ex-SBC/One-Time, $M)")
    ax2 = ax1.twinx()
    ax2.plot(x, ebm_g, color=ORANGE, marker="o", linewidth=2.0, label="GAAP EBITDA Margin (%)")
    ax2.plot(x, ebm_ng, color=GREEN, marker="s", linestyle="--", linewidth=1.8, label="Adj. EBITDA Margin (%)")
    for xi, mg in zip(x, ebm_g):
        ax2.text(xi, mg - 1.5, f"{mg:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("EBITDA ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(ebitda_ng) * 1.25); ax2.set_ylim(14, 33)
    ax1.set_title("Figure 11 — GAAP EBITDA (SBC Expensed) vs. Non-GAAP Adjusted EBITDA", fontsize=12.5, fontweight="bold", pad=12)
    clean_ax(ax1); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    save_fig(fig, "chart_11_ebitda_gaap_vs_nongaap.png", "Gartner FY23/FY25 10-K; IT_Financial_Model_2026-11-30.xlsx (SBC strictly expensed in DCF [ASSUMPTION]).")
    chart_log.append(("chart_11_ebitda_gaap_vs_nongaap.png", "Financial Analysis", "Income Statement tab (GAAP vs Non-GAAP EBITDA)"))

    # 11. chart_12: Free Cash Flow & FCF Margin %
    fcf = row_vals(ws_cf, 33)
    fcf_m = [v * 100 for v in row_vals(ws_cf, 34)]
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    bars = ax1.bar(x, fcf, 0.56, color=[NAVY if i <= last_act_idx else GREEN for i in range(len(x))], alpha=0.88, label="Levered Free Cash Flow ($M)")
    for b, val in zip(bars, fcf):
        ax1.text(b.get_x() + b.get_width()/2, val + 25, f"${val:,.0f}", ha="center", fontsize=8, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", linewidth=2.2, label="FCF Margin (% of Revenue)")
    for xi, fm in zip(x, fcf_m):
        ax2.text(xi, fm + 0.6, f"{fm:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Free Cash Flow ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("FCF Margin (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, max(fcf) * 1.24); ax2.set_ylim(10, 28)
    ax1.set_title("Figure 12 — Levered Free Cash Flow (CFO - CapEx) & FCF Margin Trajectory", fontsize=12.5, fontweight="bold", pad=12)
    clean_ax(ax1); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_12_free_cash_flow_and_conversion.png", "Gartner FY23/FY25 10-K; IT_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab [ASSUMPTION]).")
    chart_log.append(("chart_12_free_cash_flow_and_conversion.png", "Financial Analysis", "Cash Flow Statement tab (FCF & Margin)"))

    # 12. chart_13: Share Buybacks & Diluted Share Count Shrinkage
    buybacks = [-v for v in row_vals(ws_cf, 24)]
    dil_sh = row_vals(ws_is, 30)
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    bars = ax1.bar(x, buybacks, 0.55, color=[BLUE if i <= last_act_idx else LT_BLUE for i in range(len(x))], alpha=0.88, label="Annual Share Repurchases ($M)")
    for b, val in zip(bars, buybacks):
        ax1.text(b.get_x() + b.get_width()/2, val + 35, f"${val:,.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, dil_sh, color=RED, marker="s", linewidth=2.3, label="Weighted-Avg Diluted Shares (M)")
    for xi, sh in zip(x, dil_sh):
        ax2.text(xi, sh + 1.5, f"{sh:.1f}M", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("Share Repurchases ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("Diluted Shares (Millions)", fontsize=10.5, fontweight="bold", color=RED)
    ax1.set_ylim(0, max(buybacks) * 1.24); ax2.set_ylim(40, 92)
    ax1.set_title("Figure 13 — Aggressive Share Shrinkage: Buybacks ($M) & Diluted Share Count", fontsize=12.5, fontweight="bold", pad=12)
    clean_ax(ax1); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    save_fig(fig, "chart_13_share_buybacks_and_count.png", "Gartner FY23/FY25 10-K, Q3 2026 10-Q; IT_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")
    chart_log.append(("chart_13_share_buybacks_and_count.png", "Financial Analysis", "Cash Flow & Income Statement tabs (Buybacks & Shares)"))

    # 13. chart_14: Bear / Base / Bull Scenario Revenue & GAAP EBITDA Trajectories (FY25A-FY30E)
    # Compute exact Bear/Base/Bull trajectories directly from Scenarios tab drivers!
    ws_sc = wb["Scenarios"]
    sc_yrs = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    sc_revs, sc_ebitdas = {}, {}
    for sname, srow in [("Bear", 8), ("Base", 23), ("Bull", 38)]:
        ins, conf, cons = 5072.570, 644.743, 552.499
        r_list = [6497.226]
        e_list = [1226.020]
        for j in range(5):
            ins *= (1 + float(ws_sc.cell(srow, 3 + j).value))
            conf *= (1 + float(ws_sc.cell(srow + 1, 3 + j).value))
            cons *= (1 + float(ws_sc.cell(srow + 2, 3 + j).value))
            oth = 19.392 if j == 0 else 0.0
            tot_r = ins + conf + cons + oth
            cos_p = float(ws_sc.cell(srow + 3, 3 + j).value)
            sga_p = float(ws_sc.cell(srow + 4, 3 + j).value)
            ebitda_v = tot_r * (1.0 - cos_p - sga_p) + (6.785 if j == 0 else 0.0)
            r_list.append(tot_r); e_list.append(ebitda_v)
        sc_revs[sname] = r_list; sc_ebitdas[sname] = e_list

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.5))
    xs6 = np.arange(6)
    for ax, dat, title, ylab in [
        (ax1, sc_revs, "Revenue by Scenario ($M)", "Revenue ($M)"),
        (ax2, sc_ebitdas, "GAAP EBITDA by Scenario ($M, SBC Expensed)", "GAAP EBITDA ($M)"),
    ]:
        ax.plot(xs6, dat["Bull"], color=GREEN, marker="^", linewidth=2.2, label="Bull Case (Case 3)")
        ax.plot(xs6, dat["Base"], color=NAVY, marker="o", linewidth=2.4, label="Base Case (Case 2)")
        ax.plot(xs6, dat["Bear"], color=RED, marker="v", linewidth=2.2, linestyle="--", label="Bear Case (Case 1)")
        ax.fill_between(xs6, dat["Bear"], dat["Bull"], color=PALE_BLUE, alpha=0.22)
        for nm, col in [("Bull", GREEN), ("Base", NAVY), ("Bear", RED)]:
            ax.text(5.08, dat[nm][-1], f"${dat[nm][-1]:,.0f}", va="center", fontsize=8.5, fontweight="bold", color=col)
        ax.set_xticks(xs6); ax.set_xticklabels(sc_yrs, rotation=25, ha="right", fontsize=8.5)
        ax.set_xlim(-0.2, 5.8)
        ax.set_ylabel(ylab, fontsize=9.5, fontweight="bold")
        ax.set_title(title, fontsize=11, fontweight="bold")
        clean_ax(ax)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    fig.suptitle("Figure 14 — Bear / Base / Bull Financial Scenario Trajectories (FY2025A–FY2030E)", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_revenue_ebitda.png", "IT_Financial_Model_2026-11-30.xlsx (Scenarios tab — Case 1/2/3 [ASSUMPTION]).")
    chart_log.append(("chart_14_scenario_revenue_ebitda.png", "Scenario Analysis", "Scenarios tab (Bear/Base/Bull FY2025A-FY2030E)"))

    # 14. chart_15: Market Opportunity (TAM / SAM / Gartner CV)
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    cats = ["Management Theoretical\nGlobal TAM ($200B)", "Realistic Institutional\nSAM ($50B)", "Gartner FY2030E\nBase Core Rev ($7.7B)", "Gartner Q3 2026A\nInsights CV ($5.3B)"]
    vals = [200.0, 50.0, 7.67, 5.30]
    cols = [PALE_BLUE, LT_BLUE, BLUE, NAVY]
    y_pos = np.arange(len(cats))
    bars = ax.barh(y_pos, vals, color=cols, height=0.55)
    for b, v in zip(bars, vals):
        lbl = f"${v:,.1f}B ({v/50*100:.1f}% of SAM)" if v < 20 else f"${v:,.0f}B"
        ax.text(v + 3, b.get_y() + b.get_height()/2, lbl, va="center", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax.set_yticks(y_pos); ax.set_yticklabels(cats, fontsize=9.5)
    ax.invert_yaxis()
    ax.set_xlim(0, 245)
    ax.set_xlabel("Market Size ($ Billions)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 15 — Enterprise Insights Addressable Market vs. Current Penetration", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--"); ax.grid(axis="y", visible=False)
    save_fig(fig, "chart_15_tam_sam_penetration.png", "Gartner FY2025 10-K & Investor Presentations (TAM); Analyst SAM Estimates [ASSUMPTION].")
    chart_log.append(("chart_15_tam_sam_penetration.png", "Market Opportunity", "FY2025 10-K TAM & Analyst SAM estimates"))

    # 15. chart_16: Competitive Positioning Matrix (Gross Margin vs EBITDA Margin; Bubble = EV)
    comp_rows = []
    for r in [5] + list(range(7, 17)):
        tk = ws_comp.cell(r, 2).value
        ev = float(ws_comp.cell(r, 6).value)
        gm_v = float(ws_comp.cell(r, 9).value) * 100
        ebm_v = float(ws_comp.cell(r, 11).value) * 100
        rg_v = float(ws_comp.cell(r, 8).value) * 100
        eveb = float(ws_comp.cell(r, 13).value)
        fpe = float(ws_comp.cell(r, 14).value)
        comp_rows.append({"tk": tk, "ev": ev, "gm": gm_v, "ebm": ebm_v, "rg": rg_v, "eveb": eveb, "fpe": fpe})
    cdf = pd.DataFrame(comp_rows)

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    for _, row in cdf.iterrows():
        is_it = row["tk"] == "IT"
        sz = max(90, min(900, row["ev"] / 200.0))
        ax.scatter(row["gm"], row["ebm"], s=sz, color=RED if is_it else BLUE, alpha=0.88 if is_it else 0.65, edgecolors="black" if is_it else NAVY, linewidth=1.5 if is_it else 0.8, zorder=5 if is_it else 3)
        dx, dy = (6, 6) if row["tk"] not in ("VRSK", "SPGI") else (-26, -12)
        ax.annotate(row["tk"], (row["gm"], row["ebm"]), xytext=(dx, dy), textcoords="offset points", fontsize=9 if is_it else 8.5, fontweight="bold" if is_it else "normal", color=RED if is_it else DARK_GREY)
    ax.axvline(cdf[cdf["tk"] != "IT"]["gm"].median(), color=GREY, linestyle=":", linewidth=1.0, label="Peer Median Gross Margin (60.0%)")
    ax.axhline(cdf[cdf["tk"] != "IT"]["ebm"].median(), color=GREY, linestyle="--", linewidth=1.0, label="Peer Median EBITDA Margin (32.9%)")
    ax.set_xlabel("LTM Gross Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(15, 92); ax.set_ylim(-2, 66)
    ax.set_title("Figure 16 — Competitive Margin Positioning (Bubble Size = Enterprise Value)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    clean_ax(ax); ax.grid(True, alpha=0.3, linestyle="--")
    save_fig(fig, "chart_16_competitive_positioning_matrix.png", "Yahoo Finance (2026-11-27 close); IT_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")
    chart_log.append(("chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Comparable Companies tab (IT + 10 Peers)"))

    # 16. chart_25: Balance Sheet De-Leveraging (Cash, Gross Debt, Net Debt & Leverage)
    cash_v = row_vals(ws_bs, 6)
    gdebt_v = row_vals(ws_bs, 44)
    ndebt_v = row_vals(ws_bs, 45)
    lev_v = row_vals(ws_bs, 47)
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x - 0.18, gdebt_v, 0.34, label="Total Gross Debt ($M)", color=NAVY)
    ax1.bar(x + 0.18, cash_v, 0.34, label="Cash & Equivalents ($M)", color=GREEN, alpha=0.82)
    ax1.plot(x, ndebt_v, color=RED, marker="o", linewidth=2.0, label="Net Debt / (Net Cash) ($M)")
    ax1.axhline(0, color=DARK_GREY, linewidth=0.8)
    ax2 = ax1.twinx()
    ax2.plot(x, lev_v, color=ORANGE, marker="s", linestyle="--", linewidth=1.8, label="Net Debt / GAAP EBITDA (x)")
    ax1.axvline(last_act_idx + 0.5, color=DARK_GREY, linestyle="--", linewidth=1.1)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, fontsize=9)
    ax1.set_ylabel("USD Millions ($M)", fontsize=10.5, fontweight="bold")
    ax2.set_ylabel("Net Debt / GAAP EBITDA (x)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_ylim(-1000, 4200); ax2.set_ylim(-0.6, 2.2)
    ax1.set_title("Figure 25 — Balance Sheet Liquidity, Gross Debt & Net Leverage Trajectory", fontsize=12.5, fontweight="bold", pad=12)
    clean_ax(ax1); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    save_fig(fig, "chart_25_net_debt_and_leverage.png", "Gartner FY23/FY25 10-K, Q3 2026 10-Q; IT_Financial_Model_2026-11-30.xlsx (Balance Sheet tab [ASSUMPTION]).")
    chart_log.append(("chart_25_net_debt_and_leverage.png", "Financial Analysis", "Balance Sheet tab (Cash, Debt, Net Leverage)"))

    # 17. chart_26: Fixed-Rate Investment-Grade Debt Maturity Ladder (2026–2035)
    yrs_m = ["2026", "2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034", "2035"]
    mat_vals = [0, 0, 800, 600, 800, 350, 0, 0, 0, 450]
    mat_lbls = ["", "", "4.50%\n$800M", "3.625%\n$600M", "3.75%\n$800M", "4.950%\n$350M", "", "", "", "5.600%\n$450M"]
    fig, ax = plt.subplots(figsize=(9, 4.4))
    xm = np.arange(len(yrs_m))
    bars = ax.bar(xm, mat_vals, 0.58, color=NAVY, label="Senior Unsecured Notes Principal ($3,000M Total; 4.34% WA Coupon)")
    for b, val, lbl in zip(bars, mat_vals, mat_lbls):
        if val > 0:
            ax.text(b.get_x() + b.get_width()/2, val + 20, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(0.5, 760, "Zero Debt Maturities Until July 2028\n• Cash: $1,633.1M | Undrawn Revolver: $1,000M (due Mar 2029)\n• Ratings: Moody's Baa3 | S&P BBB- | Fitch BBB", fontsize=8.5, bbox=dict(boxstyle="round,pad=0.4", facecolor="#EAF1FB", edgecolor=NAVY))
    ax.set_xticks(xm); ax.set_xticklabels(yrs_m, fontsize=9.5)
    ax.set_ylabel("Principal Maturing ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 1020)
    ax.set_title("Figure 26 — Fixed-Rate Senior Notes Maturity Schedule (As of September 30, 2026)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=8.5)
    clean_ax(ax)
    save_fig(fig, "chart_26_debt_maturity_schedule.png", "Gartner Q3 2026 Form 10-Q Note 8 (filed 2026-11-03) & Q3 2026 Earnings Slides.")
    chart_log.append(("chart_26_debt_maturity_schedule.png", "Financial Analysis", "Q3 2026 Form 10-Q Note 8 Debt Schedule"))

    # 18. chart_27: Institutional & Insider Beneficial Ownership (2026 DEF 14A)
    holders = ["The Vanguard Group", "BlackRock, Inc.", "Baron Capital Group", "Capital International", "Insiders & Directors\n(24 persons; CEO 1.8%)", "Other Institutional &\nPublic Float"]
    pcts = [14.2, 10.8, 6.4, 6.1, 2.6, 59.9]
    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    yh = np.arange(len(holders))
    bars = ax.barh(yh, pcts, color=[NAVY, BLUE, LT_BLUE, PALE_BLUE, ORANGE, "#BFBFBF"], height=0.58)
    for b, p in zip(bars, pcts):
        ax.text(p + 0.8, b.get_y() + b.get_height()/2, f"{p:.1f}%", va="center", fontsize=9, fontweight="bold")
    ax.set_yticks(yh); ax.set_yticklabels(holders, fontsize=9)
    ax.invert_yaxis(); ax.set_xlim(0, 70)
    ax.set_xlabel("Beneficial Ownership (% of Common Shares)", fontsize=10, fontweight="bold")
    ax.set_title("Figure 27 — Major Institutional & Insider Beneficial Ownership Structure", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--"); ax.grid(axis="y", visible=False)
    save_fig(fig, "chart_27_ownership_structure.png", "Gartner 2026 Definitive Proxy Statement (DEF 14A, filed 2026-04-15, p. 58).")
    chart_log.append(("chart_27_ownership_structure.png", "Company 101 / Governance", "2026 DEF 14A Beneficial Ownership Table"))

    # 19. chart_28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g; float-safe fmt=".2f")
    waccs = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(62, 67)]
    tgs = [float(ws_dcf.cell(61, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(62, 67)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in waccs], columns=[f"{g:.2f}%" for g in tgs])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=186.56, cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 — DCF Sensitivity Matrix: WACC vs. Terminal Growth ($/share)", fontsize=12.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "IT_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid; Base Box = USD 297.74 vs. USD 186.56 Current).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation (Core)", "DCF tab live 5x5 SUMPRODUCT sensitivity grid"))

    # 20. chart_29: DCF Enterprise Value to Equity Value Bridge Waterfall
    pv_ufcf = float(ws_dcf["C42"].value)
    pv_tv = float(ws_dcf["C47"].value)
    ev_v = float(ws_dcf["C48"].value)
    debt_v = float(ws_dcf["C50"].value)  # negative
    cash_b = float(ws_dcf["C52"].value)  # positive
    eq_v = float(ws_dcf["C53"].value)
    fig, ax = plt.subplots(figsize=(9, 4.8))
    labels_wf = ["PV of Explicit\nUFCF (5Y)", "PV of Terminal\nValue (g=2.25%)", "Implied\nEnterprise Value", "Less: Total\nGross Debt", "Plus: Cash &\nEquivalents", "Implied\nEquity Value"]
    bottoms = [0, pv_ufcf, 0, ev_v + debt_v, ev_v + debt_v, 0]
    heights = [pv_ufcf, pv_tv, ev_v, -debt_v, cash_b, eq_v]
    wf_cols = [BLUE, LT_BLUE, NAVY, RED, GREEN, NAVY]
    xw = np.arange(len(labels_wf))
    ax.bar(xw, heights, bottom=bottoms, width=0.55, color=wf_cols, alpha=0.9)
    val_lbls = [f"+${pv_ufcf:,.0f}", f"+${pv_tv:,.0f}\n(75.0% EV)", f"${ev_v:,.0f}", f"-${-debt_v:,.0f}", f"+${cash_b:,.0f}", f"${eq_v:,.0f}\n($297.74/sh)"]
    for xi, bot, h, vl in zip(xw, bottoms, heights, val_lbls):
        ax.text(xi, bot + h + 350, vl, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(xw); ax.set_xticklabels(labels_wf, fontsize=8.8)
    ax.set_ylabel("USD Millions ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, ev_v * 1.22)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 29 — Base Case DCF Enterprise-to-Equity Value Bridge (Perpetuity Growth)", fontsize=12.5, fontweight="bold", pad=12)
    clean_ax(ax)
    save_fig(fig, "chart_29_dcf_value_bridge.png", "IT_Financial_Model_2026-11-30.xlsx (DCF tab; Q3 2026 BS Bridge; 63.881M TSM Diluted Shares).")
    chart_log.append(("chart_29_dcf_value_bridge.png", "Valuation", "DCF tab Enterprise-to-Equity Value Bridge"))

    # 21. chart_30: Comps Growth vs EV/EBITDA Scatter
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    peers_only = cdf[cdf["tk"] != "IT"]
    # Linear trendline across peers
    z = np.polyfit(peers_only["rg"], peers_only["eveb"], 1)
    p_fn = np.poly1d(z)
    xs_line = np.linspace(peers_only["rg"].min() - 1, peers_only["rg"].max() + 1, 50)
    ax.plot(xs_line, p_fn(xs_line), color=GREY, linestyle="--", linewidth=1.2, label="Peer Regression Trendline")
    for _, row in cdf.iterrows():
        is_it = row["tk"] == "IT"
        ax.scatter(row["rg"], row["eveb"], s=140 if is_it else 80, color=RED if is_it else NAVY, zorder=5 if is_it else 3)
        dx, dy = (6, -12) if is_it else (5, 5)
        ax.annotate(f"{row['tk']} ({row['eveb']:.1f}x)", (row["rg"], row["eveb"]), xytext=(dx, dy), textcoords="offset points", fontsize=8.5, fontweight="bold" if is_it else "normal", color=RED if is_it else DARK_GREY)
    ax.set_xlabel("LTM Revenue Growth (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(-11, 16); ax.set_ylim(6, 29)
    ax.set_title("Figure 30 — Peer Valuation: LTM Revenue Growth vs. EV / LTM EBITDA", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    clean_ax(ax); ax.grid(True, alpha=0.3, linestyle="--")
    save_fig(fig, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance (2026-11-27 close); IT_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")
    chart_log.append(("chart_30_comps_growth_vs_multiple.png", "Valuation", "Comparable Companies tab (Growth vs EV/EBITDA)"))

    # 22. chart_31: Peer Multiples Comparison Bar (EV/EBITDA & Fwd P/E)
    cdf_sorted = cdf.sort_values("eveb", ascending=True)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.8))
    y_c = np.arange(len(cdf_sorted))
    med_eb = float(ws_comp["M20"].value)
    med_pe = float(ws_comp["N20"].value)
    c_cols = [RED if t == "IT" else NAVY for t in cdf_sorted["tk"]]
    ax1.barh(y_c, cdf_sorted["eveb"], color=c_cols, height=0.62)
    ax1.axvline(med_eb, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Peer Median: {med_eb:.1f}x")
    for i, v in enumerate(cdf_sorted["eveb"]):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_yticks(y_c); ax1.set_yticklabels(cdf_sorted["tk"], fontsize=9, fontweight="bold")
    ax1.set_xlim(0, 30); ax1.set_xlabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax1.set_title("EV / LTM EBITDA", fontsize=11, fontweight="bold"); ax1.legend(loc="lower right", fontsize=8)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False); ax1.grid(axis="x", alpha=0.3)

    cdf_pe = cdf.sort_values("fpe", ascending=True)
    c_cols2 = [RED if t == "IT" else BLUE for t in cdf_pe["tk"]]
    ax2.barh(y_c, cdf_pe["fpe"], color=c_cols2, height=0.62)
    ax2.axvline(med_pe, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Peer Median: {med_pe:.1f}x")
    for i, v in enumerate(cdf_pe["fpe"]):
        ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
    ax2.set_yticks(y_c); ax2.set_yticklabels(cdf_pe["tk"], fontsize=9, fontweight="bold")
    ax2.set_xlim(0, 33); ax2.set_xlabel("Forward P/E (x)", fontsize=9.5, fontweight="bold")
    ax2.set_title("Consensus Forward P/E", fontsize=11, fontweight="bold"); ax2.legend(loc="lower right", fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False); ax2.grid(axis="x", alpha=0.3)
    fig.suptitle("Figure 31 — Comparable Company Valuation Multiples (Gartner Highlighted in Red)", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (2026-11-27 close); IT_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation", "Comparable Companies tab (EV/EBITDA & Fwd P/E)"))

    # 23. chart_32 (CORE PRIORITY): Valuation Football Field
    methods = [
        "DCF — Perpetuity Growth\n(50% Wt | g=1.75–2.75%)",
        "DCF — Exit Multiple\n(25% Wt | 9.5x–11.5x)",
        "Trading Comparables\n(25% Wt | 9.5x–12.5x FY27E)",
        "Bear / Base / Bull\nBlended Scenarios",
        "52-Week Trading Range\n(0% Wt | Cross-Check)",
    ]
    lows = [float(ws_val["B6"].value), float(ws_val["B7"].value), float(ws_val["B8"].value), float(ws_val["G24"].value), float(ws_val["B9"].value)]
    highs = [float(ws_val["D6"].value), float(ws_val["D7"].value), float(ws_val["D8"].value), float(ws_val["G26"].value), float(ws_val["D9"].value)]
    bases = [float(ws_val["C6"].value), float(ws_val["C7"].value), float(ws_val["C8"].value), float(ws_val["G25"].value), float(ws_val["C9"].value)]
    cur_px = float(ws_dcf["C7"].value)
    tgt_px = float(ws_val["C11"].value)

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    yf_pos = np.arange(len(methods))
    ff_cols = [NAVY, BLUE, LT_BLUE, GREEN, "#A5A5A5"]
    for i, (m, lo, hi, ba) in enumerate(zip(methods, lows, highs, bases)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=ff_cols[i], alpha=0.84)
        ax.plot(ba, i, marker="D", color="white", markeredgecolor="black", markersize=7, zorder=6)
        ax.text(lo - 6, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 6, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color=DARK_GREY)
    ax.axvline(cur_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
    ax.axvline(tgt_px, color="black", linestyle="-", linewidth=2.2, label=f"12M Target Price: ${tgt_px:.2f} (+48.5%, BUY)")
    ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=9.2)
    ax.invert_yaxis()
    ax.set_xlim(75, 455)
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 32 — Gartner (IT) Multi-Methodology Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--"); ax.grid(axis="y", visible=False)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    save_fig(fig, "chart_32_valuation_football_field.png", "IT_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Yahoo Finance 52W Range.")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation (Core)", "Valuation Summary tab (Football Field)"))

    # Write chart_index.txt
    lines = [
        "GARTNER, INC. (NYSE: IT) — CHART INDEX (TASK 4)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        f"Total Generated Charts: {len(chart_log)}",
        "=" * 80,
        "",
    ]
    for idx, (fname, sec, src) in enumerate(chart_log, 1):
        kb = (OUT_DIR / fname).stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fname} ({kb:.1f} KB) | Section: {sec} | Source: {src}")
    lines += [
        "",
        "=" * 80,
        "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- chart_19 / chart_20 (Customer Cohort Curves / Granular CAC Payback): Omitted because Gartner does not disclose vintage cohort dollar-retention curves or standalone new-logo CAC in SEC Form 10-K/10-Q filings (aggregate GTS/GBS Client & Wallet Retention are charted in chart_06).",
        "- chart_23 (R&D Intensity): Omitted because Gartner reports product/research content development inside consolidated Cost of Services & Product Development rather than a separate GAAP R&D line.",
        "- chart_34 (10-Year Historical Multiple Band): Omitted because multi-year historical consensus NTM forward EBITDA estimates are not available via free public SEC/yfinance feeds without institutional MCP connectors.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"SUCCESS: Generated {len(chart_log)} 300-DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
