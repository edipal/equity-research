#!/usr/bin/env python3
"""
Generate 24 Institutional 300-DPI PNG Charts & chart_index.txt for NICE Ltd. (NASDAQ: NICE)
Reads reconciled cached values directly from NICE_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified yfinance price history.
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
import openpyxl
import yfinance as yf
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[5]
MODEL_PATH = REPO_ROOT / "research/companies/NICE/models/NICE_Financial_Model_2026-11-30.xlsx"
PRICE_CSV = REPO_ROOT / "research/companies/NICE/data/nice_price_history.csv"
OUT_DIR = REPO_ROOT / "research/companies/NICE/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
GREEN = "#2E7D32"
ORANGE = "#D96B27"
RED = "#C00000"
GRAY = "#7F7F7F"
DARK = "#262626"

SRC_MODEL = "Source: NICE Ltd. SEC Form 20-F (FY2021-FY2025), Q3 2026 Form 6-K, internal draft model [ASSUMPTION for E periods]."


def finish_chart(fig, out_name: str, source: str):
    fig.text(0.02, 0.01, source, fontsize=8, style="italic", color="#595959")
    out_path = OUT_DIR / out_name
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


def style_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.3, linestyle="--")


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Annual periods excluding LTM col (cols 2..6 = FY21A..FY25A, cols 8..12 = FY26E..FY30E)
    ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_lbls = [ws_is.cell(4, c).value for c in ann_cols]
    all_cols = list(range(2, 13))
    all_lbls = [ws_is.cell(4, c).value for c in all_cols]

    def vals(ws, r, cols=ann_cols):
        return [float(ws.cell(r, c).value) for c in cols]

    chart_log = []

    # ------------------------------------------------------------------
    # CHART 01: 24M Stock Price Performance vs S&P 500
    # ------------------------------------------------------------------
    nice_df = pd.read_csv(PRICE_CSV, index_col=0, parse_dates=True)
    nice_df.index = pd.to_datetime(nice_df.index, utc=True).tz_convert(None)
    nice_2y = nice_df[nice_df.index >= "2024-11-29"]["Close"].dropna()
    spx = yf.Ticker("^GSPC").history(period="2y")["Close"].dropna()
    spx.index = pd.to_datetime(spx.index, utc=True).tz_convert(None)
    joined = pd.concat([nice_2y.rename("NICE"), spx.rename("SPX")], axis=1).dropna()
    spx_rebased = joined["SPX"] / joined["SPX"].iloc[0] * joined["NICE"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(joined.index, joined["NICE"], color=NAVY, lw=2.2, label="NICE Ltd. (NASDAQ: NICE)")
    ax.plot(joined.index, spx_rebased, color=GRAY, lw=1.4, ls="--", label="S&P 500 (Rebased to NICE Start)")
    ax.axhline(146.0, color=GREEN, lw=1.4, ls=":", label="12M Target Price: $146.00 (+62.9%)")
    ax.scatter([joined.index[-1]], [joined["NICE"].iloc[-1]], color=RED, s=55, zorder=5)
    ax.annotate(f"Spot: ${joined['NICE'].iloc[-1]:.2f}\n(Nov 30, 2026)",
                xy=(joined.index[-1], joined["NICE"].iloc[-1]),
                xytext=(-95, 22), textcoords="offset points", fontsize=9, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))
    ax.set_ylabel("Price per ADS ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 — NICE Ltd. 24-Month Stock Price Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    style_ax(ax)
    finish_chart(fig, "chart_01_stock_price_performance.png", "Source: Yahoo Finance (yfinance) daily closing prices through November 30, 2026; internal draft target.")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "yfinance daily close through 2026-11-30"))

    # ------------------------------------------------------------------
    # CHART 02: Consolidated Revenue & YoY Growth (FY2021A-FY2030E)
    # ------------------------------------------------------------------
    revs = vals(ws_is, 5)
    rev_gr = [None] + [(revs[i] / revs[i-1] - 1) * 100 for i in range(1, len(revs))]
    x = np.arange(len(ann_lbls))
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bars = ax1.bar(x, revs, width=0.58, color=[NAVY]*5 + [LTBLUE]*5, alpha=0.92, label="Total Revenue ($M)")
    ax1.axvline(4.5, color=GRAY, ls="--", lw=1.1)
    ax1.text(4.65, max(revs)*0.96, "Projected (E) →", fontsize=9, color=GRAY, fontweight="bold")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 55, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
    ax1.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs)*1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=28, ha="right")
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_gr[1:], color=ORANGE, marker="o", lw=2.0, markersize=5.5, label="YoY Growth (%)")
    for xi, g in zip(x[1:], rev_gr[1:]):
        ax2.text(xi, g + 0.8, f"{g:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 22)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 2 — Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_02_revenue_growth_trajectory.png", SRC_MODEL)
    chart_log.append(("chart_02_revenue_growth_trajectory.png", "Financial Performance", "Income Statement tab"))

    # ------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Delivery Model (Stacked Area)
    # ------------------------------------------------------------------
    cloud = vals(ws_rev, 6)
    serv = vals(ws_rev, 8)
    prod = vals(ws_rev, 10)
    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.stackplot(x, cloud, serv, prod, labels=["Cloud SaaS (CXone, Cognigy, Actimize Cloud)", "Services (Maintenance & Professional Services)", "Product (Licenses & Appliances)"],
                 colors=[NAVY, LTBLUE, "#A5A5A5"], alpha=0.90)
    ax.axvline(4.5, color="#444444", ls="--", lw=1.2)
    ax.text(4.62, max(revs)*0.94, "Projected →", fontsize=9, fontweight="bold", color="#444444")
    ax.annotate(f"Cloud Mix:\n{cloud[0]/revs[0]*100:.0f}% (FY21A)", xy=(0, cloud[0]*0.5), xytext=(0.3, 600),
                fontsize=8.8, fontweight="bold", color="white")
    ax.annotate(f"Cloud Mix:\n{cloud[-1]/revs[-1]*100:.1f}% (FY30E)", xy=(9, cloud[-1]*0.5), xytext=(6.7, 1550),
                fontsize=9.5, fontweight="bold", color="white")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right")
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 3 — Revenue by Delivery Model: Cloud Mix Transition (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.8)
    style_ax(ax)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", SRC_MODEL)
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (CORE)", "Revenue Model tab Section A"))

    # ------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # ------------------------------------------------------------------
    amer = vals(ws_rev, 36)
    emea = vals(ws_rev, 38)
    apac = vals(ws_rev, 40)
    fig, ax = plt.subplots(figsize=(9, 5.0))
    w = 0.60
    ax.bar(x, amer, w, label="Americas (principally U.S.)", color=NAVY)
    ax.bar(x, emea, w, bottom=amer, label="EMEA (incl. Israel)", color=BLUE)
    ax.bar(x, apac, w, bottom=np.array(amer)+np.array(emea), label="Asia-Pacific (APAC)", color=ORANGE)
    ax.axvline(4.5, color=GRAY, ls="--", lw=1.1)
    for i in range(len(x)):
        intl_pct = (emea[i] + apac[i]) / revs[i] * 100
        ax.text(x[i], revs[i] + 60, f"Intl:\n{intl_pct:.1f}%", ha="center", va="bottom", fontsize=7.5, color=DARK, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(ann_lbls, rotation=28, ha="right")
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(revs)*1.20)
    ax.set_title("Figure 4 — Revenue by Geography & International Expansion (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    style_ax(ax)
    finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", SRC_MODEL)
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (CORE)", "Revenue Model tab Section C"))

    # ------------------------------------------------------------------
    # CHART 05: Reportable Segment Revenue & Operating Margins
    # ------------------------------------------------------------------
    cx_r = vals(ws_rev, 17)
    fcc_r = vals(ws_rev, 20)
    cx_m = [v*100 for v in vals(ws_rev, 28)]
    fcc_m = [v*100 for v in vals(ws_rev, 30)]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.5))
    ax1.bar(x, cx_r, 0.58, label="Customer Engagement (CXone/Cognigy)", color=NAVY)
    ax1.bar(x, fcc_r, 0.58, bottom=cx_r, label="Financial Crime & Compliance (Actimize)", color=GREEN)
    ax1.axvline(4.5, color=GRAY, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ann_lbls, rotation=38, ha="right", fontsize=8)
    ax1.set_ylabel("Segment Revenue ($M)", fontweight="bold")
    ax1.set_title("Segment Revenue Mix ($M)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8)
    style_ax(ax1)

    ax2.plot(x, fcc_m, color=GREEN, marker="s", lw=2.2, label="Actimize (FCC) Seg. EBIT Margin")
    ax2.plot(x, cx_m, color=NAVY, marker="o", lw=2.2, label="Customer Engagement Seg. EBIT Margin")
    ax2.axvline(4.5, color=GRAY, ls="--", lw=1.0)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ann_lbls, rotation=38, ha="right", fontsize=8)
    ax2.set_ylabel("Segment Operating Margin (%)", fontweight="bold")
    ax2.set_ylim(15, 42)
    ax2.set_title("Segment Operating Margin (%)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=False, fontsize=8)
    style_ax(ax2)
    fig.suptitle("Figure 5 — Reportable Segment Performance: Customer Engagement vs. NiCE Actimize", fontsize=12.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_05_segment_revenue_and_margins.png", SRC_MODEL)
    chart_log.append(("chart_05_segment_revenue_and_margins.png", "Company & Segments", "Revenue Model tab Section B & Note 16"))

    # ------------------------------------------------------------------
    # CHART 06: Disclosed AI ARR Ramp & % of Cloud Revenue
    # ------------------------------------------------------------------
    ai_lbls = ["Q4 2025A", "Q2 2026A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    ai_vals = [328.0, 362.0, 392.0] + [float(ws_rev.cell(46, c).value) for c in range(8, 13)]
    ai_pct = [328/2238.4*100, 15.0, 16.0] + [float(ws_rev.cell(47, c).value)*100 for c in range(8, 13)]
    xa = np.arange(len(ai_lbls))
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    bars = ax1.bar(xa, ai_vals, width=0.56, color=[NAVY]*3 + [LTBLUE]*5, alpha=0.92, label="AI ARR ($M)")
    ax1.axvline(2.5, color=GRAY, ls="--", lw=1.1)
    for b, v in zip(bars, ai_vals):
        ax1.text(b.get_x() + b.get_width()/2, v + 22, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
    ax1.set_ylabel("AI Annual Recurring Revenue ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(ai_vals)*1.20)
    ax1.set_xticks(xa)
    ax1.set_xticklabels(ai_lbls, rotation=22, ha="right")
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(xa, ai_pct, color=GREEN, marker="D", lw=2.2, label="AI ARR % of Cloud Revenue")
    for xi, p in zip(xa, ai_pct):
        ax2.text(xi, p + 1.4, f"{p:.1f}%", ha="center", va="bottom", fontsize=8.3, color=GREEN, fontweight="bold")
    ax2.set_ylabel("AI ARR % of Cloud Revenue", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 48)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 6 — NiCE AI ARR Expansion & Cloud Penetration (Q4 2025A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_06_ai_arr_growth_trajectory.png", "Source: NICE Q4 2025, Q2 2026 & Q3 2026 Form 6-K filings (disclosed AI ARR); FY26E-FY30E [ASSUMPTION].")
    chart_log.append(("chart_06_ai_arr_growth_trajectory.png", "AI Monetization Thesis", "Q4 25-Q3 26 Form 6-Ks & Revenue Model Section D"))

    # ------------------------------------------------------------------
    # CHART 07: Strategic Milestones & M&A Timeline (1986-2026)
    # ------------------------------------------------------------------
    milestones = [
        (1986, "Founded in Israel\n(Neptune Intelligent\nComputer Eng.)", 1),
        (1996, "NASDAQ IPO\n(ADS Listing)", -1),
        (2007, "Acquired Actimize\n(~$280M)\nFinCrime Pillar", 1),
        (2016, "Acquired inContact\n(~$940M)\nLaunched CXone", -1),
        (2021, "MindTouch &\nContactEngine\nDigital CX & AI", 1),
        (2023, "Acquired LiveVox\n(~$350M+)\nOutbound & CRM", -1),
        (2025, "CEO Scott Russell;\nAcquired Cognigy\n($887M Cash); Debt-Free", 1),
        (2026, "AI ARR $392M (+46%);\nIDC Agentic Leader;\n5% Streamlining", -1),
    ]
    fig, ax = plt.subplots(figsize=(9.6, 4.3))
    xs = np.arange(len(milestones))
    ax.axhline(0, color=NAVY, lw=2.6, zorder=1)
    for i, (yr, desc, side) in enumerate(milestones):
        ax.scatter([i], [0], s=110, color=ORANGE if yr >= 2025 else NAVY, zorder=4)
        ax.plot([i, i], [0, side*0.55], color=GRAY, lw=1.2)
        ax.text(i, side*0.62, f"{yr}\n{desc}", ha="center", va="bottom" if side > 0 else "top",
                fontsize=8.2, fontweight="bold" if yr >= 2025 else "normal",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#EAF1FB" if yr >= 2025 else "#F5F7FA", edgecolor=BLUE if yr >= 2025 else "#CCCCCC"))
    ax.set_ylim(-1.45, 1.45)
    ax.set_xlim(-0.7, len(milestones)-0.3)
    ax.axis("off")
    ax.set_title("Figure 7 — Four-Decade Platform Transformation & Strategic M&A Timeline (1986–2026)", fontsize=12.5, fontweight="bold", pad=10)
    finish_chart(fig, "chart_07_company_history_timeline.png", "Source: NICE Ltd. FY2025 Form 20-F (Item 4.A & Note 1b) and Form 6-K filings (2025-2026).")
    chart_log.append(("chart_07_company_history_timeline.png", "Company History", "FY2025 Form 20-F Item 4.A"))

    # ------------------------------------------------------------------
    # CHART 08: Global Workforce Footprint (FY2023-FY2025 Form 20-F)
    # ------------------------------------------------------------------
    yrs_e = ["FY2023", "FY2024", "FY2025"]
    xe = np.arange(3)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
    rd_e = [2780, 3070, 3521]
    cs_e = [3012, 2994, 3207]
    sm_e = [1746, 1808, 1948]
    ga_e = [846, 854, 950]
    ax1.bar(xe, rd_e, 0.55, label="R&D (3,521)", color=NAVY)
    ax1.bar(xe, cs_e, 0.55, bottom=rd_e, label="Customer Support (3,207)", color=BLUE)
    ax1.bar(xe, sm_e, 0.55, bottom=np.array(rd_e)+np.array(cs_e), label="Sales & Marketing (1,948)", color=LTBLUE)
    ax1.bar(xe, ga_e, 0.55, bottom=np.array(rd_e)+np.array(cs_e)+np.array(sm_e), label="G&A (950)", color="#A5A5A5")
    for i, tot in enumerate([8384, 8726, 9626]):
        ax1.text(i, tot+180, f"{tot:,}", ha="center", fontweight="bold", fontsize=9)
    ax1.set_xticks(xe); ax1.set_xticklabels(yrs_e)
    ax1.set_ylabel("Full-Time Employees", fontweight="bold")
    ax1.set_ylim(0, 11200)
    ax1.set_title("Headcount by Function", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8)
    style_ax(ax1)

    am_e = [3674, 3723, 3860]
    ap_e = [3184, 3457, 3997]
    em_e = [1526, 1546, 1769]
    ax2.bar(xe, am_e, 0.55, label="Americas (3,860)", color=NAVY)
    ax2.bar(xe, ap_e, 0.55, bottom=am_e, label="APAC / India & Manila (3,997)", color=ORANGE)
    ax2.bar(xe, em_e, 0.55, bottom=np.array(am_e)+np.array(ap_e), label="EMEA incl. Israel (1,769)", color=GREEN)
    for i, tot in enumerate([8384, 8726, 9626]):
        ax2.text(i, tot+180, f"{tot:,}", ha="center", fontweight="bold", fontsize=9)
    ax2.set_xticks(xe); ax2.set_xticklabels(yrs_e)
    ax2.set_ylim(0, 11200)
    ax2.set_title("Headcount by Geography", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8)
    style_ax(ax2)
    fig.suptitle("Figure 8 — Global Employee Footprint Prior to Nov 2026 5% Streamlining (FY2023–FY2025)", fontsize=12.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_08_employee_footprint.png", "Source: NICE Ltd. FY2025 Form 20-F (Item 6.D, Employees Table, as of December 31, 2025).")
    chart_log.append(("chart_08_employee_footprint.png", "Company 101 / Operations", "FY2025 Form 20-F Item 6.D"))

    # ------------------------------------------------------------------
    # CHART 09: Gross Margin Evolution by Delivery Model
    # ------------------------------------------------------------------
    gm_tot = [v*100 for v in vals(ws_is, 12)]
    gm_cld = [(1 - ws_is.cell(7, c).value / ws_rev.cell(6, c).value)*100 for c in ann_cols]
    gm_srv = [(1 - ws_is.cell(8, c).value / ws_rev.cell(8, c).value)*100 for c in ann_cols]
    gm_prd = [(1 - ws_is.cell(9, c).value / ws_rev.cell(10, c).value)*100 for c in ann_cols]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, gm_prd, color=GRAY, ls=":", marker="^", lw=1.6, label="Product GAAP GM %")
    ax.plot(x, gm_tot, color=NAVY, marker="o", lw=2.4, label="Consolidated GAAP GM %")
    ax.plot(x, gm_cld, color=BLUE, marker="s", lw=2.0, label="Cloud GAAP GM % (incl. Acq. Intangibles Amort.)")
    ax.plot(x, gm_srv, color=ORANGE, marker="d", lw=1.8, label="Services GAAP GM %")
    ax.axvline(4.5, color=GRAY, ls="--", lw=1.1)
    for xi in [0, 4, 5, 9]:
        ax.text(xi, gm_tot[xi]+1.2, f"{gm_tot[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right")
    ax.set_ylabel("GAAP Gross Margin (%)", fontweight="bold")
    ax.set_ylim(50, 96)
    ax.set_title("Figure 9 — GAAP Gross Margin Trajectory by Revenue Type (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    finish_chart(fig, "chart_09_gross_margin_by_type.png", SRC_MODEL)
    chart_log.append(("chart_09_gross_margin_by_type.png", "Financial Analysis", "Income Statement & Revenue Model tabs"))

    # ------------------------------------------------------------------
    # CHART 10: Operating Expenses % of Revenue (R&D, S&M, G&A)
    # ------------------------------------------------------------------
    rd_p = [ws_is.cell(13, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    sm_p = [ws_is.cell(14, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    ga_p = [ws_is.cell(15, c).value / ws_is.cell(5, c).value * 100 for c in ann_cols]
    tot_op = [rd_p[i]+sm_p[i]+ga_p[i] for i in range(len(x))]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.bar(x, sm_p, 0.58, label="Sales & Marketing (% Rev)", color=NAVY)
    ax.bar(x, rd_p, 0.58, bottom=sm_p, label="R&D, net (% Rev)", color=BLUE)
    ax.bar(x, ga_p, 0.58, bottom=np.array(sm_p)+np.array(rd_p), label="G&A incl. Restructuring (% Rev)", color=LTBLUE)
    ax.axvline(4.5, color=GRAY, ls="--", lw=1.1)
    for i, t in enumerate(tot_op):
        ax.text(i, t + 0.8, f"{t:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=DARK)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right")
    ax.set_ylabel("GAAP Operating Expenses (% of Revenue)", fontweight="bold")
    ax.set_ylim(0, 62)
    ax.set_title("Figure 10 — GAAP Operating Expense Intensity & Post-2026 Streamlining Leverage", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=8.8)
    style_ax(ax)
    finish_chart(fig, "chart_10_opex_operating_leverage.png", SRC_MODEL)
    chart_log.append(("chart_10_opex_operating_leverage.png", "Financial Analysis", "Income Statement tab"))

    # ------------------------------------------------------------------
    # CHART 11: GAAP vs Non-GAAP Operating & EBITDA Margins
    # ------------------------------------------------------------------
    g_ebit = [v*100 for v in vals(ws_is, 19)]
    ng_ebit = [v*100 for v in vals(ws_is, 42)]
    g_ebitda = [v*100 for v in vals(ws_is, 38)]
    ng_ebitda = [v*100 for v in vals(ws_is, 44)]
    fig, ax = plt.subplots(figsize=(9, 4.9))
    ax.plot(x, ng_ebitda, color=LTBLUE, ls="--", marker="^", lw=1.8, label="Non-GAAP EBITDA Margin (Excl. SBC)")
    ax.plot(x, ng_ebit, color=BLUE, marker="s", lw=2.1, label="Non-GAAP Operating Margin (Excl. SBC & Acq. Amort.)")
    ax.plot(x, g_ebitda, color=GREEN, marker="d", lw=2.0, label="GAAP EBITDA Margin (SBC Strictly Expensed)")
    ax.plot(x, g_ebit, color=NAVY, marker="o", lw=2.5, label="GAAP Operating Margin (EBIT — Primary Basis)")
    ax.axvline(4.5, color=GRAY, ls="--", lw=1.1)
    for xi in [0, 4, 5, 9]:
        ax.text(xi, g_ebit[xi]-2.1, f"{g_ebit[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(xi, ng_ebit[xi]+1.0, f"{ng_ebit[xi]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=BLUE)
    ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=28, ha="right")
    ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
    ax.set_ylim(8, 40)
    ax.set_title("Figure 11 — Explicit Separation of GAAP vs. Non-GAAP Profitability Margins (FY2021A–FY2030E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax)
    finish_chart(fig, "chart_11_gaap_vs_nongaap_ebit_margin.png", SRC_MODEL)
    chart_log.append(("chart_11_gaap_vs_nongaap_ebit_margin.png", "Financial Analysis", "Income Statement GAAP & Non-GAAP Memo"))

    # ------------------------------------------------------------------
    # CHART 12: Company FCF vs Post-SBC FCF & Margin
    # ------------------------------------------------------------------
    fcf_co = vals(ws_cf, 34)
    fcf_sbc = vals(ws_cf, 36)
    fcf_sbc_m = [v*100 for v in vals(ws_cf, 37)]
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    w = 0.36
    ax1.bar(x - w/2, fcf_co, w, color=NAVY, label="Company FCF (CFO - PP&E - Cap Software)")
    ax1.bar(x + w/2, fcf_sbc, w, color=LTBLUE, label="Post-SBC Free Cash Flow (FCF - SBC)")
    ax1.axvline(4.5, color=GRAY, ls="--", lw=1.1)
    for i in [3, 4, 5, 6, 9]:
        ax1.text(x[i]+w/2, fcf_sbc[i]+18, f"${fcf_sbc[i]:.0f}", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=28, ha="right")
    ax1.set_ylabel("Free Cash Flow ($M)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(fcf_co)*1.22)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_sbc_m, color=GREEN, marker="o", lw=2.1, label="Post-SBC FCF Margin (%)")
    ax2.set_ylabel("Post-SBC FCF Margin (%)", fontweight="bold", color=GREEN)
    ax2.set_ylim(0, 30)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 12 — Free Cash Flow Generation: Company Definition vs. Post-SBC Reality", fontsize=12.2, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=False, fontsize=8.6)
    finish_chart(fig, "chart_12_fcf_and_sbc_reconciliation.png", SRC_MODEL)
    chart_log.append(("chart_12_fcf_and_sbc_reconciliation.png", "Cash Flow Quality", "Cash Flow Statement tab"))

    # ------------------------------------------------------------------
    # CHART 13: Cumulative Capital Allocation (FY2021-9M 2026)
    # ------------------------------------------------------------------
    cats = ["Cumulative\nCFO\n(FY21–9M26)", "PP&E & Cap\nSoftware\nCapEx", "Acquisitions\n(Cognigy,\nLiveVox, etc.)", "Convertible\nDebt\nRetirement", "Share\nBuybacks\n(FY21–9M26)"]
    c_vals = [461.8+479.7+561.4+832.6+716.5+399.6, -(67.2+81.9+84.2+99.8+93.7+88.7), -(142.8+29.7+415.2+64.8+856.1), -(177.3+20.1+2.6+210.0+460.0), -(73.2+144.9+288.4+369.2+488.9+383.4)]
    c_abs = [abs(v) for v in c_vals]
    c_cols = [GREEN, LTBLUE, ORANGE, RED, NAVY]
    fig, ax = plt.subplots(figsize=(9, 4.7))
    bars = ax.bar(np.arange(len(cats)), c_abs, width=0.56, color=c_cols, alpha=0.92)
    for b, v in zip(bars, c_abs):
        ax.text(b.get_x()+b.get_width()/2, v+70, f"${v:,.0f}M", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=DARK)
    ax.set_xticks(np.arange(len(cats))); ax.set_xticklabels(cats, fontsize=9)
    ax.set_ylabel("Cumulative USD Millions (FY2021–9M 2026)", fontweight="bold")
    ax.set_ylim(0, max(c_abs)*1.18)
    ax.set_title("Figure 13 — Disciplined Capital Deployment: $3.45B CFO Funded M&A, Deleveraging & $1.75B Buybacks", fontsize=11.8, fontweight="bold", pad=12)
    style_ax(ax)
    finish_chart(fig, "chart_13_capital_allocation_waterfall.png", "Source: NICE Ltd. FY2021-FY2025 Form 20-F Cash Flow Statements & Q3 2026 Form 6-K (9M 2026).")
    chart_log.append(("chart_13_capital_allocation_waterfall.png", "Capital Allocation", "FY21-FY25 20-Fs & Q3 2026 6-K"))

    # ------------------------------------------------------------------
    # CHART 14: Balance Sheet Net Cash vs Gross Financial Debt
    # ------------------------------------------------------------------
    bs_lbls = [ws_bs.cell(4, c).value for c in all_cols]
    cash_st = vals(ws_bs, 49, all_cols)
    g_debt = vals(ws_bs, 50, all_cols)
    net_c = vals(ws_bs, 51, all_cols)
    xb = np.arange(len(bs_lbls))
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.bar(xb - 0.18, cash_st, 0.36, color=NAVY, label="Cash & Short-Term Investments ($M)")
    ax.bar(xb + 0.18, g_debt, 0.36, color=RED, alpha=0.85, label="Gross Financial Debt ($M, Excl. Leases)")
    ax.plot(xb, net_c, color=GREEN, marker="o", lw=2.2, label="Net Cash ($M)")
    ax.axvline(5.5, color=GRAY, ls="--", lw=1.1)
    ax.annotate("Debt-Free Post-Q3 2025\n($351M Cash, $0 Debt at Q3 26)", xy=(5, 351), xytext=(2.6, 1750),
                fontsize=8.5, fontweight="bold", color=GREEN,
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.2))
    ax.set_xticks(xb); ax.set_xticklabels(bs_lbls, rotation=30, ha="right", fontsize=8.5)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 14 — Debt-Free Balance Sheet & Net Cash Rebuilding (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    style_ax(ax)
    finish_chart(fig, "chart_14_balance_sheet_cash_vs_debt.png", SRC_MODEL)
    chart_log.append(("chart_14_balance_sheet_cash_vs_debt.png", "Balance Sheet & Liquidity", "Balance Sheet tab"))

    # ------------------------------------------------------------------
    # CHART 15: Diluted Share Count Shrinkage & EPS Growth
    # ------------------------------------------------------------------
    d_sh = vals(ws_is, 29)
    g_eps = vals(ws_is, 31)
    ng_eps = vals(ws_is, 46)
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x, d_sh, width=0.52, color=PALE, edgecolor=BLUE, lw=1.0, label="Weighted Avg. Diluted Shares (M)")
    for i, s in enumerate(d_sh):
        ax1.text(i, s + 0.9, f"{s:.1f}M", ha="center", fontsize=8, color=BLUE, fontweight="bold")
    ax1.set_ylabel("Diluted Shares (Millions)", fontweight="bold", color=BLUE)
    ax1.set_ylim(0, 82)
    ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=28, ha="right")
    ax1.axvline(4.5, color=GRAY, ls="--", lw=1.1)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(x, ng_eps, color=NAVY, marker="o", lw=2.3, label="Non-GAAP Diluted EPS ($)")
    ax2.plot(x, g_eps, color=ORANGE, marker="s", lw=2.0, ls="--", label="GAAP Diluted EPS ($)")
    for i in [0, 4, 5, 9]:
        ax2.text(i, ng_eps[i]+0.7, f"${ng_eps[i]:.2f}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Diluted EPS ($/ADS)", fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 23)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 15 — Accretive Buybacks Shrinking Share Count & Compounding EPS (FY2021A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=False, fontsize=8.6)
    finish_chart(fig, "chart_15_diluted_share_count_buybacks.png", SRC_MODEL)
    chart_log.append(("chart_15_diluted_share_count_buybacks.png", "Capital Allocation / EPS", "Income Statement tab"))

    # ------------------------------------------------------------------
    # CHART 16: Working Capital Cycle (DSO, DPO & Current Deferred Rev)
    # ------------------------------------------------------------------
    dso = vals(ws_bs, 52, all_cols)
    dpo = vals(ws_bs, 53, all_cols)
    drev = vals(ws_bs, 23, all_cols)
    fig, ax1 = plt.subplots(figsize=(9, 4.7))
    ax1.bar(xb, drev, width=0.52, color=PALE, edgecolor=NAVY, lw=0.8, label="Current Deferred Revenue ($M)")
    ax1.set_ylabel("Current Deferred Revenue ($M)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 620)
    ax1.set_xticks(xb); ax1.set_xticklabels(bs_lbls, rotation=30, ha="right", fontsize=8.5)
    ax1.axvline(5.5, color=GRAY, ls="--", lw=1.1)
    style_ax(ax1)
    ax2 = ax1.twinx()
    ax2.plot(xb, dso, color=RED, marker="o", lw=2.2, label="DSO (Days)")
    ax2.plot(xb, dpo, color=GREEN, marker="s", lw=2.0, label="DPO (Days)")
    ax2.annotate("Q3 26 DSO Peak\n(104.7d → Norm. 85d)", xy=(5, dso[5]), xytext=(5.5, 110),
                 fontsize=8.3, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED))
    ax2.set_ylabel("Days", fontweight="bold", color=DARK)
    ax2.set_ylim(15, 125)
    ax2.spines["top"].set_visible(False)
    ax1.set_title("Figure 16 — Working Capital Dynamics: DSO Normalization Tailwind & Deferred Revenue Growth", fontsize=12.0, fontweight="bold", pad=12)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=False, fontsize=8.6)
    finish_chart(fig, "chart_16_working_capital_dso_dpo.png", SRC_MODEL)
    chart_log.append(("chart_16_working_capital_dso_dpo.png", "Working Capital", "Balance Sheet tab"))

    # ------------------------------------------------------------------
    # CHART 17: Addressable Market (TAM / SAM) Sizing
    # ------------------------------------------------------------------
    t_cats = ["Core CCaaS &\nCX Software", "Agentic CX AI\n(Labor Displ. TAM)", "Financial Crime\n& Compliance", "Public Safety\nDigital Evidence"]
    t_26 = [28.0, 22.0, 16.5, 4.0]
    t_30 = [42.0, 48.0, 25.0, 6.5]
    xt = np.arange(len(t_cats))
    fig, ax = plt.subplots(figsize=(9, 4.7))
    b1 = ax.bar(xt - 0.19, t_26, 0.36, color=NAVY, label="2026E TAM ($70.5B Combined) [ASSUMPTION]")
    b2 = ax.bar(xt + 0.19, t_30, 0.36, color=LTBLUE, label="2030E TAM ($121.5B Combined) [ASSUMPTION]")
    for b, v in zip(b1, t_26):
        ax.text(b.get_x()+b.get_width()/2, v+0.8, f"${v:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    for b, v in zip(b2, t_30):
        ax.text(b.get_x()+b.get_width()/2, v+0.8, f"${v:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax.set_xticks(xt); ax.set_xticklabels(t_cats, fontsize=9.2)
    ax.set_ylabel("Addressable Market Size ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 56)
    ax.set_title("Figure 17 — Expanding Multi-Vertical Total Addressable Market (2026E vs. 2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    style_ax(ax)
    finish_chart(fig, "chart_17_tam_sam_market_opportunity.png", "Source: Internal top-down TAM synthesis anchored on NICE FY2025 Form 20-F & industry benchmarks [ASSUMPTION].")
    chart_log.append(("chart_17_tam_sam_market_opportunity.png", "Market Opportunity (TAM)", "Task 1 Section 8 [ASSUMPTION]"))

    # ------------------------------------------------------------------
    # CHART 18: Bear / Base / Bull Revenue & GAAP EBIT Margin Trajectories
    # ------------------------------------------------------------------
    sc_yrs = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    xs_c = np.arange(len(sc_yrs))
    # Exact trajectories from 3-scenario verified model
    rev_base = [2945.4] + vals(ws_is, 5, [8,9,10,11,12])
    rev_bear = [2945.4, 3126.2, 3233.6, 3319.9, 3388.4, 3446.3]
    rev_bull = [2945.4, 3201.0, 3569.1, 3981.0, 4431.7, 4915.2]
    em_base = [21.9] + [v*100 for v in vals(ws_is, 19, [8,9,10,11,12])]
    em_bear = [21.9, 11.9, 11.3, 11.2, 11.2, 11.3]
    em_bull = [21.9, 16.8, 20.3, 22.7, 24.3, 25.5]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    ax1.plot(xs_c, rev_bull, color=GREEN, marker="^", lw=2.3, label="Bull ($4,915M, +10.8% CAGR)")
    ax1.plot(xs_c, rev_base, color=NAVY, marker="o", lw=2.5, label="Base ($4,213M, +7.4% CAGR)")
    ax1.plot(xs_c, rev_bear, color=RED, marker="v", lw=2.1, ls="--", label="Bear ($3,446M, +3.2% CAGR)")
    ax1.fill_between(xs_c, rev_bear, rev_bull, color=PALE, alpha=0.28)
    ax1.set_xticks(xs_c); ax1.set_xticklabels(sc_yrs, rotation=25, ha="right", fontsize=8.5)
    ax1.set_ylabel("Total Revenue ($M)", fontweight="bold")
    ax1.set_title("Revenue Scenarios ($M)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=False, fontsize=8)
    style_ax(ax1)

    ax2.plot(xs_c, em_bull, color=GREEN, marker="^", lw=2.3, label="Bull (FY30E: 25.5%)")
    ax2.plot(xs_c, em_base, color=NAVY, marker="o", lw=2.5, label="Base (FY30E: 20.9%)")
    ax2.plot(xs_c, em_bear, color=RED, marker="v", lw=2.1, ls="--", label="Bear (FY30E: 11.3%)")
    ax2.fill_between(xs_c, em_bear, em_bull, color=PALE, alpha=0.28)
    ax2.set_xticks(xs_c); ax2.set_xticklabels(sc_yrs, rotation=25, ha="right", fontsize=8.5)
    ax2.set_ylabel("GAAP Operating Margin (%)", fontweight="bold")
    ax2.set_ylim(8, 30)
    ax2.set_title("GAAP EBIT Margin Scenarios (%)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower left", frameon=False, fontsize=8)
    style_ax(ax2)
    fig.suptitle("Figure 18 — Bear / Base / Bull Scenario Operating Pathways (FY2025A–FY2030E)", fontsize=12.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_18_bear_base_bull_revenue_ebit.png", SRC_MODEL)
    chart_log.append(("chart_18_bear_base_bull_revenue_ebit.png", "Scenario Analysis", "Scenarios & Income Statement tabs"))

    # ------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF Sensitivity 5x5 Heatmap (Float-safe .2f!)
    # ------------------------------------------------------------------
    wacc_ax = [ws_dcf.cell(r, 2).value * 100 for r in range(66, 71)]
    g_ax = [ws_dcf.cell(65, c).value * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])

    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=135.0,
                cbar_kws={"label": "Implied Share Price ($/ADS)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10.5, "weight": "bold"}, ax=ax)
    # Highlight center cell (Base Case: row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.8))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=11, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=11, fontweight="bold")
    ax.set_title("Figure 28 — DCF Sensitivity Matrix: Implied Price per ADS ($) [Base: $155.61]", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "Source: NICE Financial Model DCF tab (live SUMPRODUCT 5x5 grid; Base WACC 10.38%, g 2.50%).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF (CORE)", "DCF tab rows 65-70"))

    # ------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # ------------------------------------------------------------------
    pv_exp = float(ws_dcf["C41"].value)
    pv_tv = float(ws_dcf["C43"].value)
    ev_dcf = float(ws_dcf["C44"].value)
    cash_v = float(ws_dcf["C16"].value)
    eq_dcf = float(ws_dcf["C49"].value)
    steps = ["PV of Explicit\nUFCFs (FY26–30E)", "PV of Terminal\nValue (72.3%)", "Implied\nEnterprise Value", "Plus: Cash &\nST Inv. ($0 Debt)", "Implied\nEquity Value"]
    bottoms = [0, pv_exp, 0, ev_dcf, 0]
    heights = [pv_exp, pv_tv, ev_dcf, cash_v, eq_dcf]
    cols_w = [BLUE, LTBLUE, NAVY, GREEN, "#10375C"]
    fig, ax = plt.subplots(figsize=(9, 4.9))
    bars = ax.bar(np.arange(len(steps)), heights, bottom=bottoms, width=0.55, color=cols_w, alpha=0.93)
    for i, (b, h, bot) in enumerate(zip(bars, heights, bottoms)):
        top = bot + h
        lbl = f"${h:,.0f}M" if i != 4 else f"${h:,.0f}M\n($155.61/sh)"
        ax.text(i, top + 200, lbl, ha="center", va="bottom", fontsize=9, fontweight="bold", color=DARK)
    ax.set_xticks(np.arange(len(steps))); ax.set_xticklabels(steps, fontsize=9)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_ylim(0, eq_dcf * 1.18)
    ax.set_title("Figure 29 — Perpetuity Growth DCF Enterprise-to-Equity Value Bridge (Base Case)", fontsize=12.5, fontweight="bold", pad=12)
    style_ax(ax)
    finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", "Source: NICE Financial Model DCF tab (WACC 10.38%, g 2.50%, 59.955M TSM diluted shares).")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation — DCF", "DCF tab rows 41-50"))

    # ------------------------------------------------------------------
    # CHART 30: Comparable Companies Scatter (EBITDA Margin vs EV/EBITDA)
    # ------------------------------------------------------------------
    p_names, p_em, p_mult, p_revgr = [], [], [], []
    for r in range(5, 16):
        tk = ws_comp.cell(r, 1).value.split("(")[-1].rstrip(")")
        p_names.append(tk)
        p_em.append(float(ws_comp.cell(r, 11).value) * 100)
        p_mult.append(float(ws_comp.cell(r, 13).value))
        p_revgr.append(float(ws_comp.cell(r, 8).value) * 100)
    nice_em = float(ws_comp.cell(23, 11).value) * 100
    nice_mult = float(ws_comp.cell(23, 13).value)

    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.scatter(p_em, p_mult, s=95, color=BLUE, alpha=0.82, edgecolors=NAVY, lw=1.0, label="Public Software / CCaaS / FinCrime Peers (n=11)")
    for tk, em_v, m_v in zip(p_names, p_em, p_mult):
        dy = 1.2 if tk not in ("CRM", "GEN") else -2.2
        ax.annotate(tk, (em_v, m_v), xytext=(5, dy), textcoords="offset points", fontsize=8.8, fontweight="bold", color=DARK)
    ax.scatter([nice_em], [nice_mult], s=190, color=RED, marker="*", zorder=6, label=f"NICE Ltd. ({nice_em:.1f}% EBITDA Mgn, {nice_mult:.1f}x EV/EBITDA)")
    ax.annotate("NICE (Spot $89.61)\n57% Discount to Median!", xy=(nice_em, nice_mult), xytext=(nice_em+4, nice_mult-1.5),
                fontsize=9.2, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.3))
    med_mult = float(ws_comp.cell(19, 13).value)
    ax.axhline(med_mult, color=GRAY, ls="--", lw=1.2, label=f"Peer Median EV/EBITDA: {med_mult:.1f}x")
    ax.set_xlabel("LTM GAAP EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EV / LTM GAAP EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 52)
    ax.set_title("Figure 30 — Peer Valuation Dislocation: Profitability vs. EV / LTM GAAP EBITDA", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax)
    finish_chart(fig, "chart_30_comps_growth_vs_multiple.png", "Source: yfinance market close November 30, 2026 & NICE Financial Model Comparable Companies tab.")
    chart_log.append(("chart_30_comps_growth_vs_multiple.png", "Valuation — Comps", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & Fwd P/E)
    # ------------------------------------------------------------------
    all_tks = p_names + ["NICE"]
    all_ev_eb = p_mult + [nice_mult]
    all_fpe = [float(ws_comp.cell(r, 14).value) for r in range(5, 16)] + [float(ws_comp.cell(23, 14).value)]
    # Sort by EV/EBITDA
    order1 = np.argsort(all_ev_eb)
    order2 = np.argsort(all_fpe)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.4, 4.8))
    y1 = np.arange(len(all_tks))
    cols1 = [RED if all_tks[i] == "NICE" else BLUE for i in order1]
    ax1.barh(y1, [all_ev_eb[i] for i in order1], color=cols1, height=0.62)
    for idx, i in enumerate(order1):
        ax1.text(all_ev_eb[i]+0.7, idx, f"{all_ev_eb[i]:.1f}x", va="center", fontsize=8.3, fontweight="bold" if all_tks[i]=="NICE" else "normal", color=RED if all_tks[i]=="NICE" else DARK)
    ax1.axvline(med_mult, color=NAVY, ls="--", lw=1.2)
    ax1.set_yticks(y1); ax1.set_yticklabels([all_tks[i] for i in order1], fontsize=9, fontweight="bold")
    ax1.set_xlim(0, 54); ax1.set_xlabel("EV / LTM GAAP EBITDA (x)", fontweight="bold")
    ax1.set_title(f"EV / LTM GAAP EBITDA (Median: {med_mult:.1f}x)", fontsize=11, fontweight="bold")
    style_ax(ax1)

    med_pe = float(ws_comp.cell(19, 14).value)
    cols2 = [RED if all_tks[i] == "NICE" else LTBLUE for i in order2]
    ax2.barh(y1, [all_fpe[i] for i in order2], color=cols2, height=0.62)
    for idx, i in enumerate(order2):
        ax2.text(all_fpe[i]+0.5, idx, f"{all_fpe[i]:.1f}x", va="center", fontsize=8.3, fontweight="bold" if all_tks[i]=="NICE" else "normal", color=RED if all_tks[i]=="NICE" else DARK)
    ax2.axvline(med_pe, color=NAVY, ls="--", lw=1.2)
    ax2.set_yticks(y1); ax2.set_yticklabels([all_tks[i] for i in order2], fontsize=9, fontweight="bold")
    ax2.set_xlim(0, 33); ax2.set_xlabel("Forward Non-GAAP P/E (x)", fontweight="bold")
    ax2.set_title(f"Forward Non-GAAP P/E (Median: {med_pe:.1f}x)", fontsize=11, fontweight="bold")
    style_ax(ax2)
    fig.suptitle("Figure 31 — Public Comparable Valuation Multiples Ranking (NICE Highlighted in Red)", fontsize=12.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_31_peer_multiples_comparison.png", "Source: yfinance market close November 30, 2026 & NICE Financial Model Comparable Companies tab.")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation — Comps", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # ------------------------------------------------------------------
    ff_methods = [
        "52-Week Trading Range\n(Market Reference)",
        "Sum-of-the-Parts Floor\n(Actimize 13x + CX 9x)",
        "DCF — Exit Multiple\n(7.5x–9.5x FY30E EBITDA)",
        "Trading Comps (50% Wt.)\n(6.5x–12.5x FY27E EBITDA)",
        "DCF — Perpetuity (50% Wt.)\n(±50bps WACC & g)",
        "BLENDED 12M TARGET\n(50% DCF + 50% Comps)",
    ]
    ff_lows  = [83.10, 118.00, float(ws_val["B15"].value), float(ws_val["B14"].value), float(ws_val["B13"].value), float(ws_val["B17"].value)]
    ff_highs = [135.55, 139.00, float(ws_val["D15"].value), float(ws_val["D14"].value), float(ws_val["D13"].value), float(ws_val["D17"].value)]
    ff_bases = [89.61, float(ws_val["F25"].value), float(ws_val["C15"].value), float(ws_val["C14"].value), float(ws_val["C13"].value), float(ws_val["B8"].value)]
    ff_cols  = ["#A5A5A5", GREEN, LTBLUE, BLUE, NAVY, "#10375C"]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yf_pos = np.arange(len(ff_methods))
    for i, (lo, hi, b_v, col) in enumerate(zip(ff_lows, ff_highs, ff_bases, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.86)
        ax.scatter([b_v], [i], color="white", edgecolors="black", s=55, zorder=5)
        ax.text(lo - 2.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
        ax.text(hi + 2.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)

    spot = float(ws_val["B6"].value)
    tgt = float(ws_val["B8"].value)
    ax.axvline(spot, color=RED, ls="--", lw=2.0, label=f"Current Price: ${spot:.2f} (Nov 30, 2026)")
    ax.axvline(tgt, color="#000000", ls="-", lw=2.0, label=f"12M Target Price: ${tgt:.2f} (+62.9%, BUY)")
    ax.set_xlim(62, 210)
    ax.set_yticks(yf_pos); ax.set_yticklabels(ff_methods, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied Value per ADS ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 32 — NICE Ltd. Valuation Football Field Summary ($/ADS)", fontsize=13, fontweight="bold", pad=22)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, frameon=False, fontsize=9.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    finish_chart(fig, "chart_32_valuation_football_field.png", "Source: NICE Financial Model Valuation Summary tab (50% DCF Perpetuity + 50% Trading Comps).")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Summary (CORE)", "Valuation Summary tab"))

    # ------------------------------------------------------------------
    # CHART 33: SOTP Actimize Floor & Bear / Base / Bull Scenario Targets
    # ------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.4, 4.7))
    sotp_lbls = ["Actimize\n(13x EBIT)", "CXone+Cognigy\n(9x EBIT)", "Unallocated\nCorp/SBC (8x)", "Net Cash\n($351M)", "SOTP Equity\nValue/Share"]
    sotp_v = [float(ws_val["F22"].value), float(ws_val["F23"].value), float(ws_val["F24"].value), float(ws_dcf["C16"].value)/float(ws_dcf["C11"].value), float(ws_val["F25"].value)]
    sotp_c = [GREEN, NAVY, RED, LTBLUE, "#10375C"]
    b_s = ax1.bar(np.arange(len(sotp_lbls)), sotp_v, width=0.56, color=sotp_c, alpha=0.9)
    ax1.axhline(0, color="black", lw=0.8)
    ax1.axhline(spot, color=RED, ls="--", lw=1.4, label=f"Spot: ${spot:.2f}")
    for i, v in enumerate(sotp_v):
        ax1.text(i, v + (3 if v >= 0 else -8), f"${v:.1f}", ha="center", fontsize=8.5, fontweight="bold")
    ax1.set_xticks(np.arange(len(sotp_lbls))); ax1.set_xticklabels(sotp_lbls, fontsize=8.2)
    ax1.set_ylabel("Value per ADS ($)", fontweight="bold")
    ax1.set_ylim(-42, 148)
    ax1.set_title("Sum-of-the-Parts Value per Share ($128.50)", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
    style_ax(ax1)

    sc_lbls = ["Bear Case\n(25% Prob)", "Current Spot\n(Nov 30)", "Prob-Wtd\nExpected", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
    sc_px = [float(ws_val["G30"].value), spot, float(ws_val["G33"].value), float(ws_val["G31"].value), float(ws_val["G32"].value)]
    sc_cols = [RED, GRAY, BLUE, NAVY, GREEN]
    b_sc = ax2.bar(np.arange(len(sc_lbls)), sc_px, width=0.56, color=sc_cols, alpha=0.92)
    for i, v in enumerate(sc_px):
        pct_s = (v/spot - 1)*100
        tag = f"${v:.2f}\n({pct_s:+.1f}%)" if i != 1 else f"${v:.2f}\n(Spot)"
        ax2.text(i, v + 5, tag, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
    ax2.set_xticks(np.arange(len(sc_lbls))); ax2.set_xticklabels(sc_lbls, fontsize=8.5)
    ax2.set_ylabel("Implied Price per ADS ($)", fontweight="bold")
    ax2.set_ylim(0, 255)
    ax2.set_title("Asymmetric Scenario Payoff (~3.6:1 Skew)", fontsize=11, fontweight="bold")
    style_ax(ax2)
    fig.suptitle("Figure 33 — Actimize SOTP Floor & Bear / Base / Bull Asymmetric Risk-Reward", fontsize=12.5, fontweight="bold", y=1.01)
    finish_chart(fig, "chart_33_sotp_and_scenario_targets.png", "Source: NICE Financial Model Valuation Summary tab (Sections 3 & 4).")
    chart_log.append(("chart_33_sotp_and_scenario_targets.png", "Valuation Summary / Scenarios", "Valuation Summary tab"))

    # ------------------------------------------------------------------
    # CHART 34: Valuation Multiples De-Rating Context (Implied Target vs Spot)
    # ------------------------------------------------------------------
    m_cats = ["EV / LTM\nRevenue", "EV / FY27E\nGAAP EBITDA", "EV / FY27E\nPost-SBC FCF", "FY26E\nNon-GAAP P/E", "FY27E\nNon-GAAP P/E"]
    ev_spot = float(ws_dcf["C18"].value)
    ev_tgt = tgt * float(ws_dcf["C11"].value) - float(ws_dcf["C16"].value)
    ebitda27 = float(ws_is["I37"].value)
    fcf27_sbc = float(ws_cf["I36"].value)
    ltm_rev = float(ws_is["G5"].value)
    eps26_ng = float(ws_is["H46"].value)
    eps27_ng = float(ws_is["I46"].value)
    m_spot = [ev_spot/ltm_rev, ev_spot/ebitda27, ev_spot/fcf27_sbc, spot/eps26_ng, spot/eps27_ng]
    m_tgt  = [ev_tgt/ltm_rev,  ev_tgt/ebitda27,  ev_tgt/fcf27_sbc,  tgt/eps26_ng,  tgt/eps27_ng]
    xm = np.arange(len(m_cats))
    fig, ax = plt.subplots(figsize=(9, 4.7))
    b1 = ax.bar(xm - 0.19, m_spot, 0.36, color=RED, alpha=0.85, label="At Current Spot ($89.61)")
    b2 = ax.bar(xm + 0.19, m_tgt, 0.36, color=NAVY, alpha=0.92, label="At 12M Target Price ($146.00)")
    for b, v in zip(b1, m_spot):
        ax.text(b.get_x()+b.get_width()/2, v+0.25, f"{v:.1f}x", ha="center", fontsize=8.5, fontweight="bold", color=RED)
    for b, v in zip(b2, m_tgt):
        ax.text(b.get_x()+b.get_width()/2, v+0.25, f"{v:.1f}x", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xm); ax.set_xticklabels(m_cats, fontsize=9)
    ax.set_ylabel("Valuation Multiple (x)", fontweight="bold")
    ax.set_ylim(0, max(m_tgt)*1.22)
    ax.set_title("Figure 34 — Implied Valuation Multiples: Current Spot ($89.61) vs. $146.00 Target (Still Below Peers)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    style_ax(ax)
    finish_chart(fig, "chart_34_implied_multiples_spot_vs_target.png", "Source: NICE Financial Model (Income Statement, Cash Flow Statement & Valuation Summary tabs).")
    chart_log.append(("chart_34_implied_multiples_spot_vs_target.png", "Valuation Cross-Check", "Valuation Summary & IS/CF tabs"))

    # Verify all generated PNGs & write chart_index.txt
    lines = [
        "NICE LTD. (NASDAQ: NICE) — INSTITUTIONAL CHART INDEX",
        "Date: 2026-11-30 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
        "=" * 92,
        f"Total Charts Generated: {len(chart_log)}",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, sec, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w_px, h_px = im.size
        kb = p.stat().st_size / 1024
        lines.append(f"{idx:2d}. {fname:46s} | {sec:28s} | {w_px}x{h_px}px ({kb:.0f} KB) | {src}")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
        "- Customer Cohort / Net Dollar Retention History: NICE does not disclose annual cohort retention tables or NRR in Form 20-F filings; omitted rather than fabricated.",
        "- Debt Maturity Schedule: NICE retired its $460M 2025 convertible notes in Q3 2025 and carries $0.0M financial debt as of Q3 2026 ($300M revolver undrawn); covered in chart_14.",
        "- Street Consensus Price Target Distribution: External sell-side broker target distribution feed not connected; omitted per research-integrity rules.",
        "- Precedent M&A Transactions Chart: Near-term M&A is not an active catalyst (0% target weight); omitted to avoid cluttering standalone valuation.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"SUCCESS: Generated {len(chart_log)} PNG charts and chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
