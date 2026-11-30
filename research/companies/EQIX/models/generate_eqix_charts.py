#!/usr/bin/env python3
"""
Equinix, Inc. (NASDAQ: EQIX) — Task 4 Publication-Grade Chart Generator (300 DPI)
Reads cached values directly from recalculated EQIX_Financial_Model_2026-11-28.xlsx (data_only=True),
verified Yahoo Finance history, and Q3 2026 SEC/IR disclosures.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/EQIX")
MODEL_PATH = ROOT / "models/EQIX_Financial_Model_2026-11-28.xlsx"
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8

NAVY   = "#1F4E79"
BLUE   = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL   = "#2A9D8F"
GREEN  = "#70AD47"
ORANGE = "#ED7D31"
RED    = "#C00000"
GREY   = "#7F7F7F"
LTGREY = "#D9D9D9"

def save_fig(fig, fname: str, source: str):
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.2, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev  = wb["Revenue Model"]
    ws_is   = wb["Income Statement"]
    ws_cf   = wb["Cash Flow Statement"]
    ws_bs   = wb["Balance Sheet"]
    ws_dcf  = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val  = wb["Valuation Summary"]

    # Helper to pull annual columns: FY22A..FY25A + FY26E..FY31E (skipping LTM col G=7 for clean annual time series!)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    yrs = [ws_rev.cell(5, c).value for c in ann_cols] # ['FY2022A', ..., 'FY2031E']
    last_act_idx = 3 # FY2025A index in yrs

    def row_vals(ws, row, cols=ann_cols):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    chart_log = []

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500 Rebased + Target Line)
    # -------------------------------------------------------------------------
    eq = pd.read_csv(DATA_DIR / "EQIX_5y_history.csv", parse_dates=["Date"])
    sp = pd.read_csv(DATA_DIR / "GSPC_5y_history.csv", parse_dates=["Date"])
    eq["Date"] = pd.to_datetime(eq["Date"], utc=True).dt.tz_localize(None)
    sp["Date"] = pd.to_datetime(sp["Date"], utc=True).dt.tz_localize(None)
    cutoff = eq["Date"].max() - pd.Timedelta(days=730)
    eq2 = eq[eq["Date"] >= cutoff].copy().reset_index(drop=True)
    sp2 = sp[sp["Date"] >= cutoff].copy().reset_index(drop=True)
    merged = pd.merge(eq2[["Date", "Close"]], sp2[["Date", "Close"]], on="Date", suffixes=("_EQIX", "_SP"))
    merged["SP_Rebased"] = merged["Close_SP"] / merged["Close_SP"].iloc[0] * merged["Close_EQIX"].iloc[0]

    cur_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C16"].value)

    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(merged["Date"], merged["Close_EQIX"], color=NAVY, linewidth=2.2, label=f"EQIX (Close: ${cur_px:.2f})")
    ax.plot(merged["Date"], merged["SP_Rebased"], color=GREY, linewidth=1.5, linestyle="--", alpha=0.85, label="S&P 500 (Rebased to EQIX)")
    ax.axhline(tgt_px, color=GREEN, linestyle=":", linewidth=1.8, label=f"12M Price Target: ${tgt_px:.0f} (HOLD)")
    ax.fill_between(merged["Date"], merged["Close_EQIX"], merged["Close_EQIX"].min() * 0.96, color=LTBLUE, alpha=0.10)
    ax.set_title("Figure 1 — Equinix (EQIX) 24-Month Share Price vs. S&P 500 (Rebased)", fontsize=12.5, fontweight="bold", pad=10)
    ax.set_ylabel("Share Price (USD)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through Nov 27, 2026; Analyst 12M Target Price [ASSUMPTION].")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "Yahoo Finance (Nov 27, 2026) & Valuation Summary"))

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth (FY2022A-FY2031E)
    # -------------------------------------------------------------------------
    rev_tot = row_vals(ws_is, 7)
    rev_g   = [None] + [(rev_tot[i] / rev_tot[i-1] - 1) * 100 for i in range(1, len(rev_tot))]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    x = np.arange(len(yrs))
    bar_colors = [NAVY if i <= last_act_idx else BLUE for i in range(len(yrs))]
    bars = ax1.bar(x, rev_tot, width=0.60, color=bar_colors, alpha=0.92, label="Total Revenue ($M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 250, f"${rev_tot[i]/1000:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#222222")
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax1.text(last_act_idx + 0.65, max(rev_tot)*1.08, "Projected (E) ->", fontsize=8.8, color=GREY, fontweight="bold")
    ax1.set_ylim(0, max(rev_tot)*1.18)
    ax1.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right", fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.2, markersize=5.5, label="YoY Growth (%)")
    for i in range(1, len(yrs)):
        ax2.text(x[i], rev_g[i] + 0.6, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 18)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 2 — Consolidated Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_and_growth.png", "EQIX FY2025 10-K, Q4'23/Q3'26 Earnings Releases; FY26E-FY31E Analyst Model [ASSUMPTION].")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03: Revenue by Product / Service Line — Stacked Area (Core Priority!)
    # -------------------------------------------------------------------------
    prod_dict = {
        "Colocation": row_vals(ws_rev, 7),
        "Interconnection": row_vals(ws_rev, 9),
        "Managed Infrastructure": row_vals(ws_rev, 11),
        "Other Recurring": row_vals(ws_rev, 13),
        "Non-Recurring": row_vals(ws_rev, 18),
    }
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.stackplot(x, *prod_dict.values(), labels=list(prod_dict.keys()), colors=[NAVY, TEAL, LTBLUE, GREEN, ORANGE], alpha=0.88)
    ax.axvline(last_act_idx, color="#444444", linestyle="--", linewidth=1.2)
    ax.text(last_act_idx + 0.18, max(rev_tot)*0.93, "Projected (E) ->", fontsize=9, color="#444444", fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right", fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 3 — Revenue Mix by Service Line (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "EQIX Revenue Model (10-K/Q3'26 Earnings Release; FY26E-FY31E [ASSUMPTION]).")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis / Revenue Model", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04: Revenue by Geography — Stacked Bar (Core Priority!)
    # -------------------------------------------------------------------------
    geo_dict = {
        "Americas": row_vals(ws_rev, 24),
        "EMEA": row_vals(ws_rev, 26),
        "Asia-Pacific": row_vals(ws_rev, 28),
    }
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    bottom = np.zeros(len(yrs))
    for lbl, col_hex in [("Americas", NAVY), ("EMEA", BLUE), ("Asia-Pacific", TEAL)]:
        arr = np.array(geo_dict[lbl])
        ax.bar(x, arr, width=0.60, bottom=bottom, label=lbl, color=col_hex, alpha=0.92)
        bottom += arr
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax.text(last_act_idx + 0.65, max(rev_tot)*0.96, "Projected (E) ->", fontsize=9, color=GREY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right", fontsize=9)
    ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 4 — Revenue by Geographic Region (Americas, EMEA, APAC)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "EQIX ASC 280 Segment Disclosures (FY25 10-K, Q3'26 PR; FY26E-FY31E [ASSUMPTION]).")
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis / Revenue Model", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 05: Owned vs. Leased IBX Real Estate Footprint by Region (Q3 2026)
    # -------------------------------------------------------------------------
    regions = ["Americas\n(108 IBXs)", "EMEA\n(90 IBXs)", "Asia-Pacific\n(59 IBXs)", "Worldwide\n(257 IBXs)"]
    owned_rev  = [853, 654, 187, 1694]
    leased_rev = [219, 159, 316, 694]
    owned_pct  = [80, 80, 37, 71]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    xr = np.arange(len(regions))
    ax.bar(xr, owned_rev, width=0.52, color=NAVY, label="Owned Real Estate Recurring Rev ($M)")
    ax.bar(xr, leased_rev, width=0.52, bottom=owned_rev, color=LTBLUE, label="Leased Facility Recurring Rev ($M)")
    for i in range(len(regions)):
        tot = owned_rev[i] + leased_rev[i]
        ax.text(xr[i], tot + 45, f"{owned_pct[i]}% Owned", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xr); ax.set_xticklabels(regions, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Q3 2026 Quarterly Recurring Revenue ($M)", fontsize=10, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 2750)
    ax.set_title("Figure 5 — Real Estate Ownership: Owned vs. Leased Q3 2026 Recurring Revenue", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_global_ibx_portfolio_owned_vs_leased.png", "Equinix Q3 2026 Earnings Presentation p.29 (Oct 28, 2026). Excludes xScale & atNorth JVs.")
    chart_log.append(("chart_05_global_ibx_portfolio_owned_vs_leased.png", "Company 101 / Assets", "Q3 2026 Earnings Presentation p.29"))

    # -------------------------------------------------------------------------
    # CHART 06: Interconnection Ecosystem Growth (Physical + Virtual, Q3'25-Q3'26)
    # -------------------------------------------------------------------------
    q_lbls = ["Q3 2025", "Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026"]
    phys_ic = [431.5, 437.7, 441.4, 449.1, 454.9]
    virt_ic = [67.9,  69.5,  71.6,  73.6,  74.7]
    tot_ic  = [p + v for p, v in zip(phys_ic, virt_ic)]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    xq = np.arange(len(q_lbls))
    ax.bar(xq, phys_ic, width=0.52, color=NAVY, label="Physical Cross-Connects (k)")
    ax.bar(xq, virt_ic, width=0.52, bottom=phys_ic, color=TEAL, label="Virtual Connections / Equinix Fabric (k)")
    for i, t in enumerate(tot_ic):
        ax.text(xq[i], t + 7, f"{t:,.1f}k", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xticks(xq); ax.set_xticklabels(q_lbls, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Active Interconnections (Thousands)", fontsize=10, fontweight="bold")
    ax.set_ylim(0, 600)
    ax.set_title("Figure 6 — Global Interconnection Moat: 529,600 Active Links (Q3'25–Q3'26)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_06_interconnection_ecosystem_growth.png", "Equinix Q3 2026 Earnings Presentation p.23 (Oct 28, 2026).")
    chart_log.append(("chart_06_interconnection_ecosystem_growth.png", "Company 101 / Moat", "Q3 2026 Earnings Presentation p.23"))

    # -------------------------------------------------------------------------
    # CHART 07: Cabinet Utilization & Regional MRR per Cabinet (Q3'25-Q3'26)
    # -------------------------------------------------------------------------
    mrr_amer = [2634, 2694, 2735, 2743, 2783]
    mrr_emea = [2287, 2418, 2379, 2401, 2452]
    mrr_apac = [2313, 2355, 2372, 2379, 2389]
    mrr_ww   = [2436, 2518, 2524, 2538, 2574]
    util_ww  = [78, 76, 77, 78, 78]
    util_st  = [82, 82, 82, 82, 83]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    ax1.plot(xq, mrr_amer, marker="o", color=NAVY, linewidth=2.0, label="Americas ($2,783)")
    ax1.plot(xq, mrr_ww,   marker="s", color=ORANGE, linewidth=2.4, label="Worldwide ($2,574)")
    ax1.plot(xq, mrr_emea, marker="^", color=BLUE, linewidth=1.8, label="EMEA ($2,452)")
    ax1.plot(xq, mrr_apac, marker="d", color=TEAL, linewidth=1.8, label="APAC ($2,389)")
    ax1.set_xticks(xq); ax1.set_xticklabels(q_lbls, rotation=25, ha="right", fontsize=8.5)
    ax1.set_ylabel("MRR per Cabinet ($/Mo)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Monthly Recurring Revenue / Cabinet", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.bar(xq - 0.18, util_ww, width=0.35, color=BLUE, label="Worldwide Utilization (%)")
    ax2.bar(xq + 0.18, util_st, width=0.35, color=NAVY, label="Stabilized IBX Util. (%)")
    for i in range(len(xq)):
        ax2.text(xq[i]-0.18, util_ww[i]+1.2, f"{util_ww[i]}%", ha="center", fontsize=8.2, color=BLUE, fontweight="bold")
        ax2.text(xq[i]+0.18, util_st[i]+1.2, f"{util_st[i]}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
    ax2.set_ylim(0, 100)
    ax2.set_xticks(xq); ax2.set_xticklabels(q_lbls, rotation=25, ha="right", fontsize=8.5)
    ax2.set_ylabel("Cabinet Utilization (%)", fontsize=9.5, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Cabinet Utilization (Total vs. Stabilized)", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 7 — Pricing Power (MRR/Cabinet) & Portfolio Utilization Trends", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_07_cabinet_utilization_and_mrr.png", "Equinix Q3 2026 Earnings Presentation p.23 & p.30 (Oct 28, 2026).")
    chart_log.append(("chart_07_cabinet_utilization_and_mrr.png", "Company 101 / Unit Economics", "Q3 2026 Earnings Presentation p.23"))

    # -------------------------------------------------------------------------
    # CHART 10: GAAP Gross Margin & GAAP Operating (EBIT) Margin Expansion
    # -------------------------------------------------------------------------
    gm = [v * 100 for v in row_vals(ws_is, 11)]
    om = [v * 100 for v in row_vals(ws_is, 17)]
    fig, ax = plt.subplots(figsize=(9.0, 4.6))
    ax.plot(x, gm, marker="o", color=NAVY, linewidth=2.3, label="GAAP Gross Margin (%)")
    ax.plot(x, om, marker="s", color=TEAL, linewidth=2.3, label="GAAP Operating (EBIT) Margin (%)")
    for i in range(len(yrs)):
        ax.text(x[i], gm[i] + 1.1, f"{gm[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(x[i], om[i] + 1.1, f"{om[i]:.1f}%", ha="center", fontsize=8.2, color=TEAL, fontweight="bold")
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax.set_ylim(0, 68)
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right", fontsize=9)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_title("Figure 10 — GAAP Gross Margin & Operating (EBIT) Margin Expansion", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_gross_and_ebit_margins.png", "EQIX Income Statement (10-K/Q3'26 PR; FY26E-FY31E [ASSUMPTION]). SBC expensed in GAAP EBIT.")
    chart_log.append(("chart_10_gross_and_ebit_margins.png", "Financial Analysis / Margins", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 11: Adjusted EBITDA ($M) & Adjusted EBITDA Margin % vs. 53% 2029 Target
    # -------------------------------------------------------------------------
    ebitda = row_vals(ws_is, 40)
    eb_m   = [v * 100 for v in row_vals(ws_is, 41)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    bars = ax1.bar(x, ebitda, width=0.58, color=[NAVY if i <= last_act_idx else BLUE for i in range(len(yrs))], alpha=0.92, label="Adjusted EBITDA ($M)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 140, f"${ebitda[i]/1000:.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax1.set_ylim(0, max(ebitda)*1.20)
    ax1.set_ylabel("Adjusted EBITDA ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right", fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x, eb_m, color=GREEN, marker="o", linewidth=2.3, label="Adjusted EBITDA Margin (%)")
    ax2.axhline(53.0, color=RED, linestyle=":", linewidth=1.5, label="Mgmt 2029 Target (53%+)")
    for i in range(len(yrs)):
        ax2.text(x[i], eb_m[i] + 0.7, f"{eb_m[i]:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")
    ax2.set_ylim(38, 60)
    ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 11 — Adjusted EBITDA ($M) & Margin Expansion Toward 53%+ Target", fontsize=12.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_11_adjusted_ebitda_and_margin.png", "EQIX Income Statement & Q3'26 IR Presentation p.27 (53%+ 2029 target); FY26E-FY31E [ASSUMPTION].")
    chart_log.append(("chart_11_adjusted_ebitda_and_margin.png", "Financial Analysis / EBITDA", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 12: CapEx Breakdown (Recurring vs Expansion) vs CFO & GAAP FCF
    # -------------------------------------------------------------------------
    cfo    = row_vals(ws_cf, 12)
    rec_cx = [abs(v) for v in row_vals(ws_cf, 15)]
    exp_cx = [abs(v) for v in row_vals(ws_cf, 16)]
    fcf    = row_vals(ws_cf, 35)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x - 0.18, rec_cx, width=0.36, color=ORANGE, label="Recurring (Maintenance) CapEx ($M)")
    ax.bar(x - 0.18, exp_cx, width=0.36, bottom=rec_cx, color=NAVY, label="Non-Recurring (Expansion) CapEx ($M)")
    ax.bar(x + 0.18, cfo, width=0.36, color=TEAL, label="Operating Cash Flow — CFO ($M)")
    ax.plot(x, fcf, color=RED, marker="D", linewidth=2.2, markersize=5.5, label="GAAP Levered Free Cash Flow ($M)")
    ax.axhline(0, color="#333333", linewidth=1.0)
    ax.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax.set_xticks(x); ax.set_xticklabels(yrs, rotation=30, ha="right", fontsize=9)
    ax.set_ylabel("USD Millions ($M)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 12 — CapEx Supercycle (Maintenance vs. Expansion) vs. CFO & GAAP FCF", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_12_capex_breakdown_and_fcf.png", "EQIX Cash Flow Statement (FY22A-FY25A filings; FY26E-FY31E [ASSUMPTION]).")
    chart_log.append(("chart_12_capex_breakdown_and_fcf.png", "Financial Analysis / Cash Flow", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Diluted AFFO per Share, Annual Dividend & Payout Ratio %
    # -------------------------------------------------------------------------
    affo_sh = row_vals(ws_is, 56)
    dps     = row_vals(ws_is, 58)
    payout  = [v * 100 for v in row_vals(ws_is, 59)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    ax1.bar(x - 0.18, affo_sh, width=0.36, color=NAVY, label="Diluted AFFO / Share ($)")
    ax1.bar(x + 0.18, dps,     width=0.36, color=GREEN, label="Annual Cash Dividend / Share ($)")
    for i in range(len(yrs)):
        ax1.text(x[i]-0.18, affo_sh[i]+1.1, f"${affo_sh[i]:.1f}", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
        ax1.text(x[i]+0.18, dps[i]+1.1, f"${dps[i]:.1f}", ha="center", fontsize=7.4, fontweight="bold", color=GREEN)
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax1.set_ylim(0, max(affo_sh)*1.22)
    ax1.set_ylabel("Per Diluted Share (USD)", fontsize=10.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right", fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x, payout, color=ORANGE, marker="o", linewidth=2.0, linestyle="--", label="AFFO Payout Ratio (%)")
    ax2.set_ylim(20, 75)
    ax2.set_ylabel("Dividend Payout Ratio (% AFFO)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Figure 13 — REIT Cash Flow Compounding: AFFO/Share, Dividends & Payout Ratio", fontsize=12.2, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_13_affo_and_dividend_per_share.png", "EQIX Income Statement & Q3'26 IR Pres p.26 (11 straight years of dividend growth); FY26E-31E [ASSUMPTION].")
    chart_log.append(("chart_13_affo_and_dividend_per_share.png", "Financial Analysis / REIT AFFO", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 14: Scenario Analysis — Bear / Base / Bull Blended Targets & Revenue Trajectory
    # -------------------------------------------------------------------------
    scen_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
    scen_tgts  = [float(ws_val["F26"].value), float(ws_val["F27"].value), float(ws_val["F28"].value)]
    scen_cagrs = [float(ws_val["D26"].value)*100, float(ws_val["D27"].value)*100, float(ws_val["D28"].value)*100]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    xs = np.arange(3)
    b1 = ax1.bar(xs, scen_tgts, width=0.50, color=[RED, NAVY, GREEN], alpha=0.88)
    ax1.axhline(cur_px, color="#333333", linestyle="--", linewidth=1.4, label=f"Current: ${cur_px:.2f}")
    for i, b in enumerate(b1):
        pct = (scen_tgts[i]/cur_px - 1)*100
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+18, f"${scen_tgts[i]:,.0f}\n({pct:+.1f}%)", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax1.set_ylim(0, max(scen_tgts)*1.22)
    ax1.set_xticks(xs); ax1.set_xticklabels(scen_names, fontsize=9, fontweight="bold")
    ax1.set_ylabel("Implied 12M Value ($/Share)", fontsize=9.5, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_title("Implied Share Price by Scenario", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(xs, scen_cagrs, width=0.50, color=[RED, NAVY, GREEN], alpha=0.88)
    for i, b in enumerate(b2):
        ax2.text(b.get_x()+b.get_width()/2, b.get_height()+0.3, f"{scen_cagrs[i]:.1f}%", ha="center", va="bottom", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, 15)
    ax2.set_xticks(xs); ax2.set_xticklabels(scen_names, fontsize=9, fontweight="bold")
    ax2.set_ylabel("FY26E–FY31E Revenue CAGR (%)", fontsize=9.5, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("5-Year Revenue CAGR by Scenario", fontsize=11, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Valuation & Growth Comparison", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_revenue_and_affo.png", "EQIX Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    chart_log.append(("chart_14_scenario_revenue_and_affo.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

    # -------------------------------------------------------------------------
    # CHART 15: Global Data Center Colocation TAM Evolution (2025-2033E)
    # -------------------------------------------------------------------------
    tam_yrs = ["2025", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E", "2032E", "2033E"]
    # Grand View Research ($91.1B in 2025, $99.2B in 2026, 9.3% CAGR -> $184.4B in 2033)
    gvr = [91.1, 99.2, 108.4, 118.5, 129.5, 141.6, 154.7, 169.1, 184.4]
    # Precedence Research ($81.9B in 2025, $91.9B in 2026, 11.73% CAGR -> $199.7B in 2033)
    prc = [81.9, 91.9, 102.7, 114.7, 128.2, 143.2, 160.0, 178.8, 199.7]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    xt = np.arange(len(tam_yrs))
    ax.bar(xt - 0.18, gvr, width=0.36, color=NAVY, label="Grand View Research ($99.2B in '26; 9.3% CAGR)")
    ax.bar(xt + 0.18, prc, width=0.36, color=TEAL, label="Precedence Research ($91.9B in '26; 11.7% CAGR)")
    ax.text(1 - 0.18, gvr[1]+3, "$99B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.text(8 - 0.18, gvr[8]+3, "$184B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(8 + 0.18, prc[8]+3, "$200B", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
    ax.set_xticks(xt); ax.set_xticklabels(tam_yrs, fontsize=9)
    ax.set_ylabel("Global Colocation TAM ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_ylim(0, 230)
    ax.set_title("Figure 15 — Global Data Center Colocation Total Addressable Market (2025–2033E)", fontsize=12.2, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_15_global_colocation_tam.png", "Grand View Research (2026); Precedence Research (2026). Intermediate years interpolated at published CAGRs.")
    chart_log.append(("chart_15_global_colocation_tam.png", "Industry & Market Opportunity", "Grand View Research & Precedence Research (2026)"))

    # -------------------------------------------------------------------------
    # CHART 26: Debt Maturity Profile & Blended Borrowing Rates (Sep 30, 2026)
    # -------------------------------------------------------------------------
    mat_yrs = ["Q4'26", "2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034", "2035", "2036", "2043+"]
    mat_amt = [0.6, 1.1, 1.4, 3.0, 3.2, 3.3, 2.2, 2.8, 2.2, 0.8, 0.7, 1.7] # $B from Q3'26 IR Pres p.19 (total $23.0B incl. loans)
    mat_rt  = [2.9, 1.8, 2.0, 3.5, 2.9, 3.1, 3.5, 3.7, 3.9, 2.9, 5.8, 3.1] # % blended coupon
    fig, ax1 = plt.subplots(figsize=(9.2, 4.7))
    xm = np.arange(len(mat_yrs))
    bars = ax1.bar(xm, mat_amt, width=0.58, color=[ORANGE if y in ("2027","2028","2029","2030") else NAVY for y in mat_yrs], alpha=0.90, label="Debt Maturities ($B, Excl. Leases)")
    for i, b in enumerate(bars):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.08, f"${mat_amt[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax1.set_ylim(0, 4.2)
    ax1.set_ylabel("Principal Maturing ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))
    ax1.set_xticks(xm); ax1.set_xticklabels(mat_yrs, fontsize=8.8)
    ax2 = ax1.twinx()
    ax2.plot(xm, mat_rt, color=RED, marker="o", linewidth=2.0, label="Blended Maturity Rate (%)")
    ax2.axhline(5.45, color=GREY, linestyle="--", linewidth=1.3, label="Marginal Refi Cost (~5.45%)")
    ax2.set_ylim(0, 7.2)
    ax2.set_ylabel("Blended Coupon Rate (%)", fontsize=10, fontweight="bold", color=RED)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.set_title("Figure 26 — Senior Debt Maturity Wall ($8.7B in 2027–2030) vs. Marginal Refi Cost", fontsize=12.0, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_26_debt_maturity_profile.png", "Equinix Q3 2026 Form 10-Q Note 8 & Q3 2026 IR Presentation p.19 (as of Sep 30, 2026; pre-Nov EUR 2.5B notes).")
    chart_log.append(("chart_26_debt_maturity_profile.png", "Balance Sheet & Credit", "Q3 2026 10-Q Note 8 & IR Pres p.19"))

    # -------------------------------------------------------------------------
    # CHART 27: Gross Debt, Cash/STI & Net Leverage Trajectory (FY2022A-FY2031E)
    # -------------------------------------------------------------------------
    gdebt = [v / 1000 for v in row_vals(ws_bs, 44)]
    cashs = [v / 1000 for v in row_vals(ws_bs, 45)]
    nlev  = row_vals(ws_bs, 47)
    fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
    ax1.bar(x - 0.18, gdebt, width=0.36, color=NAVY, label="Total Gross Debt ($B)")
    ax1.bar(x + 0.18, cashs, width=0.36, color=TEAL, label="Cash & ST Investments ($B)")
    ax1.axvline(last_act_idx + 0.5, color=GREY, linestyle="--", linewidth=1.1)
    ax1.set_ylim(0, max(gdebt)*1.25)
    ax1.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax1.set_xticks(x); ax1.set_xticklabels(yrs, rotation=30, ha="right", fontsize=9)
    ax2 = ax1.twinx()
    ax2.plot(x, nlev, color=ORANGE, marker="o", linewidth=2.3, label="Net Debt / Adj. EBITDA (x)")
    for i in range(len(yrs)):
        ax2.text(x[i], nlev[i]+0.12, f"{nlev[i]:.1f}x", ha="center", fontsize=8.2, color=ORANGE, fontweight="bold")
    ax2.set_ylim(2.0, 5.5)
    ax2.set_ylabel("Net Leverage (x Adj. EBITDA)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
    ax1.set_title("Figure 27 — Balance Sheet Leverage Trajectory Through Peak AI CapEx Cycle", fontsize=12.2, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_27_net_leverage_trajectory.png", "EQIX Balance Sheet & Income Statement tabs (FY22A-FY25A filings; FY26E-FY31E [ASSUMPTION]).")
    chart_log.append(("chart_27_net_leverage_trajectory.png", "Balance Sheet & Credit", "Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 28: DCF Sensitivity 2-Way Heatmaps (Perpetuity + Exit Multiple, Float-Safe!)
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(66, 71)]
    g_vals    = [float(ws_dcf.cell(65, c).value) * 100 for c in range(3, 8)]
    perp_mat  = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(66, 71)], dtype=float)

    m_vals    = [float(ws_dcf.cell(74, c).value) for c in range(3, 8)]
    exit_mat  = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(75, 80)], dtype=float)

    df_perp = pd.DataFrame(perp_mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    df_exit = pd.DataFrame(exit_mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{m:.1f}x" for m in m_vals])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.8))
    sns.heatmap(df_perp, annot=True, fmt=".0f", cmap="RdYlGn", center=cur_px, linewidths=0.6, linecolor="white",
                cbar_kws={"label": "Implied $/sh"}, ax=ax1, annot_kws={"size": 9, "weight": "bold"})
    ax1.set_title("Perpetuity Growth (WACC × Terminal g)", fontsize=11, fontweight="bold", pad=8)
    ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax1.tick_params(axis="y", rotation=0)

    sns.heatmap(df_exit, annot=True, fmt=".0f", cmap="RdYlGn", center=cur_px, linewidths=0.6, linecolor="white",
                cbar_kws={"label": "Implied $/sh"}, ax=ax2, annot_kws={"size": 9, "weight": "bold"})
    ax2.set_title("Exit Multiple (WACC × FY31E EV/Adj. EBITDA)", fontsize=11, fontweight="bold", pad=8)
    ax2.set_xlabel("Exit EV / Adjusted EBITDA Multiple", fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("WACC", fontsize=9.5, fontweight="bold")
    ax2.tick_params(axis="y", rotation=0)

    fig.suptitle("Figure 28 — DCF Two-Way Sensitivity Analysis ($/Share, Centered on Current $985)", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "EQIX DCF Model (Section 4A & 4B live SUMPRODUCT sensitivity matrices) [ASSUMPTION].")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis / DCF", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall (Exit Multiple Method)
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["D46"].value) / 1000
    pv_tv   = float(ws_dcf["D50"].value) / 1000
    ev_tot  = float(ws_dcf["D51"].value) / 1000
    debt_b  = float(ws_dcf["D53"].value) / 1000
    nci_b   = float(ws_dcf["D54"].value) / 1000
    cash_b  = float(ws_dcf["D55"].value) / 1000
    jv_b    = float(ws_dcf["D56"].value) / 1000
    eq_tot  = float(ws_dcf["D57"].value) / 1000

    wf_lbls = ["PV Explicit\nUFCF", "PV Exit TV\n(21.0x)", "Implied\nEV", "Less:\nGross Debt", "Plus: Cash\n& ST Inv.", "Plus: Equity\nJVs (xScale)", "Implied\nEquity Val."]
    wf_vals = [pv_ufcf, pv_tv, ev_tot, debt_b + nci_b, cash_b, jv_b, eq_tot]
    bottoms = [0, pv_ufcf, 0, ev_tot + debt_b + nci_b, ev_tot + debt_b + nci_b, ev_tot + debt_b + nci_b + cash_b, 0]
    heights = [pv_ufcf, pv_tv, ev_tot, abs(debt_b + nci_b), cash_b, jv_b, eq_tot]
    colors  = [TEAL, BLUE, NAVY, RED, GREEN, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    xw = np.arange(len(wf_lbls))
    for i in range(len(wf_lbls)):
        ax.bar(xw[i], heights[i], bottom=bottoms[i], width=0.55, color=colors[i], alpha=0.90)
        top = bottoms[i] + heights[i]
        sign = "-" if wf_vals[i] < 0 else ("+" if i in (4, 5) else "")
        ax.text(xw[i], top + 2.2, f"{sign}${abs(wf_vals[i]):.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, ev_tot * 1.18)
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
    ax.set_title("Figure 29 — DCF Enterprise-to-Equity Value Bridge (Exit Multiple Base: $1,095/sh)", fontsize=12.2, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "EQIX DCF Model (Section 3 Equity Bridge; Q3'26 BS Debt, Cash/STI & Equity Method JVs) [ASSUMPTION].")
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis / DCF", "DCF tab"))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Comparison (P/FY26E AFFO & EV/FY26E Adj. EBITDA)
    # -------------------------------------------------------------------------
    p_rows = [6, 7, 8, 9, 10, 11, 19] # 6 peers + EQIX FY26E
    p_tkrs = [ws_comp.cell(r, 3).value for r in p_rows]
    p_affo = [float(ws_comp.cell(r, 15).value) for r in p_rows]
    p_ebit = [float(ws_comp.cell(r, 13).value) for r in p_rows]
    med_affo = float(ws_comp.cell(15, 15).value)
    med_ebit = float(ws_comp.cell(15, 13).value)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    xp = np.arange(len(p_tkrs))
    c_bars = [BLUE]*6 + [ORANGE]
    b1 = ax1.bar(xp, p_affo, width=0.58, color=c_bars, alpha=0.92)
    ax1.axhline(med_affo, color=RED, linestyle="--", linewidth=1.6, label=f"Peer Median: {med_affo:.1f}x")
    for i, b in enumerate(b1):
        ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.4, f"{p_affo[i]:.1f}x", ha="center", fontsize=8.8, fontweight="bold")
    ax1.set_ylim(0, max(p_affo)*1.20)
    ax1.set_xticks(xp); ax1.set_xticklabels(p_tkrs, fontsize=9.2, fontweight="bold")
    ax1.set_ylabel("Price / FY2026E AFFO (or Core FFO)", fontsize=9.5, fontweight="bold")
    ax1.set_title("P / FY2026E AFFO Multiples", fontsize=11, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    b2 = ax2.bar(xp, p_ebit, width=0.58, color=c_bars, alpha=0.92)
    ax2.axhline(med_ebit, color=RED, linestyle="--", linewidth=1.6, label=f"Peer Median: {med_ebit:.1f}x")
    for i, b in enumerate(b2):
        ax2.text(b.get_x()+b.get_width()/2, b.get_height()+0.4, f"{p_ebit[i]:.1f}x", ha="center", fontsize=8.8, fontweight="bold")
    ax2.set_ylim(0, max(p_ebit)*1.20)
    ax2.set_xticks(xp); ax2.set_xticklabels(p_tkrs, fontsize=9.2, fontweight="bold")
    ax2.set_ylabel("EV / FY2026E Adjusted EBITDA", fontsize=9.5, fontweight="bold")
    ax2.set_title("EV / FY2026E Adjusted EBITDA Multiples", fontsize=11, fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 31 — Digital Infrastructure REIT Peer Valuation Benchmarking (Nov 27, 2026)", fontsize=12.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (Nov 27, 2026) & Q3 2026 Company Guidance (DLR/PLD Core FFO; EQIX/IRM/AMT/CCI/SBAC AFFO).")
    chart_log.append(("chart_31_peer_multiples_comparison.png", "Valuation Analysis / Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 32: Valuation Football Field (Core Priority!)
    # -------------------------------------------------------------------------
    ff_rows = [12, 11, 10, 9, 8, 7] # bottom-to-top so primary REIT metrics sit at top
    ff_lbls = [
        "52-Week Trading Range\n(Ref. Only, 0% Wt)",
        "Precedent M&A 22x–26x\n(Cross-Check, 0% Wt)",
        "DCF — Perpetuity Growth\n(3.0%–3.5% g, 15% Wt)",
        "DCF — Exit Multiple\n(20x–22x FY31E, 25% Wt)",
        "Comps — EV / FY27E EBITDA\n(19.0x–23.0x, 25% Wt)",
        "Comps — P / FY27E AFFO\n(19.0x–24.0x, 35% Wt)",
    ]
    ff_lows  = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_bases = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    ff_highs = [float(ws_val.cell(r, 5).value) for r in ff_rows]
    ff_cols  = [LTGREY, GREY, ORANGE, TEAL, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    yf_pos = np.arange(len(ff_lbls))
    for i in range(len(ff_lbls)):
        lo, ba, hi = ff_lows[i], ff_bases[i], ff_highs[i]
        ax.barh(yf_pos[i], hi - lo, left=lo, height=0.52, color=ff_cols[i], alpha=0.88, edgecolor="#333333", linewidth=0.5)
        ax.plot(ba, yf_pos[i], marker="D", color="white", markeredgecolor="black", markersize=6, zorder=5)
        ax.text(lo - 12, yf_pos[i], f"${lo:,.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 12, yf_pos[i], f"${hi:,.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

    ax.axvline(cur_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price: ${cur_px:,.2f}")
    ax.axvline(tgt_px, color="black", linestyle="-", linewidth=2.0, label=f"12M Blended Target: ${tgt_px:,.0f} (HOLD)")
    ax.set_xlim(380, 1320)
    ax.set_yticks(yf_pos); ax.set_yticklabels(ff_lbls, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Implied Value per Diluted Share (USD)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 32 — Equinix (EQIX) Valuation Football Field Summary", fontsize=12.8, fontweight="bold", pad=12)
    ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=9.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    save_fig(fig, "chart_32_valuation_football_field.png", "EQIX Valuation Summary tab (Nov 28, 2026) [ASSUMPTION]. Diamonds denote base midpoint per methodology.")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Summary", "Valuation Summary tab"))

    # Write chart_index.txt & verify every PNG via Pillow
    index_lines = [
        "EQUINIX, INC. (NASDAQ: EQIX) — CHART INDEX (300 DPI PNGs)",
        "Generated: 2026-11-28 | Source Model: EQIX_Financial_Model_2026-11-28.xlsx",
        "=" * 78,
        f"Total Charts Generated: {len(chart_log)}",
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fn, sec, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fn
        im = Image.open(p)
        w, h = im.size
        kb = p.stat().st_size / 1024.0
        index_lines.append(f"{idx:2d}. {fn:48s} | {sec:32s} | {w}x{h}px ({kb:.0f} KB) | {src}")

    index_lines += [
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — NO FABRICATION):",
        "- chart_09 (Customer Cohort Retention): Equinix does not disclose annual customer cohort NRR curves in 10-K/10-Q (quarterly MRR churn 1.7% cited in prose).",
        "- chart_17 (Granular Market Share Pie): Global colocation is fragmented across 2,400+ providers without audited global share tables; TAM evolution shown in chart_15.",
        "- chart_23 (R&D Intensity): As a Data Center REIT, Equinix does not report a separate GAAP R&D line item on its Statement of Operations.",
        "- chart_35 (Street Target Distribution): Individual broker price targets omitted to avoid unsourced consensus tables; Yahoo Finance mean target ($1,234.88 across 32 analysts) noted in text.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(chart_log)} charts in {OUT_DIR}")

if __name__ == "__main__":
    main()
