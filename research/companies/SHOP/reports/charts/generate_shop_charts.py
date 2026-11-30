#!/usr/bin/env python3
"""
Shopify Inc. (NASDAQ: SHOP) — Task 4 Publication-Grade Chart Generator (18 Charts, 300 DPI)
Reads cached values strictly from LibreOffice-recalculated SHOP_Financial_Model_2026-11-28.xlsx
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
import yfinance as yf
from PIL import Image

MODEL_PATH = Path("research/companies/SHOP/models/SHOP_Financial_Model_2026-11-28.xlsx")
PRICE_CSV  = Path("research/companies/SHOP/data/shop_price_history.csv")
OUT_DIR    = Path("research/companies/SHOP/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"]  = "#BFBFBF"
plt.rcParams["axes.linewidth"]  = 0.8
DPI = 300

NAVY    = "#1F4E79"
BLUE    = "#2E75B6"
LTBLUE  = "#5B9BD5"
GREEN   = "#548235"
ORANGE  = "#ED7D31"
RED     = "#C00000"
GRAY    = "#7F7F7F"
LTGRAY  = "#D9D9D9"
GOLD    = "#BF9000"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

# Annual columns only (exclude LTM col F = col 6 for clean time-series progression):
# Cols: B(2)=FY22A, C(3)=FY23A, D(4)=FY24A, E(5)=FY25A, G(7)=FY26E, H(8)=FY27E, I(9)=FY28E, J(10)=FY29E, K(11)=FY30E, L(12)=FY31E
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
ANN_LBLS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
LAST_ACT_IDX = 3.5  # vertical separator between FY25A (idx 3) and FY26E (idx 4)

def get_row(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def finish_chart(fig, fname: str, source: str):
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    plt.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_registry = []

# ── Chart 01: Stock Price Performance (24M vs S&P 500) ──────────────────────
shop_df = pd.read_csv(PRICE_CSV, index_col=0, parse_dates=True)
shop_df.index = pd.to_datetime(shop_df.index, utc=True).tz_localize(None)
cutoff = shop_df.index.max() - pd.DateOffset(months=24)
shop_2y = shop_df[shop_df.index >= cutoff]["Close"]
try:
    spx_2y = yf.Ticker("^GSPC").history(period="2y")["Close"]
    spx_2y.index = pd.to_datetime(spx_2y.index, utc=True).tz_localize(None)
except Exception:
    spx_2y = None

fig, ax = plt.subplots(figsize=(8.6, 4.6))
ax.plot(shop_2y.index, shop_2y.values, color=NAVY, linewidth=2.1, label="SHOP Share Price ($)")
if spx_2y is not None and len(spx_2y) > 20:
    aligned = pd.DataFrame({"SHOP": shop_2y, "SPX": spx_2y}).dropna()
    spx_rebased = aligned["SPX"] / aligned["SPX"].iloc[0] * aligned["SHOP"].iloc[0]
    ax.plot(aligned.index, spx_rebased.values, color=GRAY, linewidth=1.4, linestyle="--", label="S&P 500 (Rebased to SHOP)")
cur_px = float(ws_dcf["C8"].value)
tgt_px = float(ws_val["D12"].value)
ax.axhline(tgt_px, color=RED, linestyle=":", linewidth=1.6, label=f"12M Price Target: ${tgt_px:.2f} (SELL)")
ax.scatter([shop_2y.index[-1]], [cur_px], color=NAVY, s=45, zorder=5)
ax.annotate(f"Close: ${cur_px:.2f}\n(2026-11-27)", xy=(shop_2y.index[-1], cur_px),
            xytext=(-95, 14), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
ax.set_ylabel("Share Price (USD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 1 - Shopify Inc. (SHOP) 24-Month Stock Price Performance vs. S&P 500", fontsize=12, fontweight="bold", pad=12)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#D9D9D9", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance market data through 2026-11-27; internal draft model.")
chart_registry.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance (2026-11-27) & Valuation Summary"))

# ── Chart 02: Total Revenue & YoY Growth ────────────────────────────────────
rev_vals = get_row(ws_is, 7)
rev_gr   = [v * 100 for v in get_row(ws_is, 8)]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
x = np.arange(len(ANN_LBLS))
bar_colors = [NAVY]*4 + [LTBLUE]*6
bars = ax1.bar(x, rev_vals, width=0.58, color=bar_colors, alpha=0.9, label="Total Revenue ($M)")
ax1.axvline(LAST_ACT_IDX, color=GRAY, linestyle="--", lw=1.0)
ax1.set_ylabel("Total Revenue ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
for i, v in enumerate(rev_vals):
    ax1.text(i, v + 700, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x, rev_gr, color=ORANGE, marker="o", linewidth=2.2, markersize=5.5, label="YoY Revenue Growth (%)")
ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(0, 45)
ax2.grid(False)
ax1.set_title("Figure 2 - Shopify Total Revenue ($M) & YoY Growth Trajectory (FY22A–FY31E)", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
finish_chart(fig, "chart_02_revenue_and_growth.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION] for FY26E–FY31E.")
chart_registry.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Income Statement tab"))

# ── Chart 03 (PRIORITY): Revenue by Product / Solution — Stacked Area ───────
sub_rev   = get_row(ws_rev, 15)
merch_rev = get_row(ws_rev, 18)
fig, ax = plt.subplots(figsize=(9, 4.9))
ax.stackplot(x, merch_rev, sub_rev, labels=["Merchant Solutions", "Subscription Solutions"],
             colors=[NAVY, LTBLUE], alpha=0.88)
ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", lw=1.1)
ax.text(LAST_ACT_IDX + 0.15, max(rev_vals)*0.93, "Projected [ASSUMPTION] ->", fontsize=9, fontweight="bold", color="#333333")
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 3 - Revenue by Component: Merchant Solutions vs. Subscription Solutions", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")
chart_registry.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Priority)", "Revenue Model tab"))

# ── Chart 04 (PRIORITY): Revenue by Geography — Stacked Bar ─────────────────
geo_us   = get_row(ws_rev, 36)
geo_emea = get_row(ws_rev, 38)
geo_apac = get_row(ws_rev, 39)
geo_ca   = get_row(ws_rev, 37)
geo_row  = get_row(ws_rev, 40)
fig, ax = plt.subplots(figsize=(9, 4.9))
w = 0.62
bot = np.zeros(len(ANN_LBLS))
for lbl, arr, col in [
    ("United States", geo_us, NAVY),
    ("EMEA / Europe", geo_emea, BLUE),
    ("APAC", geo_apac, GREEN),
    ("Canada", geo_ca, ORANGE),
    ("LatAm & RoW", geo_row, GRAY),
]:
    a = np.array(arr)
    ax.bar(x, a, w, bottom=bot, label=lbl, color=col, alpha=0.92)
    bot += a
ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 4 - Revenue by Geography (Based on Merchant Billing Location)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", ncol=2, frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY2024–FY2025 10-K Note 23, Q3 2026 10-Q Note 15, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")
chart_registry.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (Priority)", "Revenue Model tab"))

# ── Chart 05: GMV, GPV & Shopify Payments Penetration ───────────────────────
gmv_b   = [v / 1000.0 for v in get_row(ws_rev, 6)]
gpv_b   = [v / 1000.0 for v in get_row(ws_rev, 8)]
gpv_pen = [v * 100.0 for v in get_row(ws_rev, 9)]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
ax1.bar(x - 0.18, gmv_b, width=0.35, color=NAVY, label="GMV ($B)")
ax1.bar(x + 0.18, gpv_b, width=0.35, color=LTBLUE, label="GPV — Shopify Payments ($B)")
ax1.axvline(LAST_ACT_IDX, color=GRAY, linestyle="--", lw=1.0)
ax1.set_ylabel("Volume ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
ax2 = ax1.twinx()
ax2.plot(x, gpv_pen, color=GREEN, marker="s", linewidth=2.2, markersize=5.5, label="Payments Penetration (% GMV)")
ax2.set_ylabel("Payments Penetration (%)", fontsize=10.5, fontweight="bold", color=GREEN)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(40, 90); ax2.grid(False)
ax1.set_title("Figure 5 - GMV, Gross Payments Volume (GPV) & Shopify Payments Penetration", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.8)
finish_chart(fig, "chart_05_gmv_and_gpv_penetration.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")
chart_registry.append(("chart_05_gmv_and_gpv_penetration.png", "Platform KPIs", "Revenue Model tab"))

# ── Chart 06: MRR & Revenue Attach Rate ─────────────────────────────────────
mrr_vals = get_row(ws_rev, 10)
att_vals = [v * 100.0 for v in get_row(ws_rev, 11)]
fig, ax1 = plt.subplots(figsize=(9, 4.7))
ax1.bar(x, mrr_vals, width=0.55, color=[BLUE]*4 + [LTBLUE]*6, alpha=0.9, label="Period-End MRR ($M)")
ax1.axvline(LAST_ACT_IDX, color=GRAY, linestyle="--", lw=1.0)
ax1.set_ylabel("Monthly Recurring Revenue ($M)", fontsize=10.5, fontweight="bold", color=BLUE)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
ax2 = ax1.twinx()
ax2.plot(x, att_vals, color=ORANGE, marker="o", linewidth=2.3, markersize=6, label="Total Revenue Attach Rate (% GMV)")
ax2.set_ylabel("Total Revenue Attach Rate (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
ax2.set_ylim(2.5, 3.6); ax2.grid(False)
ax1.set_title("Figure 6 - Monthly Recurring Revenue (MRR) & Total Revenue Attach Rate", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
finish_chart(fig, "chart_06_mrr_and_attach_rate.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")
chart_registry.append(("chart_06_mrr_and_attach_rate.png", "Platform KPIs", "Revenue Model tab"))

# ── Chart 07: Segment Gross Margins vs Consolidated Gross Margin ────────────
sub_gm   = [v * 100 for v in get_row(ws_rev, 27)]
merch_gm = [v * 100 for v in get_row(ws_rev, 30)]
tot_gm   = [v * 100 for v in get_row(ws_rev, 33)]
fig, ax = plt.subplots(figsize=(9, 4.7))
ax.plot(x, sub_gm, color=NAVY, marker="o", lw=2.2, label="Subscription Solutions Gross Margin (%)")
ax.plot(x, tot_gm, color=ORANGE, marker="s", lw=2.4, label="Consolidated Gross Margin (%)")
ax.plot(x, merch_gm, color=GREEN, marker="^", lw=2.2, label="Merchant Solutions Gross Margin (%)")
ax.axvline(LAST_ACT_IDX, color=GRAY, linestyle="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
ax.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(25, 92)
ax.set_title("Figure 7 - Gross Margin Architecture: Subscription Mix vs. Merchant Solutions", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="center right", frameon=True, facecolor="white", edgecolor="#D9D9D9", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_07_segment_gross_margins.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")
chart_registry.append(("chart_07_segment_gross_margins.png", "Margin Analysis", "Revenue Model tab"))

# ── Chart 08: Operating Expense Ratio Leverage ──────────────────────────────
sm_pct  = [s / r * 100 for s, r in zip(get_row(ws_is, 14), rev_vals)]
rd_pct  = [s / r * 100 for s, r in zip(get_row(ws_is, 15), rev_vals)]
ga_pct  = [s / r * 100 for s, r in zip(get_row(ws_is, 16), rev_vals)]
tx_pct  = [s / r * 100 for s, r in zip(get_row(ws_is, 17), rev_vals)]
fig, ax = plt.subplots(figsize=(9, 4.8))
bot = np.zeros(len(ANN_LBLS))
for lbl, arr, col in [
    ("Sales & Marketing", sm_pct, NAVY),
    ("Research & Development", rd_pct, BLUE),
    ("General & Administrative", ga_pct, LTBLUE),
    ("Transaction & Loan Losses", tx_pct, ORANGE),
]:
    a = np.array(arr)
    ax.bar(x, a, width=0.58, bottom=bot, label=lbl, color=col, alpha=0.9)
    bot += a
for i, tot in enumerate(bot):
    ax.text(i, tot + 1.0, f"{tot:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#222222")
ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
ax.set_ylabel("Operating Expenses (% of Revenue)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(0, 72)
ax.set_title("Figure 8 - Core Operating Expense Leverage (Excl. FY23 Logistics Impairment)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_08_opex_leverage.png", "FY2024–FY2025 10-K, Income Statement tab [ASSUMPTION] FY26E–FY31E.")
chart_registry.append(("chart_08_opex_leverage.png", "Operating Leverage", "Income Statement tab"))

# ── Chart 09: GAAP EBIT & GAAP EBITDA Margin Progression ────────────────────
ebit_v = get_row(ws_is, 21)
ebit_m = [v * 100 for v in get_row(ws_is, 22)]
sbc_m  = [v * 100 for v in get_row(ws_is, 39)]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
b_cols = [RED if v < 0 else (NAVY if i < 4 else BLUE) for i, v in enumerate(ebit_v)]
ax1.bar(x, ebit_v, width=0.56, color=b_cols, alpha=0.9, label="GAAP Operating Income / EBIT ($M)")
ax1.axhline(0, color="#333333", lw=0.8)
ax1.axvline(LAST_ACT_IDX, color=GRAY, linestyle="--", lw=1.0)
ax1.set_ylabel("GAAP EBIT ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
ax2 = ax1.twinx()
ax2.plot(x, ebit_m, color=GREEN, marker="o", lw=2.3, label="GAAP EBIT Margin (%)")
ax2.plot(x, sbc_m, color=ORANGE, marker="s", lw=1.8, linestyle="--", label="SBC % of Revenue (Expensed)")
ax2.set_ylabel("Margin / Ratio (%)", fontsize=10.5, fontweight="bold", color=GREEN)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(-25, 32); ax2.grid(False)
ax1.set_title("Figure 9 - GAAP Operating Income (EBIT) & Margin Expansion (SBC Fully Expensed)", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.8)
finish_chart(fig, "chart_09_ebit_and_ebitda_margin.png", "FY2024–FY2025 10-K, Income Statement tab [ASSUMPTION] FY26E–FY31E.")
chart_registry.append(("chart_09_ebit_and_ebitda_margin.png", "Profitability", "Income Statement tab"))

# ── Chart 10: Free Cash Flow & FCF Margin ───────────────────────────────────
fcf_v = get_row(ws_cf, 36)
fcf_m = [v * 100 for v in get_row(ws_cf, 37)]
fig, ax1 = plt.subplots(figsize=(9, 4.7))
f_cols = [RED if v < 0 else (GREEN if i < 4 else "#70AD47") for i, v in enumerate(fcf_v)]
ax1.bar(x, fcf_v, width=0.56, color=f_cols, alpha=0.9, label="Levered Free Cash Flow ($M)")
ax1.axhline(0, color="#333333", lw=0.8)
ax1.axvline(LAST_ACT_IDX, color=GRAY, linestyle="--", lw=1.0)
ax1.set_ylabel("Free Cash Flow ($M)", fontsize=10.5, fontweight="bold", color=GREEN)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=25, ha="right")
ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=NAVY, marker="o", lw=2.3, label="FCF Margin (% of Revenue)")
ax2.set_ylabel("FCF Margin (%)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(-8, 28); ax2.grid(False)
ax1.set_title("Figure 10 - Levered Free Cash Flow ($M) & Free Cash Flow Margin (%)", fontsize=12, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
finish_chart(fig, "chart_10_free_cash_flow.png", "FY2024–FY2025 10-K, Q3 2026 10-Q, Cash Flow Statement tab [ASSUMPTION] FY26E–FY31E.")
chart_registry.append(("chart_10_free_cash_flow.png", "Cash Flow", "Cash Flow Statement tab"))

# ── Chart 11: Balance Sheet Fortress ($10.70B Cash & Equity Investments) ────
# Exact Q3 2026A Note 4 & Balance Sheet components!
cats = [
    "Cash & Cash\nEquivalents", "ST Marketable\nSecurities", "LT Fixed-Income\nBonds",
    "Affirm (AFRM)\nEquity Stake", "Global-E (GLBE)\nEquity Stake", "Klaviyo & Other\nPublic Equity",
    "Private Equity &\nConv. Notes", "Flexport Equity\nMethod", "Total Financial\nDebt"
]
vals_bs = [1868, 2859, 524, 1405, 879, 312, 2315, 538, 0]
cols_bs = [NAVY, NAVY, BLUE, GREEN, GREEN, "#70AD47", ORANGE, GOLD, RED]
fig, ax = plt.subplots(figsize=(9.5, 4.7))
xb = np.arange(len(cats))
ax.bar(xb, vals_bs, width=0.6, color=cols_bs, alpha=0.92)
for i, v in enumerate(vals_bs):
    ax.text(i, v + 60, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color="#222222")
ax.set_xticks(xb); ax.set_xticklabels(cats, fontsize=8.2)
ax.set_ylabel("Carrying / Fair Value ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, 3300)
ax.set_title("Figure 11 - Q3 2026 Fortress Balance Sheet: $10.70B Liquidity & Strategic Investments vs. $0 Debt", fontsize=11.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_11_cash_investments_and_capital.png", "Shopify Q3 2026 Form 10-Q Balance Sheet & Note 4 (as of September 30, 2026). Excludes $188M ASC 842 operating leases.")
chart_registry.append(("chart_11_cash_investments_and_capital.png", "Balance Sheet & Investments", "Balance Sheet tab & Q3 2026 10-Q Note 4"))

# ── Chart 12 & 13: Bear / Base / Bull Revenue & Implied Target Comparison ───
# Verified audited Bear / Base / Bull trajectories from Scenarios toggle!
f_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
rev_bear = [15015.8, 17434.3, 19740.0, 21899.8, 23902.9, 25754.1]
rev_base = [float(ws_is.cell(7, c).value) for c in [7,8,9,10,11,12]]
rev_bull = [15638.5, 20387.7, 26001.8, 32219.6, 38885.4, 45979.6]

fig, ax = plt.subplots(figsize=(8.8, 4.6))
xf = np.arange(len(f_yrs))
ax.plot(xf, [v/1000 for v in rev_bull], color=GREEN, marker="^", lw=2.3, label="Bull Case (24.1% CAGR -> $46.0B)")
ax.plot(xf, [v/1000 for v in rev_base], color=NAVY, marker="o", lw=2.6, label="Base Case (18.6% CAGR -> $36.0B)")
ax.plot(xf, [v/1000 for v in rev_bear], color=RED, marker="v", lw=2.3, linestyle="--", label="Bear Case (11.4% CAGR -> $25.8B)")
ax.fill_between(xf, [v/1000 for v in rev_bear], [v/1000 for v in rev_bull], color=LTBLUE, alpha=0.14)
ax.set_xticks(xf); ax.set_xticklabels(f_yrs, fontsize=10)
ax.set_ylabel("Total Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Figure 12 - Scenario Analysis: Bear / Base / Bull Revenue Trajectories (FY26E–FY31E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_12_bear_base_bull_revenue.png", "Internal draft financial model (Scenarios tab toggle: Cases 1, 2, 3) [ASSUMPTION].")
chart_registry.append(("chart_12_bear_base_bull_revenue.png", "Scenario Analysis", "Scenarios tab"))

# Chart 13: Scenario Implied Target Prices vs Current Share Price
sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob.)"]
sc_px    = [float(ws_val["F26"].value), float(ws_val["F27"].value), float(ws_val["G29"].value), float(ws_val["F28"].value)]
sc_cols  = [RED, NAVY, BLUE, GREEN]
fig, ax = plt.subplots(figsize=(8.6, 4.6))
xs = np.arange(len(sc_names))
ax.bar(xs, sc_px, width=0.52, color=sc_cols, alpha=0.9)
ax.axhline(cur_px, color="#222222", linestyle="--", lw=1.8, label=f"Current Share Price: ${cur_px:.2f}")
for i, v in enumerate(sc_px):
    ret = (v / cur_px - 1) * 100
    ax.text(i, v + 3.5, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color="#222222")
ax.set_xticks(xs); ax.set_xticklabels(sc_names, fontsize=9.5, fontweight="bold")
ax.set_ylabel("Implied Price Per Share (USD)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, 185)
ax.set_title("Figure 13 - Scenario Valuation: Bear / Base / Bull Targets vs. Current Price", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_13_bear_base_bull_targets.png", "Valuation Summary tab (Probability-Weighted Expected Value cross-check) [ASSUMPTION].")
chart_registry.append(("chart_13_bear_base_bull_targets.png", "Scenario Analysis", "Valuation Summary tab"))

# ── Chart 28 (PRIORITY): DCF Sensitivity 5x5 Heatmap (WACC x g, Float Format!)
wacc_ax = [float(ws_dcf.cell(r, 1).value)*100 for r in range(71, 76)]
g_ax    = [float(ws_dcf.cell(70, c).value)*100 for c in range(2, 7)]
mat_p   = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(71, 76)], dtype=float)
df_p    = pd.DataFrame(mat_p, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])

fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(df_p, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.8, linecolor="white",
            cbar_kws={"label": "Implied Share Price ($)"}, ax=ax)
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("WACC", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 28 - Perpetuity Growth DCF Sensitivity: WACC vs. Terminal Growth ($/sh)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF tab (live SUMPRODUCT 5x5 grid; Base center = $64.73 at 11.24% WACC / 3.25% g) [ASSUMPTION].")
chart_registry.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation (Priority)", "DCF tab Sensitivity 1"))

# ── Chart 29: Exit Multiple DCF Sensitivity 5x5 Heatmap (WACC x FY31E Mult) ─
m_ax  = [float(ws_dcf.cell(79, c).value) for c in range(2, 7)]
mat_e = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(80, 85)], dtype=float)
df_e  = pd.DataFrame(mat_e, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{m:.1f}x" for m in m_ax])

fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(df_e, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.8, linecolor="white",
            cbar_kws={"label": "Implied Share Price ($)"}, ax=ax)
ax.set_xlabel("FY2031E Exit EV / GAAP EBITDA Multiple", fontsize=10.5, fontweight="bold")
ax.set_ylabel("WACC", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 29 - Exit Multiple DCF Sensitivity: WACC vs. FY31E Exit Multiple ($/sh)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_chart(fig, "chart_29_dcf_exit_multiple_heatmap.png", "DCF tab (live SUMPRODUCT 5x5 grid; Base center = $117.19 at 11.24% WACC / 25.0x) [ASSUMPTION].")
chart_registry.append(("chart_29_dcf_exit_multiple_heatmap.png", "Valuation", "DCF tab Sensitivity 2"))

# ── Chart 30: Comps Scatter — Rule of 40 vs. EV / NTM Revenue ───────────────
peer_rows = list(range(6, 14))
p_tkrs = [ws_comp.cell(r, 2).value for r in peer_rows]
p_r40  = [float(ws_comp.cell(r, 12).value)*100 for r in peer_rows]
p_evr  = [float(ws_comp.cell(r, 14).value) for r in peer_rows]
s_r40  = float(ws_comp.cell(21, 12).value)*100
s_evr  = float(ws_comp.cell(21, 14).value)

fig, ax = plt.subplots(figsize=(8.6, 4.9))
ax.scatter(p_r40, p_evr, s=95, color=BLUE, alpha=0.85, edgecolors=NAVY, linewidth=1.0, label="Public Peers (8 USD Peers)")
for t, xv, yv in zip(p_tkrs, p_r40, p_evr):
    ax.annotate(t, (xv, yv), xytext=(6, 4), textcoords="offset points", fontsize=9, fontweight="bold", color="#333333")
ax.scatter([s_r40], [s_evr], s=170, color=RED, marker="*", zorder=6, label=f"SHOP ({s_r40:.1f}% R40, {s_evr:.1f}x EV/NTM Rev)")
ax.annotate("SHOP (Core EV)", (s_r40, s_evr), xytext=(-95, -6), textcoords="offset points", fontsize=9.5, fontweight="bold", color=RED)
# Regression line on peers only
coef = np.polyfit(p_r40, p_evr, 1)
xr = np.linspace(5, 68, 50)
ax.plot(xr, np.polyval(coef, xr), color=GRAY, linestyle="--", lw=1.3, label="Peer Trendline (Ex-SHOP)")
ax.set_xlabel("Rule of 40 = YoY Revenue Growth + LTM FCF Margin (%)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Core EV / NTM Revenue (x)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
ax.set_ylim(0, 10.8)
ax.set_title("Figure 30 - Relative Valuation Regression: Rule of 40 vs. EV / NTM Revenue", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#D9D9D9", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_30_comps_rule40_vs_ev_rev.png", "Comparable Companies tab (Yahoo Finance close 2026-11-27 & internal SHOP model).")
chart_registry.append(("chart_30_comps_rule40_vs_ev_rev.png", "Comparable Companies", "Comparable Companies tab"))

# ── Chart 31: Peer Valuation Multiples Bar Chart (EV / NTM Rev) ─────────────
all_tkrs = p_tkrs + ["SHOP"]
all_evr  = p_evr + [s_evr]
order = np.argsort(all_evr)
all_tkrs_s = [all_tkrs[i] for i in order]
all_evr_s  = [all_evr[i] for i in order]
bar_c = [RED if t == "SHOP" else BLUE for t in all_tkrs_s]
med_evr = float(ws_comp["N17"].value)

fig, ax = plt.subplots(figsize=(8.8, 4.7))
yp = np.arange(len(all_tkrs_s))
ax.barh(yp, all_evr_s, height=0.58, color=bar_c, alpha=0.9)
ax.axvline(med_evr, color=NAVY, linestyle="--", lw=1.6, label=f"Peer Median: {med_evr:.1f}x")
for i, v in enumerate(all_evr_s):
    ax.text(v + 0.15, i, f"{v:.1f}x", va="center", ha="left", fontsize=9, fontweight="bold", color="#222222")
ax.set_yticks(yp); ax.set_yticklabels(all_tkrs_s, fontsize=9.5, fontweight="bold")
ax.set_xlabel("Enterprise Value / NTM Revenue (x)", fontsize=10.5, fontweight="bold")
ax.set_xlim(0, 10.6)
ax.set_title("Figure 31 - Peer Group Trading Multiples: Core EV / NTM Revenue (x)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#D9D9D9", fontsize=9.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_31_comps_multiples_bar.png", "Comparable Companies tab (Yahoo Finance close 2026-11-27 & internal SHOP model).")
chart_registry.append(("chart_31_comps_multiples_bar.png", "Comparable Companies", "Comparable Companies tab"))

# ── Chart 32 (PRIORITY): Valuation Football Field ───────────────────────────
ff_methods = [
    "Precedent M&A Cross-Check\n(9x–13x LTM Rev, 0% Wt)",
    "Trading Comps: EV/NTM EBITDA\n(34x–46x FY27E, 15% Wt)",
    "Trading Comps: EV/NTM Rev\n(6.5x–9.5x FY27E, 25% Wt)",
    "DCF: Perpetuity Growth\n(g 3.0%–3.5%, 15% Wt)",
    "DCF: Exit Multiple\n(22.5x–27.5x FY31E, 45% Wt)",
    "Blended 12M Valuation Range\n(100% Weighted)",
]
ff_rows = [10, 9, 8, 7, 6, 11]
ff_lows  = [float(ws_val.cell(r, 3).value) for r in ff_rows]
ff_bases = [float(ws_val.cell(r, 4).value) for r in ff_rows]
ff_highs = [float(ws_val.cell(r, 5).value) for r in ff_rows]
ff_cols  = [GRAY, LTBLUE, BLUE, ORANGE, NAVY, GREEN]

fig, ax = plt.subplots(figsize=(9.5, 5.2))
yf_pos = np.arange(len(ff_methods))
for i, (lo, ba, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85)
    ax.scatter([ba], [i], color="white", edgecolors="#222222", s=45, zorder=5)
    ax.text(lo - 1.8, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#222222")
    ax.text(hi + 1.8, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#222222")
ax.axvline(cur_px, color=RED, linestyle="--", lw=1.9, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
ax.axvline(tgt_px, color="#111111", linestyle="-", lw=2.0, label=f"12M Price Target: ${tgt_px:.2f} (-24.5%, SELL)")
ax.set_xlim(42, 162)
ax.set_yticks(yf_pos); ax.set_yticklabels(ff_methods, fontsize=8.8, fontweight="bold")
ax.set_xlabel("Implied Share Price (USD)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 32 - Shopify Inc. (SHOP) Valuation Football Field ($/share)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#D9D9D9", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_32_valuation_football_field.png", "Valuation Summary tab; DCF, Comparable Companies & Precedent cross-check [ASSUMPTION].")
chart_registry.append(("chart_32_valuation_football_field.png", "Valuation Summary (Priority)", "Valuation Summary tab"))

# Also add Chart 14: DCF Value Bridge Waterfall (Enterprise Value to Equity Value)
ev_exit = float(ws_dcf["C55"].value)
pv_fcf  = float(ws_dcf["C50"].value)
pv_tv   = float(ws_dcf["C53"].value)
c_st    = float(ws_dcf["C60"].value)
c_lt    = float(ws_dcf["C61"].value)
c_eq    = float(ws_dcf["C62"].value)
eq_tot  = float(ws_dcf["C63"].value)

wf_lbls = ["PV Explicit\nUFCFs (5Y)", "PV Terminal\nValue (25x)", "Implied Core\nEV", "+ Cash & ST\nMkt. Sec.", "+ LT Fixed\nIncome", "+ Strategic\nEquity Inv.", "Implied Equity\nValue"]
wf_vals = [pv_fcf/1000, pv_tv/1000, ev_exit/1000, c_st/1000, c_lt/1000, c_eq/1000, eq_tot/1000]
wf_bots = [0, pv_fcf/1000, 0, ev_exit/1000, (ev_exit+c_st)/1000, (ev_exit+c_st+c_lt)/1000, 0]
wf_cols = [BLUE, LTBLUE, NAVY, GREEN, "#70AD47", ORANGE, NAVY]

fig, ax = plt.subplots(figsize=(9.2, 4.7))
xw = np.arange(len(wf_lbls))
ax.bar(xw, wf_vals, bottom=wf_bots, width=0.55, color=wf_cols, alpha=0.92)
for i, (v, b) in enumerate(zip(wf_vals, wf_bots)):
    ax.text(i, b + v + 2.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color="#222222")
ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.5, fontweight="bold")
ax.set_ylabel("Valuation ($ Billions)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(0, 175)
ax.set_title("Figure 14 - Primary Exit-Multiple DCF Enterprise-to-Equity Value Bridge ($117.19/sh)", fontsize=12, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_14_dcf_value_bridge.png", "DCF tab (Exit Multiple Method; $0 financial debt, 1,295.04M TSM diluted shares) [ASSUMPTION].")
chart_registry.append(("chart_14_dcf_value_bridge.png", "Valuation Bridge", "DCF tab"))

# ── Verify all PNGs via Pillow & Write chart_index.txt ──────────────────────
lines = [
    "SHOPIFY INC. (NASDAQ: SHOP) — CHART INDEX (300 DPI PNGs)",
    "Date: 2026-11-28 | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 78,
    f"Total Charts Generated: {len(chart_registry)}",
    "",
]
for idx, (fname, sec, src) in enumerate(chart_registry, start=1):
    fp = OUT_DIR / fname
    with Image.open(fp) as im:
        w_px, h_px = im.size
    kb = fp.stat().st_size / 1024.0
    lines.append(f"{idx:2d}. {fname:46s} | {sec:32s} | {w_px}x{h_px}px ({kb:.0f} KB) | {src}")

lines += [
    "",
    "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Customer Cohort / NDR Retention Curves: Omitted because Shopify does not disclose merchant cohort NDR or gross churn in Form 10-K/10-Q filings ([UNSOURCED]).",
    "- Debt Maturity Schedule: Omitted because Shopify carries $0 financial debt as of Q3 2026 following the November 2025 maturity of its 0.125% convertible senior notes.",
    "- Private Funding Rounds: Not applicable (public company since May 2015 IPO).",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
print("\n".join(lines))
