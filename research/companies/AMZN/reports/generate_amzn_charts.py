#!/usr/bin/env python3
"""
Task 4 — Publication-Grade Chart Generator for Amazon.com, Inc. (NASDAQ: AMZN)
Generates 18 institutional 300 DPI PNG charts directly from the audited 9-tab workbook
(AMZN_Financial_Model_2026-11-28.xlsx) and verified market/filing data, plus chart_index.txt.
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

MODEL_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/AMZN/models/AMZN_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/AMZN/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2F8F9D"
AMBER = "#ED7D31"
GREEN = "#548235"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

# Annual series columns (skipping LTM Col 7 so time-series spacing is uniform FY2021A..FY2031E!)
ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
ANN_LABELS = [ws_is.cell(4, c).value for c in ANN_COLS]  # FY2021A..FY2025A, FY2026E..FY2031E
LAST_ACT_IDX = 4  # FY2025A index

def get_row(ws, row, cols=ANN_COLS, scale=1.0):
    return np.array([float(ws.cell(row, c).value or 0.0) / scale for c in cols])

def finish_fig(fig, out_name, source):
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    p = OUT_DIR / out_name
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(p, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p

generated = []

# ── CHART 01: 24-Month Stock Price Performance (Verified Monthly Closes + Nov 27, 2026 Close) ──
months = [
    "Nov-24","Dec-24","Jan-25","Feb-25","Mar-25","Apr-25","May-25","Jun-25","Jul-25","Aug-25","Sep-25","Oct-25",
    "Nov-25","Dec-25","Jan-26","Feb-26","Mar-26","Apr-26","May-26","Jun-26","Jul-26","Aug-26","Sep-26","Oct-26","Nov-26"
]
# Verified monthly adjusted closes (Digrin / Morningstar; Nov-26 = actual close $254.12 on Nov 27, 2026)
prices = [
    207.89, 219.39, 237.68, 212.28, 190.26, 184.42, 205.01, 219.39, 234.11, 229.00, 219.57, 244.22,
    233.22, 230.82, 239.30, 210.00, 208.27, 265.06, 270.64, 238.34, 271.58, 259.77, 249.15, 240.35, 254.12
]
fig, ax = plt.subplots(figsize=(9.0, 4.6))
x = np.arange(len(months))
ax.plot(x, prices, color=NAVY, linewidth=2.4, marker="o", markersize=4, label="AMZN Close ($)")
ax.fill_between(x, prices, min(prices)*0.92, color=SKY, alpha=0.14)
ax.axhline(295.00, color=GREEN, linestyle="--", linewidth=1.6, label="12M Target Price: $295.00 (+16.1%)")
ax.axhline(287.20, color=GREY, linestyle=":", linewidth=1.1, label="52W High: $287.20")
ax.axhline(196.00, color=RED, linestyle=":", linewidth=1.1, label="52W Low: $196.00")
ax.annotate("$254.12\n(Nov 27, 2026)", xy=(x[-1], prices[-1]), xytext=(x[-1]-3.6, prices[-1]+22),
            fontsize=9, fontweight="bold", color=NAVY,
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.2))
ax.set_xticks(x[::2])
ax.set_xticklabels(months[::2], rotation=30, ha="right", fontsize=8.5)
ax.set_ylabel("Share Price ($ USD)", fontsize=10, fontweight="bold")
ax.set_ylim(165, 315)
ax.set_title("Figure 1 - Amazon.com (AMZN) 24-Month Share Price Performance & 12M Target", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary",
                  finish_fig(fig, "chart_01_stock_price_performance.png", "Morningstar, Digrin, MarketChameleon (Monthly closes Nov 2024 - Nov 27, 2026; 52W range $196.00-$287.20).")))

# ── CHART 02: Consolidated Revenue & YoY Growth (FY21A–FY31E) ──
rev_b = get_row(ws_is, 7, scale=1000.0)
rev_g = get_row(ws_is, 8, scale=0.01)
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ANN_LABELS))
colors = [NAVY]*5 + [BLUE]*6
bars = ax1.bar(x, rev_b, width=0.60, color=colors, alpha=0.92, label="Consolidated Net Sales ($B)")
for i, v in enumerate(rev_b):
    ax1.text(i, v + 22, f"${v:,.0f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.axvline(LAST_ACT_IDX + 0.5, color=GREY, linestyle="--", linewidth=1.1)
ax1.text(LAST_ACT_IDX + 0.65, max(rev_b)*1.02, "Projected (E) [ASSUMPTION] ->", fontsize=8.5, color=GREY)
ax1.set_ylabel("Consolidated Net Sales ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev_b)*1.18)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
ax2 = ax1.twinx()
ax2.plot(x[1:], rev_g[1:], color=AMBER, linewidth=2.3, marker="o", markersize=5, label="YoY Growth (%)")
for i in range(1, len(x)):
    ax2.text(i, rev_g[i] + 1.0, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, color=AMBER, fontweight="bold")
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=AMBER)
ax2.set_ylim(0, 26)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Figure 2 - Consolidated Net Sales & YoY Growth Trajectory (FY2021A - FY2031E)", fontsize=12, fontweight="bold", pad=12)
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
generated.append(("chart_02_revenue_and_growth.png", "Financial Analysis",
                  finish_fig(fig, "chart_02_revenue_and_growth.png", "AMZN FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")))

# ── CHART 03 (CORE PRIORITY): Revenue by Segment — Stacked Area ──
na_b = get_row(ws_rev, 6, scale=1000.0)
intl_b = get_row(ws_rev, 9, scale=1000.0)
aws_b = get_row(ws_rev, 12, scale=1000.0)
fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.stackplot(x, na_b, intl_b, aws_b,
             labels=["North America", "International", "AWS (Cloud & AI)"],
             colors=[NAVY, SKY, AMBER], alpha=0.88)
ax.axvline(LAST_ACT_IDX, color="#444444", linestyle="--", linewidth=1.2)
ax.text(LAST_ACT_IDX + 0.15, (na_b[-1]+intl_b[-1]+aws_b[-1])*0.94, "Projected (E) ->", fontsize=8.5, color="#444444")
# Annotate FY31E mix
tot31 = na_b[-1] + intl_b[-1] + aws_b[-1]
ax.annotate(f"AWS FY31E: ${aws_b[-1]:.0f}B\n({aws_b[-1]/tot31:.1%} of Sales)", xy=(10, na_b[-1]+intl_b[-1]+aws_b[-1]*0.5),
            xytext=(7.3, tot31*0.86), fontsize=8.5, fontweight="bold", color="#A84A00",
            arrowprops=dict(arrowstyle="->", color="#A84A00", lw=1.2))
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
ax.set_ylabel("Segment Net Sales ($ Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 3 - Revenue by Reportable Segment (Stacked Area, FY2021A - FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core Priority)",
                  finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "AMZN FY2023/FY2025 10-K Note 10, Q3 2026 10-Q Note 8, internal draft model [ASSUMPTION].")))

# ── CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar ──
us_b = get_row(ws_rev, 39, scale=1000.0)
de_b = get_row(ws_rev, 40, scale=1000.0)
uk_b = get_row(ws_rev, 41, scale=1000.0)
jp_b = get_row(ws_rev, 42, scale=1000.0)
row_b = get_row(ws_rev, 43, scale=1000.0)
fig, ax = plt.subplots(figsize=(9.0, 5.0))
bottom = np.zeros(len(ANN_LABELS))
for lbl, arr, col in [("United States", us_b, NAVY), ("Rest of World", row_b, TEAL),
                      ("Germany", de_b, BLUE), ("United Kingdom", uk_b, SKY), ("Japan", jp_b, AMBER)]:
    ax.bar(x, arr, 0.60, bottom=bottom, label=lbl, color=col, alpha=0.92)
    bottom += arr
ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, linestyle="--", linewidth=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
ax.set_ylabel("Geographic Net Sales ($ Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 4 - Consolidated Net Sales by Geography (FY2021A - FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core Priority)",
                  finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "AMZN FY2023/FY2025 10-K Note 10 (Customer Location), internal draft model [ASSUMPTION].")))

# ── CHART 05: Revenue Disaggregation Mix Evolution (1P vs 3P vs AWS vs Ads vs Prime) ──
onl_b = get_row(ws_rev, 28, scale=1000.0)
phys_b = get_row(ws_rev, 29, scale=1000.0)
tp_b = get_row(ws_rev, 30, scale=1000.0)
ads_b = get_row(ws_rev, 31, scale=1000.0)
sub_b = get_row(ws_rev, 32, scale=1000.0)
oth_b = get_row(ws_rev, 34, scale=1000.0)
# 100% stacked mix bar across key milestone years: FY21A, FY23A, FY25A, FY27E, FY29E, FY31E
pick = [0, 2, 4, 6, 8, 10]
plbls = [ANN_LABELS[i] for i in pick]
xp = np.arange(len(pick))
fig, ax = plt.subplots(figsize=(9.0, 4.8))
tot_p = rev_b[pick]
shares = [
    ("Online & Physical Stores (1P)", (onl_b[pick]+phys_b[pick])/tot_p*100, LGREY),
    ("Third-Party Seller Services",   tp_b[pick]/tot_p*100, SKY),
    ("Subscription Services (Prime)", sub_b[pick]/tot_p*100, TEAL),
    ("Advertising Services",          ads_b[pick]/tot_p*100, GREEN),
    ("AWS (Cloud & AI)",              aws_b[pick]/tot_p*100, AMBER),
    ("Other (Leo / Health)",          oth_b[pick]/tot_p*100, NAVY),
]
bot = np.zeros(len(pick))
for lbl, arr, col in shares:
    ax.bar(xp, arr, 0.56, bottom=bot, label=lbl, color=col, edgecolor="white", linewidth=0.5)
    for k, v in enumerate(arr):
        if v >= 7.0:
            tc = "black" if col in (LGREY, SKY) else "white"
            ax.text(k, bot[k] + v/2, f"{v:.1f}%", ha="center", va="center", fontsize=8.2, fontweight="bold", color=tc)
    bot += arr
ax.set_xticks(xp); ax.set_xticklabels(plbls, fontsize=9.5, fontweight="bold")
ax.set_ylabel("Share of Consolidated Net Sales (%)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 105)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 5 - Structural Mix Shift Toward High-Margin Services (AWS + Ads + 3P)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.10), frameon=False, fontsize=8.5, ncol=3)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_05_revenue_disaggregation_mix.png", "Company 101 / Business Model",
                  finish_fig(fig, "chart_05_revenue_disaggregation_mix.png", "AMZN FY2023/FY2025 10-K Note 10, Q3 2026 10-Q Note 8, internal draft model [ASSUMPTION].")))

# ── CHART 06: AWS Revenue, Operating Income & Operating Margin ──
aws_ebit = get_row(ws_rev, 23, scale=1000.0)
aws_mgn = get_row(ws_rev, 24, scale=0.01)
fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
w = 0.36
ax1.bar(x - w/2, aws_b, w, color=NAVY, label="AWS Net Sales ($B)")
ax1.bar(x + w/2, aws_ebit, w, color=AMBER, label="AWS Operating Income ($B)")
ax1.axvline(LAST_ACT_IDX + 0.5, color=GREY, linestyle="--", linewidth=1.1)
ax1.set_ylabel("AWS Revenue & EBIT ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(aws_b)*1.20)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
ax2 = ax1.twinx()
ax2.plot(x, aws_mgn, color=GREEN, linewidth=2.3, marker="s", markersize=5, label="AWS EBIT Margin (%)")
for i, m in enumerate(aws_mgn):
    ax2.text(i, m + 1.1, f"{m:.1f}%", ha="center", va="bottom", fontsize=7.8, color=GREEN, fontweight="bold")
ax2.set_ylabel("AWS Operating Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
ax2.set_ylim(15, 50)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Figure 6 - AWS Hyper-Growth & Margin Durability Backed by $578B Backlog", fontsize=12, fontweight="bold", pad=12)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1+l2, lb1+lb2, loc="upper left", frameon=False, fontsize=8.8)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
generated.append(("chart_06_aws_revenue_and_margin.png", "Company 101 / AWS Deep-Dive",
                  finish_fig(fig, "chart_06_aws_revenue_and_margin.png", "AMZN FY2023/FY2025 10-K, Q3 2026 10-Q ($578B RPO as of Sep 30, 2026), internal draft model [ASSUMPTION].")))

# ── CHART 07: Segment Operating Income Contribution (NA vs Intl vs AWS) ──
na_ebit = get_row(ws_rev, 19, scale=1000.0)
intl_ebit = get_row(ws_rev, 21, scale=1000.0)
tot_ebit = get_row(ws_is, 17, scale=1000.0)
fig, ax = plt.subplots(figsize=(9.0, 4.9))
pos_bot = np.zeros(len(x)); neg_bot = np.zeros(len(x))
for lbl, arr, col in [("AWS EBIT", aws_ebit, AMBER), ("North America EBIT", na_ebit, NAVY), ("International EBIT", intl_ebit, TEAL)]:
    p_vals = np.maximum(arr, 0); n_vals = np.minimum(arr, 0)
    ax.bar(x, p_vals, 0.58, bottom=pos_bot, color=col, label=lbl, alpha=0.92)
    ax.bar(x, n_vals, 0.58, bottom=neg_bot, color=col, alpha=0.92)
    pos_bot += p_vals; neg_bot += n_vals
ax.plot(x, tot_ebit, color="#111111", linewidth=2.0, marker="o", markersize=4.5, label="Consolidated GAAP EBIT")
ax.axhline(0, color="#333333", linewidth=0.9)
ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, linestyle="--", linewidth=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
ax.set_ylabel("Operating Income ($ Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 7 - Operating Income by Segment: AWS Profit Engine & Retail Recovery", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_07_segment_ebit_contribution.png", "Financial Analysis",
                  finish_fig(fig, "chart_07_segment_ebit_contribution.png", "AMZN FY2023/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")))

# ── CHART 10: Consolidated Profitability Margins (Gross, GAAP EBITDA, GAAP EBIT) ──
gm = get_row(ws_is, 11, scale=0.01)
ebitda_m = get_row(ws_is, 21, scale=0.01)
ebit_m = get_row(ws_is, 18, scale=0.01)
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(x, gm, color=NAVY, linewidth=2.4, marker="o", markersize=5, label="Gross Margin (%)")
ax.plot(x, ebitda_m, color=BLUE, linewidth=2.4, marker="s", markersize=5, label="GAAP EBITDA Margin (SBC Retained)")
ax.plot(x, ebit_m, color=AMBER, linewidth=2.4, marker="^", markersize=5.5, label="GAAP EBIT Margin (SBC Retained)")
for i in [0, 1, 4, 5, 8, 10]:
    ax.text(i, gm[i]+1.2, f"{gm[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax.text(i, ebitda_m[i]+1.2, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8, color=BLUE, fontweight="bold")
    ax.text(i, ebit_m[i]-2.6, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8, color=AMBER, fontweight="bold")
ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, linestyle="--", linewidth=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
ax.set_ylabel("Margin (% of Net Sales)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 66)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 10 - Consolidated Gross, GAAP EBITDA & GAAP EBIT Margin Expansion", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_10_gross_and_ebit_margins.png", "Financial Analysis",
                  finish_fig(fig, "chart_10_gross_and_ebit_margins.png", "AMZN SEC Filings & internal draft model [ASSUMPTION]; SBC retained as operating expense.")))

# ── CHART 11: Operating Expense Structure (% of Revenue) ──
fulf_p = get_row(ws_is, 12) / get_row(ws_is, 7) * 100
tech_p = get_row(ws_is, 13) / get_row(ws_is, 7) * 100
sm_p = get_row(ws_is, 14) / get_row(ws_is, 7) * 100
ga_p = get_row(ws_is, 15) / get_row(ws_is, 7) * 100
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(x, fulf_p, color=NAVY, linewidth=2.3, marker="o", label="Fulfillment (% of Sales)")
ax.plot(x, tech_p, color=AMBER, linewidth=2.3, marker="s", label="Technology & Infrastructure (% of Sales)")
ax.plot(x, sm_p, color=TEAL, linewidth=2.1, marker="^", label="Sales & Marketing (% of Sales)")
ax.plot(x, ga_p, color=GREY, linewidth=2.0, marker="d", label="General & Administrative (% of Sales)")
ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, linestyle="--", linewidth=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
ax.set_ylabel("Expense (% of Net Sales)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 22)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 11 - Operating Expense Leverage: Fulfillment Deflation vs. AI Infrastructure Investment", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_11_opex_leverage_breakdown.png", "Financial Analysis / Projections",
                  finish_fig(fig, "chart_11_opex_leverage_breakdown.png", "AMZN FY2023/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")))

# ── CHART 12: AI CapEx Wave vs. CFO & Levered FCF Inflection ──
cfo_b = get_row(ws_cf, 17, scale=1000.0)
capex_b = -get_row(ws_cf, 19, scale=1000.0)  # positive magnitude for bar comparison
fcf_b = get_row(ws_cf, 24, scale=1000.0)
fig, ax = plt.subplots(figsize=(9.2, 5.1))
w = 0.34
ax.bar(x - w/2, cfo_b, w, color=NAVY, label="Cash Flow from Operations (CFO)")
ax.bar(x + w/2, capex_b, w, color=RED, alpha=0.82, label="Gross Capital Expenditures (CapEx)")
ax.plot(x, fcf_b, color=GREEN, linewidth=2.6, marker="o", markersize=5.5, label="Levered Free Cash Flow (CFO - Net CapEx)")
for i in [4, 5, 6, 8, 10]:
    off = 14 if fcf_b[i] >= 0 else -24
    ax.text(i, fcf_b[i] + off, f"${fcf_b[i]:+.0f}B", ha="center", fontsize=8.2, fontweight="bold", color=GREEN if fcf_b[i]>=0 else RED)
ax.axhline(0, color="#333333", linewidth=1.0)
ax.axvline(LAST_ACT_IDX + 0.5, color=GREY, linestyle="--", linewidth=1.1)
ax.annotate("FY26-27 AI CapEx Peak\n($220B -> $254B)", xy=(6, capex_b[6]), xytext=(3.0, 315),
            fontsize=8.5, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.2))
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, rotation=30, ha="right", fontsize=8.5)
ax.set_ylabel("$ Billions", fontsize=10, fontweight="bold")
ax.set_ylim(-55, 480)
ax.set_title("Figure 12 - The AI CapEx Supercycle: CFO vs. CapEx & Free Cash Flow Harvest", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_12_ai_capex_vs_cfo_fcf.png", "Financial Analysis / Cash Flow",
                  finish_fig(fig, "chart_12_ai_capex_vs_cfo_fcf.png", "AMZN FY2023/FY2025 10-K, Q3 2026 10-Q (LTM FCF -$42.4B), internal draft model [ASSUMPTION].")))

# ── CHART 13: Capital Structure — Gross Debt vs. Cash/Mkt Sec vs. AI Equity Stakes ──
cs_lbls = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2027E", "FY2029E", "FY2031E"]
cs_cols = [4, 5, 6, 7, 9, 11, 13]
gdebt_b = get_row(ws_bs, 33, cols=cs_cols, scale=1000.0)
cash_b = get_row(ws_bs, 34, cols=cs_cols, scale=1000.0)
# Gross AI Equity carrying value: ~4B FY23, ~16B FY24, ~61B FY25, 290B Q326 (200B net realizable in Base)
ai_net = np.array([4.0, 14.0, 48.0, 200.0, 200.0, 200.0, 200.0])
xc = np.arange(len(cs_lbls))
fig, ax = plt.subplots(figsize=(9.0, 4.8))
w = 0.27
ax.bar(xc - w, gdebt_b, w, color=RED, alpha=0.82, label="Gross Financial Debt (Excl. Op Leases)")
ax.bar(xc, cash_b, w, color=NAVY, label="Cash & Marketable Securities")
ax.bar(xc + w, ai_net, w, color=TEAL, label="Net Realizable AI Stakes (After-Tax/Haircut)")
ax.set_xticks(xc); ax.set_xticklabels(cs_lbls, fontsize=9, fontweight="bold")
ax.set_ylabel("$ Billions", fontsize=10, fontweight="bold")
ax.set_title("Figure 13 - Balance Sheet Fortitude: Gross Debt vs. Liquidity & AI Equity Cushion", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_13_balance_sheet_debt_cash_ai_stakes.png", "Financial Analysis / Balance Sheet",
                  finish_fig(fig, "chart_13_balance_sheet_debt_cash_ai_stakes.png", "AMZN 10-K / Q3 2026 10-Q Notes 2, 3, 5 (excl. $100.3B ASC 842 op leases) & draft model [ASSUMPTION].")))

# ── CHART 14: Bear / Base / Bull Scenario Comparison (FY31E FCF & Implied Target) ──
sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
sc_tgt = [190.0, 295.0, 390.0]
sc_fcf = [97.4, 240.0, 356.5]
sc_ebm = [12.5, 20.3, 24.8]
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
b1 = ax1.bar(sc_names, sc_tgt, width=0.52, color=[RED, NAVY, GREEN], alpha=0.90)
ax1.axhline(254.12, color=AMBER, linestyle="--", linewidth=1.7, label="Current Price: $254.12")
for i, v in enumerate(sc_tgt):
    ret = (v/254.12 - 1)*100
    ax1.text(i, v + 10, f"${v:.0f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9, fontweight="bold")
ax1.set_ylim(0, 460); ax1.set_ylabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
ax1.set_title("Implied Target Price by Scenario", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

b2 = ax2.bar(sc_names, sc_fcf, width=0.52, color=[RED, BLUE, TEAL], alpha=0.90)
for i, (f, m) in enumerate(zip(sc_fcf, sc_ebm)):
    ax2.text(i, f + 10, f"${f:.0f}B FCF\n({m:.1f}% EBIT)", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
ax2.set_ylim(0, 425); ax2.set_ylabel("FY2031E Levered FCF ($ Billions)", fontsize=10, fontweight="bold")
ax2.set_title("FY2031E FCF & Operating Margin", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Valuation & Cash Flow Outcomes", fontsize=12, fontweight="bold", y=0.99)
generated.append(("chart_14_scenario_revenue_fcf_comparison.png", "Scenario Analysis",
                  finish_fig(fig, "chart_14_scenario_revenue_fcf_comparison.png", "Internal draft 9-tab financial model (Case=1/2/3 runs) [ASSUMPTION].")))

# ── CHART 17: Cloud Hyperscaler Battlefield (Q3 2026 Market Share & Contract Backlogs) ──
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.4))
# Panel 1: Synergy Research Q3 2026 Market Share
cl_names = ["AWS", "Microsoft\nAzure", "Google\nCloud", "All Others\n(OCI/Neo)"]
cl_sh = [26.0, 19.0, 16.0, 39.0]
ax1.bar(cl_names, cl_sh, width=0.55, color=[AMBER, NAVY, BLUE, LGREY])
for i, v in enumerate(cl_sh):
    ax1.text(i, v + 0.9, f"{v:.0f}%", ha="center", fontsize=9.5, fontweight="bold")
ax1.set_ylim(0, 46); ax1.set_ylabel("Global IaaS/PaaS Share (%)", fontsize=10, fontweight="bold")
ax1.set_title("Q3 2026 Cloud Market Share", fontsize=11, fontweight="bold")
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

# Panel 2: Commercial Backlog / RPO ($B, Q3 2026 filings)
bk_names = ["Microsoft\nComm. RPO", "Oracle\nRPO", "Amazon\nBacklog", "Google Cloud\nBacklog"]
bk_vals = [677.0, 664.0, 578.0, 560.8]
ax2.barh(bk_names[::-1], bk_vals[::-1], height=0.55, color=[BLUE, AMBER, TEAL, NAVY])
for i, v in enumerate(bk_vals[::-1]):
    ax2.text(v + 12, i, f"${v:,.0f}B", va="center", fontsize=9, fontweight="bold")
ax2.set_xlim(0, 810); ax2.set_xlabel("Contract Backlog / RPO ($ Billions)", fontsize=10, fontweight="bold")
ax2.set_title("Hyperscaler Cloud Backlogs (Q3 2026)", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 17 - Cloud Infrastructure Market Share & Multi-Year AI Backlog Race", fontsize=12, fontweight="bold", y=0.99)
generated.append(("chart_17_cloud_market_share_backlog.png", "Competitive Landscape",
                  finish_fig(fig, "chart_17_cloud_market_share_backlog.png", "Synergy Research Group Q3 2026 Report (Nov 2026) & Q3 2026 SEC 10-Q filings (MSFT, ORCL, AMZN, GOOGL).")))

# ── CHART 28 (CORE PRIORITY): Perpetuity DCF 5x5 Sensitivity Heatmap (Float-Safe fmt='.2f') ──
w_vals = [float(ws_dcf.cell(r, 2).value)*100 for r in range(63, 68)]
g_vals = [float(ws_dcf.cell(62, c).value)*100 for c in range(3, 8)]
p_mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(63, 68)], dtype=float)
df_sens = pd.DataFrame(p_mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(df_sens, annot=True, fmt=".2f", cmap="RdYlGn", center=254.12,
            cbar_kws={"label": "Implied Share Price ($ USD)"}, linewidths=0.8, linecolor="white", ax=ax)
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 28 - Perpetuity Growth DCF Sensitivity Matrix ($/share, Base = $223.76)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core Priority)",
                  finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Audited AMZN DCF Model (DCF!B62:G67, live SUMPRODUCT; WACC 10.13%, g 3.25%, Current $254.12).")))

# ── CHART 29: Exit Multiple DCF 5x5 Sensitivity Heatmap (Float-Safe fmt='.2f') ──
m_vals = [float(ws_dcf.cell(70, c).value) for c in range(3, 8)]
e_mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(71, 76)], dtype=float)
df_exit = pd.DataFrame(e_mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{m:.1f}x" for m in m_vals])
fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(df_exit, annot=True, fmt=".2f", cmap="RdYlGn", center=254.12,
            cbar_kws={"label": "Implied Share Price ($ USD)"}, linewidths=0.8, linecolor="white", ax=ax)
ax.set_xlabel("FY2031E Exit EV / EBITDA Multiple (End-of-Year N=5.0)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 29 - Exit Multiple DCF Sensitivity Matrix ($/share, Base = $320.55)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
generated.append(("chart_29_dcf_exit_sensitivity_heatmap.png", "Valuation Analysis",
                  finish_fig(fig, "chart_29_dcf_exit_sensitivity_heatmap.png", "Audited AMZN DCF Model (DCF!B70:G75, live SUMPRODUCT; WACC 10.13%, 10.5x FY31E EBITDA).")))

# ── CHART 30: DCF Enterprise-to-Equity Value Bridge Waterfall (Exit Multiple Base) ──
wf_labels = ["PV Explicit\nUFCF", "PV Terminal\nValue (10.5x)", "Implied\nEV", "Less: Gross\nFin. Debt", "Plus: Cash &\nMkt Sec", "Plus: Net AI\nStakes", "Implied\nEquity Value"]
pv_u = float(ws_dcf["D45"].value)/1000.0
pv_t = float(ws_dcf["D47"].value)/1000.0
ev_e = float(ws_dcf["D48"].value)/1000.0
gd_v = -float(ws_dcf["C13"].value)/1000.0
cs_v = float(ws_dcf["C16"].value)/1000.0
ai_v = float(ws_dcf["C17"].value)/1000.0
eq_v = float(ws_dcf["D55"].value)/1000.0
vals = [pv_u, pv_t, ev_e, gd_v, cs_v, ai_v, eq_v]
bots = [0, pv_u, 0, ev_e + gd_v, ev_e + gd_v, ev_e + gd_v + cs_v, 0]
heights = [pv_u, pv_t, ev_e, abs(gd_v), cs_v, ai_v, eq_v]
cols_wf = [BLUE, SKY, NAVY, RED, GREEN, TEAL, NAVY]
fig, ax = plt.subplots(figsize=(9.2, 4.9))
xw = np.arange(len(wf_labels))
ax.bar(xw, heights, bottom=bots, width=0.58, color=cols_wf, alpha=0.92, edgecolor="white")
for i, (v, b, h) in enumerate(zip(vals, bots, heights)):
    top_y = b + h
    txt = f"${v:,.0f}B" if i in (2, 6) else f"{'+' if v>0 else ''}${v:,.0f}B"
    ax.text(i, top_y + 70, txt, ha="center", va="bottom", fontsize=8.8, fontweight="bold",
            color=RED if v < 0 else NAVY)
ax.set_xticks(xw); ax.set_xticklabels(wf_labels, fontsize=8.5, fontweight="bold")
ax.set_ylabel("Valuation ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, eq_v * 1.18)
ax.set_title(f"Figure 30 - DCF Enterprise-to-Equity Value Bridge (Exit Multiple Base = ${eq_v*1000/11036.44:.2f}/sh)", fontsize=12, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_30_dcf_value_bridge_waterfall.png", "Valuation Analysis",
                  finish_fig(fig, "chart_30_dcf_value_bridge_waterfall.png", "Audited AMZN DCF Model (DCF!D45:D56); Gross Debt excludes $100.3B ASC 842 operating leases.")))

# ── CHART 31: Peer Multiples Comparison (LTM EV/EBITDA & Forward P/E) ──
tkrs, ev_eb, f_pe = [], [], []
for r in list(range(6, 14)) + [22]:
    tkrs.append(ws_comp.cell(r, 2).value)
    ev_eb.append(float(ws_comp.cell(r, 14).value))
    f_pe.append(float(ws_comp.cell(r, 15).value))
# Sort by EV/EBITDA (cap SHOP visually or show cleanly)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
idx_s = np.argsort(ev_eb)
t1 = [tkrs[i] for i in idx_s]; v1 = [ev_eb[i] for i in idx_s]
c1 = [AMBER if t == "AMZN" else NAVY for t in t1]
ax1.barh(t1, v1, color=c1, height=0.60, alpha=0.90)
ax1.axvline(float(ws_comp["N17"].value), color=RED, linestyle="--", lw=1.4, label=f"Peer Median: {ws_comp['N17'].value:.1f}x")
for i, v in enumerate(v1):
    ax1.text(v + 0.8, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if t1[i]=="AMZN" else "normal")
ax1.set_xlim(0, max(v1)*1.18); ax1.set_xlabel("EV / LTM GAAP EBITDA (x)", fontsize=9.5, fontweight="bold")
ax1.set_title("EV / LTM EBITDA (AMZN Core EV)", fontsize=10.5, fontweight="bold")
ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

idx_p = np.argsort(f_pe)
t2 = [tkrs[i] for i in idx_p]; v2 = [f_pe[i] for i in idx_p]
c2 = [AMBER if t == "AMZN" else BLUE for t in t2]
ax2.barh(t2, v2, color=c2, height=0.60, alpha=0.90)
ax2.axvline(float(ws_comp["O17"].value), color=RED, linestyle="--", lw=1.4, label=f"Peer Median: {ws_comp['O17'].value:.1f}x")
for i, v in enumerate(v2):
    ax2.text(v + 0.8, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if t2[i]=="AMZN" else "normal")
ax2.set_xlim(0, max(v2)*1.18); ax2.set_xlabel("Forward P/E Multiple (x)", fontsize=9.5, fontweight="bold")
ax2.set_title("Forward P/E (AMZN FY27E Core EPS)", fontsize=10.5, fontweight="bold")
ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 31 - Peer Group Valuation Multiples Benchmarking (Close Nov 27, 2026)", fontsize=12, fontweight="bold", y=0.99)
generated.append(("chart_31_peer_comps_multiples.png", "Valuation Analysis / Comps",
                  finish_fig(fig, "chart_31_peer_comps_multiples.png", "Audited AMZN Comparable Companies Tab (Primary 2026 SEC filings & Nov 27, 2026 closing prices).")))

# ── CHART 32 (CORE PRIORITY): Valuation Football Field ──
ff_methods = [
    "52-Week Trading Range\n(Market Ref.)",
    "Comps: FY27E Core P/E\n(25x-33x, 0% Wt)",
    "DCF: Perpetuity Growth\n(g=3.25%, 25% Wt)",
    "Comps: EV / FY27E EBITDA\n(12.0x-15.0x, 25% Wt)",
    "DCF: Exit EV/EBITDA\n(9.5x-11.5x, 30% Wt)",
    "Sum-of-the-Parts (SOTP)\n(AWS+Ads+Retail+AI, 20%)",
]
ff_rows = [21, 20, 16, 18, 17, 19]
lows = [float(ws_val.cell(r, 2).value) for r in ff_rows]
bases = [float(ws_val.cell(r, 3).value) for r in ff_rows]
highs = [float(ws_val.cell(r, 4).value) for r in ff_rows]
cur_px = float(ws_dcf["C8"].value)
tgt_px = float(ws_val["C23"].value)

fig, ax = plt.subplots(figsize=(9.2, 5.2))
yf = np.arange(len(ff_methods))
ff_cols = [LGREY, SKY, TEAL, BLUE, NAVY, GREEN]
for i, (lo, bs, hi, col) in enumerate(zip(lows, bases, highs, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.55, color=col, alpha=0.86, edgecolor="white")
    ax.plot(bs, i, "D", color="#111111", markersize=5.5)
    ax.text(lo - 4, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
    ax.text(hi + 4, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
ax.axvline(cur_px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price: ${cur_px:.2f}")
ax.axvline(tgt_px, color="#111111", linestyle="-", linewidth=2.1, label=f"12M Blended Target: ${tgt_px:.2f} (+16.1%)")
ax.set_xlim(155, 415)
ax.set_yticks(yf); ax.set_yticklabels(ff_methods, fontsize=9.0, fontweight="bold")
ax.set_xlabel("Implied Equity Value Per Share ($ USD)", fontsize=10, fontweight="bold")
ax.set_title("Figure 32 - Amazon.com (AMZN) Valuation Football Field Summary", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--")
generated.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core Priority)",
                  finish_fig(fig, "chart_32_valuation_football_field.png", "Audited AMZN Valuation Summary Tab (55% DCF / 45% Comps & SOTP; Diamonds = Base Case).")))

# ── CHART 33: Sum-of-the-Parts (SOTP) Valuation Breakdown ──
sotp_lbls = ["AWS\n(23x FY27E EBIT)", "Core Retail, 3P\n& Prime (1.2x Sales)", "Advertising\n(6.5x FY27E Sales)", "Net Cash &\nAI Stakes", "Total SOTP\nEquity Value"]
sotp_v = [float(ws_val["H6"].value)/1000, float(ws_val["H8"].value)/1000, float(ws_val["H7"].value)/1000,
          float(ws_val["H10"].value)/1000, float(ws_val["H11"].value)/1000]
sotp_ps = [v*1000/11036.44 for v in sotp_v]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
xs = np.arange(len(sotp_lbls))
ax.bar(xs, sotp_v, width=0.56, color=[AMBER, NAVY, GREEN, TEAL, BLUE], alpha=0.92)
for i, (v, ps) in enumerate(zip(sotp_v, sotp_ps)):
    ax.text(i, v + 70, f"${v:,.0f}B\n(${ps:.0f}/sh)", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
ax.set_xticks(xs); ax.set_xticklabels(sotp_lbls, fontsize=8.8, fontweight="bold")
ax.set_ylabel("Implied Value ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(sotp_v)*1.20)
ax.set_title("Figure 33 - Sum-of-the-Parts (SOTP) Valuation Breakdown ($326.92/sh Base)", fontsize=12, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
generated.append(("chart_33_sotp_valuation_breakdown.png", "Valuation Analysis / SOTP",
                  finish_fig(fig, "chart_33_sotp_valuation_breakdown.png", "Audited AMZN Valuation Summary Tab (FY2027E SOTP; AWS + Ads + Retail + Net Cash & $200B AI Stakes).")))

# Verify all PNGs with Pillow and write chart_index.txt
lines = [
    "AMAZON.COM, INC. (NASDAQ: AMZN) — CHART INDEX (TASK 4)",
    "Generated: 2026-11-28 | Resolution: 300 DPI | Source: Audited 9-Tab Financial Model & Primary SEC Filings",
    "=" * 95,
    f"Total Generated Charts: {len(generated)}",
    "",
]
for idx, (fname, sec, path) in enumerate(generated, 1):
    with Image.open(path) as im:
        w_px, h_px = im.size
        kb = path.stat().st_size / 1024.0
    lines.append(f"{idx:02d}. {fname:<46s} | {sec:<32s} | {w_px}x{h_px}px ({kb:.0f} KB)")

lines += [
    "",
    "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Customer cohort / LTV-CAC retention curves (chart_09, chart_19, chart_20): Not disclosed in AMZN 10-K/10-Q filings.",
    "- Historical 5Y forward multiple time series (chart_34) & Street target distribution (chart_35): Institutional paid consensus feed unavailable; omitted rather than fabricated.",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
print(f"Generated {len(generated)} charts + chart_index.txt in {OUT_DIR}")
for line in lines[4:4+len(generated)]:
    print(" ", line)
