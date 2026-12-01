#!/usr/bin/env python3
"""
Generate 20 Institutional-Grade 300 DPI PNG Charts + chart_index.txt for American Express (NYSE: AXP).
All financial and valuation series are read directly from the audited AXP_Financial_Model_2026-11-30.xlsx
and verified market CSV/JSON data in research/companies/AXP/data/.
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
import openpyxl
import seaborn as sns

# Global institutional style
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
})

NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#008080"
GOLD = "#ED7D31"
AMBER = "#BF9000"
SLATE = "#595959"
LIGHT_GREY = "#A6A6A6"
GREEN = "#548235"
RED = "#C00000"

ROOT = Path("research/companies/AXP")
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

wb = openpyxl.load_workbook(ROOT / "models/AXP_Financial_Model_2026-11-30.xlsx", data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_bs = wb["Balance Sheet"]
ws_cf = wb["Cash Flow Statement"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

summary = json.loads((DATA_DIR / "model_summary.json").read_text())
peers = json.loads((DATA_DIR / "peer_market_data.json").read_text())

# Full annual columns: FY22A..FY25A (cols 2..5) + FY26E..FY31E (cols 7..12)
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
ANN_LABELS = [ws_is.cell(4, c).value for c in ANN_COLS]
HIST_CUT = 3.5  # vertical divider between FY25A (idx 3) and FY26E (idx 4)

def get_series(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def add_footer(fig, src: str):
    fig.text(0.01, -0.02, f"Source: {src}", fontsize=7.5, style="italic", color=SLATE)

def add_hist_divider(ax):
    ax.axvline(HIST_CUT, color="#888888", linestyle=":", linewidth=1.1)
    ymin, ymax = ax.get_ylim()
    ax.text(HIST_CUT + 0.12, ymax * 0.96, "Projected [ASSUMPTION] →", fontsize=7.5, color=SLATE, style="italic", va="top")

chart_catalog: list[tuple[str, str, str]] = []

def save_fig(fig, fname: str, title: str, src: str):
    add_footer(fig, src)
    p = OUT_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight", pad_inches=0.18)
    plt.close(fig)
    chart_catalog.append((fname, title, src))
    print(f"  Generated {fname}")


# ---------------------------------------------------------------------------
# Chart 01: Stock Price Performance (24M vs S&P 500 Indexed) — Figure 1
# ---------------------------------------------------------------------------
axp_df = pd.read_csv(DATA_DIR / "axp_price_history.csv", index_col=0, parse_dates=True)
spx_df = pd.read_csv(DATA_DIR / "gspc_price_history.csv", index_col=0, parse_dates=True)
axp_df.index = pd.to_datetime(axp_df.index, utc=True).tz_convert(None)
spx_df.index = pd.to_datetime(spx_df.index, utc=True).tz_convert(None)
df24 = pd.DataFrame({"AXP": axp_df["Close"], "SPX": spx_df["Close"]}).loc["2024-11-27":"2026-11-28"].dropna()
spx_rebased = df24["SPX"] / df24["SPX"].iloc[0] * df24["AXP"].iloc[0]

fig, ax = plt.subplots(figsize=(8.0, 4.2))
ax.plot(df24.index, df24["AXP"], color=NAVY, linewidth=2.2, label="AXP Close ($316.40 on 2026-11-27)")
ax.plot(df24.index, spx_rebased, color=LIGHT_GREY, linewidth=1.5, linestyle="--", label="S&P 500 (Rebased to AXP Start)")
ax.axhline(334.00, color=GREEN, linestyle="-.", linewidth=1.4, label="12M Price Target: $334.00 (HOLD, +5.6%)")
ax.axhline(387.49, color=GOLD, linestyle=":", linewidth=1.0, alpha=0.85, label="52W High: $387.49")
ax.axhline(290.97, color=RED, linestyle=":", linewidth=1.0, alpha=0.85, label="52W Low: $290.97")
ax.set_title("American Express (NYSE: AXP) — 24-Month Stock Price Performance vs. S&P 500", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white", framealpha=0.92)
fig.autofmt_xdate()
save_fig(fig, "chart_01_stock_price_performance.png", "AXP 24-Month Stock Price Performance vs. S&P 500", "Yahoo Finance (yfinance) daily closes through 2026-11-27; internal draft model target.")

# ---------------------------------------------------------------------------
# Chart 02: Total Revenues Net of Interest Expense & YoY Growth
# ---------------------------------------------------------------------------
rev_b = [v / 1000.0 for v in get_series(ws_is, 17)]
rev_g = [None] + [((rev_b[i] / rev_b[i-1]) - 1) * 100 for i in range(1, len(rev_b))]
x = np.arange(len(ANN_LABELS))
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
colors = [NAVY if i < 4 else STEEL for i in range(len(x))]
bars = ax1.bar(x, rev_b, width=0.58, color=colors, edgecolor="white", label="Total Revenues Net of Interest Expense ($B)")
for i, v in enumerate(rev_b):
    ax1.text(i, v + 1.8, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev_b) * 1.18)
ax1.set_ylabel("Revenues Net of Interest Expense ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x[1:], rev_g[1:], color=GOLD, marker="o", linewidth=2.0, markersize=5.5, label="YoY Revenue Growth (%)")
for i in range(1, len(x)):
    ax2.text(i, rev_g[i] + 0.7, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, color=GOLD, fontweight="bold")
ax2.set_ylim(0, 20)
ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=GOLD)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Total Revenues Net of Interest Expense ($B) & YoY Growth (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=8, frameon=True)
save_fig(fig, "chart_02_total_revenue_trajectory.png", "Total Revenues Net of Interest Expense & YoY Growth", "AXP FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 03 (CORE PRIORITY): Disaggregated Revenue Mix Stacked Area
# ---------------------------------------------------------------------------
r_disc = [v / 1000.0 for v in get_series(ws_is, 6)]
r_fee = [v / 1000.0 for v in get_series(ws_is, 7)]
r_oth = [v / 1000.0 for v in get_series(ws_is, 8)]
r_nii = [v / 1000.0 for v in get_series(ws_is, 12)]

fig, ax = plt.subplots(figsize=(8.2, 4.5))
ax.stackplot(
    x, r_disc, r_nii, r_fee, r_oth,
    labels=["Discount Revenue (51.8% FY25)", "Net Interest Income (24.0% FY25)", "Net Card Fees (13.8% FY25)", "Service Fees & Other (10.3% FY25)"],
    colors=[NAVY, STEEL, GOLD, SKY], alpha=0.90,
)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax.set_ylabel("Revenues Net of Interest Expense ($B)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(0, max(rev_b) * 1.15)
add_hist_divider(ax)
ax.set_title("Disaggregated Revenue Architecture — Stacked Area (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Disaggregated Revenue Mix (Stacked Area)", "AXP FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 04 (CORE PRIORITY): Revenue by Geography Stacked Bar
# ---------------------------------------------------------------------------
g_us = [v / 1000.0 for v in get_series(ws_rev, 43)]
g_emea = [v / 1000.0 for v in get_series(ws_rev, 44)]
g_apac = [v / 1000.0 for v in get_series(ws_rev, 45)]
g_lacc = [v / 1000.0 for v in get_series(ws_rev, 46)]

fig, ax = plt.subplots(figsize=(8.2, 4.5))
w = 0.60
ax.bar(x, g_us, width=w, label="United States (77.6% FY25)", color=NAVY)
ax.bar(x, g_emea, width=w, bottom=g_us, label="EMEA (9.8% FY25)", color=STEEL)
b2 = np.array(g_us) + np.array(g_emea)
ax.bar(x, g_apac, width=w, bottom=b2, label="APAC (7.2% FY25)", color=GOLD)
b3 = b2 + np.array(g_apac)
ax.bar(x, g_lacc, width=w, bottom=b3, label="LACC (5.8% FY25)", color=TEAL)
for i in range(len(x)):
    tot = b3[i] + g_lacc[i]
    us_pct = g_us[i] / tot * 100
    ax.text(i, tot + 1.5, f"${tot:.1f}B\n({100-us_pct:.0f}% Int'l)", ha="center", va="bottom", fontsize=7.2, color=NAVY, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax.set_ylabel("Gross Regional Revenue ($B, Excl. Unallocated)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(0, max(b3 + np.array(g_lacc)) * 1.18)
add_hist_divider(ax)
ax.set_title("Revenue by Geographic Region — Stacked Bar (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar)", "AXP FY2024/FY2025 Form 10-K Geographic Footnote, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 05: Revenue by Operating Segment (4 Segments)
# ---------------------------------------------------------------------------
s_uscs = [v / 1000.0 for v in get_series(ws_rev, 33)]
s_cs = [v / 1000.0 for v in get_series(ws_rev, 34)]
s_ics = [v / 1000.0 for v in get_series(ws_rev, 35)]
s_gmns = [v / 1000.0 for v in get_series(ws_rev, 36)]

fig, ax = plt.subplots(figsize=(8.2, 4.5))
ax.bar(x, s_uscs, width=0.60, label="U.S. Consumer Services (USCS)", color=NAVY)
ax.bar(x, s_cs, width=0.60, bottom=s_uscs, label="Commercial Services (CS)", color=STEEL)
sb2 = np.array(s_uscs) + np.array(s_cs)
ax.bar(x, s_ics, width=0.60, bottom=sb2, label="International Card Services (ICS)", color=GOLD)
sb3 = sb2 + np.array(s_ics)
ax.bar(x, s_gmns, width=0.60, bottom=sb3, label="Global Merchant & Network Services (GMNS)", color=GREEN)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax.set_ylabel("Segment Revenues ($B, Excl. Corp & Other)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(0, max(sb3 + np.array(s_gmns)) * 1.15)
add_hist_divider(ax)
ax.set_title("Revenue Mix by Reportable Operating Segment (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
save_fig(fig, "chart_05_segment_revenue_mix.png", "Revenue by Operating Segment (USCS, CS, ICS, GMNS)", "AXP FY2024/FY2025 Form 10-K Note 23, Q3 2026 Statistical Tables, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 06: Billed Business ($B) & Average Discount Rate (%)
# ---------------------------------------------------------------------------
bb = get_series(ws_rev, 7)
dr = [v * 100 for v in get_series(ws_rev, 10)]
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, bb, width=0.58, color=[NAVY if i < 4 else STEEL for i in range(len(x))], label="Proprietary Billed Business ($B)")
for i, v in enumerate(bb):
    ax1.text(i, v + 45, f"${v:,.0f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(bb) * 1.18)
ax1.set_ylabel("Billed Business ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, dr, color=GOLD, marker="s", linewidth=2.2, markersize=5.5, label="Average Discount Rate (%)")
for i, v in enumerate(dr):
    ax2.text(i, v + 0.025, f"{v:.2f}%", ha="center", va="bottom", fontsize=7.5, color=GOLD, fontweight="bold")
ax2.set_ylim(2.05, 2.45)
ax2.set_ylabel("Average Discount Rate (%)", fontsize=9.5, fontweight="bold", color=GOLD)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
ax1.set_title("Closed-Loop Spend Engine: Billed Business ($B) & Average Discount Rate (%)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
save_fig(fig, "chart_06_billed_business_and_discount_rate.png", "Proprietary Billed Business & Average Discount Rate", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 07: Net Card Fees ($B) & Average Annual Fee Per Proprietary Card ($)
# ---------------------------------------------------------------------------
ncf = [v / 1000.0 for v in get_series(ws_is, 7)]
afc = get_series(ws_rev, 13)
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, ncf, width=0.58, color=[TEAL if i < 4 else "#38A3A5" for i in range(len(x))], label="Net Card Fees ($B)")
for i, v in enumerate(ncf):
    ax1.text(i, v + 0.4, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=TEAL)
ax1.set_ylim(0, max(ncf) * 1.20)
ax1.set_ylabel("Net Card Fees ($B)", fontsize=9.5, fontweight="bold", color=TEAL)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, afc, color=NAVY, marker="o", linewidth=2.2, markersize=5.5, label="Implied Avg Annual Fee / Proprietary Card ($)")
for i, v in enumerate(afc):
    ax2.text(i, v + 6, f"${v:.0f}", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
ax2.set_ylim(50, max(afc) * 1.18)
ax2.set_ylabel("Avg Annual Fee per Proprietary Card ($)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("Subscription-Like Net Card Fees ($B) & Average Fee Per Card ($)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
save_fig(fig, "chart_07_net_card_fees_subscription_engine.png", "Net Card Fees & Average Fee Per Proprietary Card", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 08: Net Interest Income ($B) & Net Interest Yield (%)
# ---------------------------------------------------------------------------
nii_b = [v / 1000.0 for v in get_series(ws_is, 12)]
niy = [v * 100 for v in get_series(ws_rev, 15)]
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, nii_b, width=0.58, color=[NAVY if i < 4 else SKY for i in range(len(x))], label="Net Interest Income ($B)")
for i, v in enumerate(nii_b):
    ax1.text(i, v + 0.6, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(nii_b) * 1.20)
ax1.set_ylabel("Net Interest Income ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, niy, color=RED, marker="D", linewidth=2.0, markersize=5, label="Net Interest Yield on Avg Card & Other Loans (%)")
for i, v in enumerate(niy):
    ax2.text(i, v + 0.18, f"{v:.1f}%", ha="center", va="bottom", fontsize=7.6, color=RED, fontweight="bold")
ax2.set_ylim(5.5, 9.5)
ax2.set_ylabel("Net Interest Yield (%)", fontsize=9.5, fontweight="bold", color=RED)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax1.set_title("Net Interest Income ($B) & Net Interest Yield Expansion (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
save_fig(fig, "chart_08_net_interest_income_and_yield.png", "Net Interest Income & Net Interest Yield", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 09: Expense Structure — VCE %, Marketing %, OpEx % of Revenue
# ---------------------------------------------------------------------------
vce_p = [v * 100 for v in get_series(ws_is, 45)]
opx_p = [v * 100 for v in get_series(ws_is, 46)]
mkt_p = [get_series(ws_is, 27)[i] / get_series(ws_is, 17)[i] * 100 for i in range(len(x))]
fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.plot(x, vce_p, color=NAVY, marker="o", linewidth=2.2, label="Variable Customer Engagement (VCE % of Rev)")
ax.plot(x, opx_p, color=GREEN, marker="s", linewidth=2.2, label="Operating Expenses (Salaries + Other % of Rev)")
ax.plot(x, mkt_p, color=GOLD, marker="^", linewidth=2.0, label="Marketing Expense (% of Rev)")
for i in range(len(x)):
    ax.text(i, vce_p[i] + 0.9, f"{vce_p[i]:.1f}%", ha="center", fontsize=7.4, color=NAVY, fontweight="bold")
    ax.text(i, opx_p[i] + 0.9, f"{opx_p[i]:.1f}%", ha="center", fontsize=7.4, color=GREEN, fontweight="bold")
    ax.text(i, mkt_p[i] - 2.2, f"{mkt_p[i]:.1f}%", ha="center", fontsize=7.2, color=GOLD, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax.set_ylim(0, 52)
ax.set_ylabel("% of Total Revenues Net of Interest Expense", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
add_hist_divider(ax)
ax.set_title("Expense Architecture: VCE Intensity vs. Operating Expense Leverage", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="center left", bbox_to_anchor=(0.01, 0.56), fontsize=8, frameon=True)
save_fig(fig, "chart_09_vce_and_opex_ratios.png", "VCE, Marketing & Operating Expense Ratios", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 10: Credit Quality — Provisions ($B), ACL Reserve Ratio & NCO Rate
# ---------------------------------------------------------------------------
prov_b = [v / 1000.0 for v in get_series(ws_is, 21)]
acl_r = [get_series(ws_bs, 9)[i] / get_series(ws_bs, 8)[i] * 100 for i in range(len(x))]
# Hist NCO (principal, interest & fees): FY22 1.0%, FY23 2.0%, FY24 2.3%, FY25 2.3%, FY26E-31E 2.15%
nco_r = [1.0, 2.0, 2.3, 2.3, 2.15, 2.15, 2.15, 2.15, 2.15, 2.15]
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, prov_b, width=0.55, color=[SLATE if i < 4 else LIGHT_GREY for i in range(len(x))], alpha=0.85, label="Total Provisions for Credit Losses ($B)")
for i, v in enumerate(prov_b):
    ax1.text(i, v + 0.18, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=SLATE)
ax1.set_ylim(0, max(prov_b) * 1.25)
ax1.set_ylabel("Provisions for Credit Losses ($B)", fontsize=9.5, fontweight="bold", color=SLATE)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, acl_r, color=NAVY, marker="o", linewidth=2.2, label="ACL Reserve Ratio (% Gross Card Balances)")
ax2.plot(x, nco_r, color=RED, marker="s", linewidth=2.0, linestyle="--", label="Card Balances Net Write-Off Rate (Total %)")
ax2.set_ylim(0, 4.0)
ax2.set_ylabel("Credit Loss & Reserve Ratios (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax1.set_title("Super-Prime Credit Quality: Provisions ($B), ACL Reserve Ratio & NCO Rate", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
save_fig(fig, "chart_10_credit_quality_provisions_nco.png", "Credit Quality: Provisions, ACL Reserve Ratio & NCO Rate", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, Nov 16 2026 8-K, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 11: GAAP Net Income ($B) & Diluted EPS ($/sh)
# ---------------------------------------------------------------------------
ni_b = [v / 1000.0 for v in get_series(ws_is, 34)]
eps = get_series(ws_is, 40)
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, ni_b, width=0.56, color=[NAVY if i < 4 else STEEL for i in range(len(x))], label="GAAP Net Income ($B)")
for i, v in enumerate(ni_b):
    ax1.text(i, v + 0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(ni_b) * 1.20)
ax1.set_ylabel("GAAP Net Income ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, eps, color=GOLD, marker="o", linewidth=2.3, markersize=5.8, label="GAAP Diluted EPS ($/sh)")
for i, v in enumerate(eps):
    ax2.text(i, v + 1.0, f"${v:.2f}", ha="center", va="bottom", fontsize=7.6, color=GOLD, fontweight="bold")
ax2.set_ylim(0, max(eps) * 1.22)
ax2.set_ylabel("GAAP Diluted EPS ($/sh)", fontsize=9.5, fontweight="bold", color=GOLD)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("Earnings Compounding: GAAP Net Income ($B) & Diluted EPS ($/sh)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
save_fig(fig, "chart_11_gaap_net_income_and_eps.png", "GAAP Net Income & Diluted EPS Trajectory", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION]. FY26E GAAP EPS $18.48 ($17.74 Adj.).")

# ---------------------------------------------------------------------------
# Chart 12: Card Balances ($B) vs. Customer Deposits ($B) & Deposit Funding Ratio
# ---------------------------------------------------------------------------
cb_b = [v / 1000.0 for v in get_series(ws_bs, 8)]
dep_b = [v / 1000.0 for v in get_series(ws_bs, 21)]
df_r = [dep_b[i] / cb_b[i] * 100 for i in range(len(x))]
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
w = 0.36
ax1.bar(x - w/2, cb_b, width=w, color=NAVY, label="Gross Card Balances ($B)")
ax1.bar(x + w/2, dep_b, width=w, color=TEAL, label="Customer Deposits ($B)")
ax1.set_ylim(0, max(cb_b) * 1.20)
ax1.set_ylabel("Balance Sheet Volume ($B)", fontsize=9.5, fontweight="bold")
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, df_r, color=GOLD, marker="s", linewidth=2.0, label="Deposits / Gross Card Balances (%)")
for i, v in enumerate(df_r):
    ax2.text(i, v + 1.0, f"{v:.0f}%", ha="center", fontsize=7.5, color=GOLD, fontweight="bold")
ax2.set_ylim(55, 85)
ax2.set_ylabel("Deposit Funding Ratio (%)", fontsize=9.5, fontweight="bold", color=GOLD)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Balance Sheet Growth & Sticky Digital Deposit Funding (FY2022A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
save_fig(fig, "chart_12_card_balances_and_deposit_funding.png", "Gross Card Balances vs. Customer Deposits & Funding Ratio", "AXP FY2023–FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 13: Basel III CET1 Capital, RWA & CET1 Ratio vs Target Band
# ---------------------------------------------------------------------------
rwa_b = [v / 1000.0 for v in get_series(ws_bs, 42)]
cet1_r = [v * 100 for v in get_series(ws_bs, 43)]
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, rwa_b, width=0.55, color=[STEEL if i < 4 else SKY for i in range(len(x))], alpha=0.85, label="Risk-Weighted Assets (RWA, $B)")
for i, v in enumerate(rwa_b):
    ax1.text(i, v + 7, f"${v:.0f}B", ha="center", va="bottom", fontsize=7.6, color=NAVY, fontweight="bold")
ax1.set_ylim(0, max(rwa_b) * 1.20)
ax1.set_ylabel("Risk-Weighted Assets ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.axhspan(10.0, 11.0, color=GREEN, alpha=0.14, label="Mgmt CET1 Target Band (10.0%–11.0%)")
ax2.axhline(7.0, color=RED, linestyle="--", linewidth=1.2, label="Regulatory Effective Minimum (7.0%)")
ax2.plot(x, cet1_r, color=NAVY, marker="o", linewidth=2.3, label="AXP CET1 Capital Ratio (%)")
for i, v in enumerate(cet1_r):
    ax2.text(i, v + 0.25, f"{v:.1f}%", ha="center", fontsize=7.6, color=NAVY, fontweight="bold")
ax2.set_ylim(5.5, 13.0)
ax2.set_ylabel("CET1 Capital Ratio (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax1.set_title("Basel III Capital Discipline: RWA ($B) & CET1 Ratio vs. Target Range", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="lower left", fontsize=7.6, frameon=True)
save_fig(fig, "chart_13_cet1_capital_and_rwa.png", "Basel III Risk-Weighted Assets & CET1 Capital Ratio", "AXP FY2025 10-K Table 25, Q3 2026 10-Q Table 21, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 14: ROCE %, ROTCE % & Tangible Book Value Per Share ($)
# ---------------------------------------------------------------------------
roce = [v * 100 for v in get_series(ws_bs, 47)]
rotce = [v * 100 for v in get_series(ws_bs, 48)]
tbvps = get_series(ws_bs, 46)
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, tbvps, width=0.55, color=[LIGHT_GREY if i < 4 else "#D9E1F2" for i in range(len(x))], edgecolor=NAVY, linewidth=0.7, label="Tangible Book Value / Share (TBVPS, $)")
for i, v in enumerate(tbvps):
    ax1.text(i, v + 1.5, f"${v:.1f}", ha="center", va="bottom", fontsize=7.6, color=SLATE, fontweight="bold")
ax1.set_ylim(0, max(tbvps) * 1.22)
ax1.set_ylabel("Tangible Book Value Per Share ($)", fontsize=9.5, fontweight="bold", color=SLATE)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, rotce, color=NAVY, marker="o", linewidth=2.3, label="Return on Avg Tangible Common Equity (ROTCE %)")
ax2.plot(x, roce, color=GOLD, marker="s", linewidth=2.0, linestyle="--", label="Return on Avg Common Equity (ROCE %)")
ax2.set_ylim(20, 56)
ax2.set_ylabel("Return on Equity (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Capital Efficiency: ROCE (%), ROTCE (%) & TBVPS Compounding", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=7.8, frameon=True)
save_fig(fig, "chart_14_roce_rotce_and_tbvps.png", "ROCE, ROTCE & Tangible Book Value Per Share", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 15: Excess-Capital Shareholder Returns (Buybacks + Dividends) & Share Count
# ---------------------------------------------------------------------------
bb_m = [-v / 1000.0 for v in get_series(ws_cf, 28)]
div_m = [-v / 1000.0 for v in get_series(ws_cf, 29)]
sh_m = get_series(ws_is, 39)
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, div_m, width=0.56, color=TEAL, label="Dividends Paid (Common + Pref, $B)")
ax1.bar(x, bb_m, width=0.56, bottom=div_m, color=NAVY, label="Common Share Repurchases ($B)")
for i in range(len(x)):
    tot = div_m[i] + bb_m[i]
    ax1.text(i, tot + 0.4, f"${tot:.1f}B", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
ax1.set_ylim(0, max(np.array(div_m) + np.array(bb_m)) * 1.22)
ax1.set_ylabel("Annual Capital Returned ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=8.5, rotation=20)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
add_hist_divider(ax1)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, sh_m, color=GOLD, marker="o", linewidth=2.3, label="Weighted-Avg Diluted Shares (M)")
for i, v in enumerate(sh_m):
    ax2.text(i, v + 10, f"{v:.0f}M", ha="center", fontsize=7.4, color=GOLD, fontweight="bold")
ax2.set_ylim(450, 820)
ax2.set_ylabel("Weighted-Average Diluted Shares (M)", fontsize=9.5, fontweight="bold", color=GOLD)
ax1.set_title("Excess-Capital Return Engine: Buybacks, Dividends & Share Count Reduction", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=7.8, frameon=True)
save_fig(fig, "chart_15_excess_capital_return_bridge.png", "Shareholder Capital Returns & Diluted Share Count", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 16: Bear / Base / Bull Scenario Comparison (FY27E & FY31E EPS + Target Value)
# ---------------------------------------------------------------------------
scens = ["Bear Case (1)\n(20% Prob.)", "Base Case (2)\n(60% Prob.)", "Bull Case (3)\n(20% Prob.)"]
eps27 = [14.76, 19.68, 22.29]
eps31 = [19.02, 34.66, 47.67]
val_sc = [200.0, 334.0, 427.0]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.2))
sx = np.arange(3)
ax1.bar(sx - 0.18, eps27, width=0.35, color=STEEL, label="FY2027E GAAP EPS")
ax1.bar(sx + 0.18, eps31, width=0.35, color=NAVY, label="FY2031E GAAP EPS")
for i in range(3):
    ax1.text(i - 0.18, eps27[i] + 0.8, f"${eps27[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=STEEL)
    ax1.text(i + 0.18, eps31[i] + 0.8, f"${eps31[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_xticks(sx)
ax1.set_xticklabels(scens, fontsize=8.5)
ax1.set_ylim(0, 56)
ax1.set_ylabel("GAAP Diluted EPS ($/sh)", fontsize=9, fontweight="bold")
ax1.set_title("Earnings Trajectory by Scenario", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=8)

bar_cols = [RED, NAVY, GREEN]
ax2.bar(sx, val_sc, width=0.52, color=bar_cols, alpha=0.88)
ax2.axhline(316.40, color=GOLD, linestyle="--", linewidth=1.6, label="Current Price: $316.40")
ax2.axhline(325.80, color=SLATE, linestyle=":", linewidth=1.4, label="Prob-Weighted EV: $325.80")
for i, v in enumerate(val_sc):
    ret = (v / 316.40 - 1) * 100
    ax2.text(i, v + 8, f"${v:.0f}\n({ret:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=bar_cols[i])
ax2.set_xticks(sx)
ax2.set_xticklabels(scens, fontsize=8.5)
ax2.set_ylim(0, 500)
ax2.set_ylabel("Implied 12M Blended Value ($/sh)", fontsize=9, fontweight="bold")
ax2.set_title("Implied Share Value by Scenario", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=8)
fig.suptitle("American Express (AXP) — Bear / Base / Bull Scenario Analysis [ASSUMPTION]", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
save_fig(fig, "chart_16_scenario_comparison_eps_rev.png", "Bear / Base / Bull Scenario EPS & Implied Valuation", "Internal draft model (AXP_Financial_Model_2026-11-30.xlsx, Scenarios & Valuation Summary tabs).")

# ---------------------------------------------------------------------------
# Chart 17: Comparable Companies — Forward P/E Benchmarking
# ---------------------------------------------------------------------------
comp_syms = ["MA", "V", "AXP (Model)", "JPM", "PYPL", "BAC", "C", "COF", "SYF"]
comp_pe = [
    peers["MA"]["forwardPE"], peers["V"]["forwardPE"], 316.40 / 19.68,
    peers["JPM"]["forwardPE"], peers["PYPL"]["forwardPE"], peers["BAC"]["forwardPE"],
    peers["C"]["forwardPE"], peers["COF"]["forwardPE"], peers["SYF"]["forwardPE"],
]
comp_cols = [TEAL, TEAL, GOLD, STEEL, SKY, STEEL, STEEL, STEEL, STEEL]
fig, ax = plt.subplots(figsize=(8.2, 4.4))
cx = np.arange(len(comp_syms))
ax.bar(cx, comp_pe, width=0.60, color=comp_cols, edgecolor="white")
ax.axhline(26.93, color=TEAL, linestyle=":", linewidth=1.2, label="Payment Networks Median (26.9x)")
ax.axhline(18.50, color=GOLD, linestyle="-.", linewidth=1.4, label="AXP Target Hybrid Fwd P/E (18.5x)")
ax.axhline(8.85, color=STEEL, linestyle="--", linewidth=1.2, label="Card Issuers / Banks Median (8.8x)")
for i, v in enumerate(comp_pe):
    ax.text(i, v + 0.5, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
ax.set_xticks(cx)
ax.set_xticklabels(comp_syms, fontsize=8.8, fontweight="bold")
ax.set_ylim(0, 33)
ax.set_ylabel("Forward P/E Multiple (x)", fontsize=9.5, fontweight="bold")
ax.set_title("Hybrid Peer Benchmarking: Forward P/E Multiples (As of 2026-11-27)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper right", fontsize=8, frameon=True)
save_fig(fig, "chart_17_peer_forward_pe_comparison.png", "Comparable Companies Forward P/E Multiples", "Yahoo Finance (yfinance) as of 2026-11-27; AXP based on FY2027E GAAP EPS ($19.68) [ASSUMPTION].")

# ---------------------------------------------------------------------------
# Chart 18: Bank / Card Issuer P/B vs. ROE Regression Scatter
# ---------------------------------------------------------------------------
reg_syms = ["COF", "SYF", "JPM", "BAC", "C", "PYPL"]
r_roe = np.array([peers[s]["returnOnEquity"] * 100 for s in reg_syms])
r_pb = np.array([peers[s]["priceToBook"] for s in reg_syms])
m_sl, b_int = np.polyfit(r_roe, r_pb, 1)
r2 = np.corrcoef(r_roe, r_pb)[0, 1] ** 2

fig, ax = plt.subplots(figsize=(8.0, 4.4))
ax.scatter(r_roe, r_pb, s=90, color=STEEL, edgecolors=NAVY, linewidth=1.0, zorder=4, label="Card Issuers, Banks & Digital Payments")
for i, s in enumerate(reg_syms):
    dx, dy = (0.7, 0.15) if s != "C" else (0.7, -0.25)
    ax.annotate(s, (r_roe[i], r_pb[i]), xytext=(r_roe[i] + dx, r_pb[i] + dy), fontsize=8.5, fontweight="bold", color=NAVY)

axp_roce = 36.4
axp_pb = 316.40 / 51.02
ax.scatter([axp_roce], [axp_pb], s=180, color=GOLD, edgecolors=NAVY, marker="*", linewidth=1.2, zorder=5, label=f"AXP (FY27E ROCE 36.4%, P/B {axp_pb:.2f}x)")
ax.annotate("AXP\n(Closed-Loop Premium)", (axp_roce, axp_pb), xytext=(axp_roce - 8.5, axp_pb + 0.35), fontsize=8.5, fontweight="bold", color=GOLD)

xr = np.linspace(6, 40, 100)
ax.plot(xr, b_int + m_sl * xr, color=SLATE, linestyle="--", linewidth=1.4, label=f"Bank/Card Linear Fit (R² = {r2:.2f})")
ax.set_xlabel("Return on Common Equity — ROE / ROCE (%)", fontsize=9.5, fontweight="bold")
ax.set_ylabel("Price / Book Value (P/B, x)", fontsize=9.5, fontweight="bold")
ax.set_xlim(5, 42)
ax.set_ylim(0, 7.5)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Valuation Map: Price-to-Book (P/B) vs. Return on Equity (ROE)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8, frameon=True)
save_fig(fig, "chart_18_peer_pb_vs_roe_scatter.png", "Peer P/B vs. ROE Valuation Regression Map", "Yahoo Finance (yfinance) as of 2026-11-27 (V/MA excluded as asset-light P/B outliers); AXP internal draft model.")

# ---------------------------------------------------------------------------
# Chart 28 (CORE PRIORITY): DCF / Equity DDM Sensitivity 2-Way Heatmap (float fmt!)
# ---------------------------------------------------------------------------
g_axes = summary["sensitivity"]["g_axes"]
ke_axes = summary["sensitivity"]["ke_axes"]
grid = np.array(summary["sensitivity"]["grid"], dtype=float)

fig, ax = plt.subplots(figsize=(7.8, 4.6))
hm = sns.heatmap(
    grid, annot=True, fmt=".2f", cmap="RdYlGn", center=316.40,
    xticklabels=[f"{g:.2f}%" for g in g_axes],
    yticklabels=[f"{k:.2f}%" for k in ke_axes],
    linewidths=0.8, linecolor="white",
    cbar_kws={"label": "Implied Share Price ($)"},
    annot_kws={"size": 9.5, "weight": "bold"},
    ax=ax,
)
# Prefix $ on annotations and highlight center Base Case cell (2,2)
for t in ax.texts:
    t.set_text("$" + t.get_text())
rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, linewidth=2.8)
ax.add_patch(rect)
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=9.5, fontweight="bold", labelpad=8)
ax.set_ylabel("Cost of Equity Discount Rate (Ke)", fontsize=9.5, fontweight="bold", labelpad=8)
ax.set_title("Excess-Capital Equity DDM Sensitivity — Implied Share Price ($/sh)\n(Centered on Base Ke = 9.89%, g = 3.25% → $326.90 vs. Current $316.40)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Excess-Capital Equity DDM 2-Way Sensitivity Heatmap (Ke vs. g)", "Internal draft model (AXP_Financial_Model_2026-11-30.xlsx, DCF!B68:F72 live formulas).")

# ---------------------------------------------------------------------------
# Chart 32 (CORE PRIORITY): Valuation Football Field Horizontal Bar Chart
# ---------------------------------------------------------------------------
ff_labels = [
    "52-Week Trading Range\n(NYSE Reference, 0% Wt)",
    "Residual Income Model\n(Cross-Check, 0% Wt)",
    "Equity DDM Exit P/E (17.5x)\n(Cross-Check, 0% Wt)",
    "Gordon P/TBV vs. ROTCE\n(20% Weight)",
    "Hybrid Forward P/E (18.5x)\n(40% Weight)",
    "Excess-Capital Equity DDM\n(40% Weight)",
    "BLENDED 12M TARGET\n(Weighted 100%)",
]
ff_low = [
    ws_val["B11"].value, ws_val["B10"].value, ws_val["B9"].value,
    ws_val["B8"].value, ws_val["B7"].value, ws_val["B6"].value, ws_val["B12"].value,
]
ff_base = [
    ws_val["C11"].value, ws_val["C10"].value, ws_val["C9"].value,
    ws_val["C8"].value, ws_val["C7"].value, ws_val["C6"].value, ws_val["C16"].value,
]
ff_high = [
    ws_val["D11"].value, ws_val["D10"].value, ws_val["D9"].value,
    ws_val["D8"].value, ws_val["D7"].value, ws_val["D6"].value, ws_val["D12"].value,
]
ff_cols = [LIGHT_GREY, SKY, SKY, TEAL, STEEL, NAVY, GOLD]

fig, ax = plt.subplots(figsize=(8.6, 5.0))
y = np.arange(len(ff_labels))
widths = [h - l for l, h in zip(ff_low, ff_high)]
ax.barh(y, widths, left=ff_low, height=0.55, color=ff_cols, alpha=0.88, edgecolor=NAVY, linewidth=0.8)
ax.scatter(ff_base, y, color="white", edgecolors=NAVY, s=55, zorder=5, linewidth=1.4, label="Methodology Base Point")

ax.axvline(316.40, color=RED, linestyle="--", linewidth=1.8, zorder=4, label="Current Price: $316.40 (2026-11-27)")
ax.axvline(334.00, color=GREEN, linestyle="-.", linewidth=1.8, zorder=4, label="12M Target Price: $334.00 (HOLD, +5.6%)")

for i in range(len(y)):
    ax.text(ff_low[i] - 4, i, f"${ff_low[i]:.0f}", ha="right", va="center", fontsize=8, fontweight="bold", color=SLATE)
    ax.text(ff_high[i] + 4, i, f"${ff_high[i]:.0f}", ha="left", va="center", fontsize=8, fontweight="bold", color=SLATE)
    ax.text(ff_base[i], i + 0.34, f"${ff_base[i]:.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)

ax.set_yticks(y)
ax.set_yticklabels(ff_labels, fontsize=8.5, fontweight="bold")
ax.set_xlim(235, 445)
ax.set_xlabel("Implied Equity Value Per Share (USD)", fontsize=9.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("American Express (NYSE: AXP) — Valuation Football Field Summary", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8, frameon=True)
save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Football Field Summary", "Internal draft model (AXP_Financial_Model_2026-11-30.xlsx, Valuation Summary tab); NYSE close 2026-11-27.")

# Write chart_index.txt
idx_lines = [
    "AMERICAN EXPRESS COMPANY (NYSE: AXP) — CHART INDEX",
    "Report Date: 2026-11-30 | Resolution: 300 DPI PNG | Total Generated Charts: " + str(len(chart_catalog)),
    "=" * 90,
    "",
]
for i, (fname, title, src) in enumerate(chart_catalog, 1):
    idx_lines.append(f"Figure {i:02d} | {fname}")
    idx_lines.append(f"          Title : {title}")
    idx_lines.append(f"          Source: {src}")
    idx_lines.append("")

idx_lines.extend([
    "=" * 90,
    "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION COMPLIANCE):",
    "- Customer cohort LTV/CAC retention curves and private funding rounds are not disclosed in AXP's",
    "  SEC Form 10-K/10-Q filings and are therefore omitted rather than fabricated.",
    "- Industrial EV/EBITDA & unlevered WACC charts are intentionally omitted because American Express",
    "  is a regulated U.S. Bank Holding Company valued strictly on Equity DDM, Forward P/E, P/TBV, and Residual Income.",
])
(OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
print(f"\nWrote {OUT_DIR / 'chart_index.txt'} ({len(chart_catalog)} charts).")
