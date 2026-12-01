#!/usr/bin/env python3
"""
Blackstone Inc. (NYSE: BX) — Task 4 Institutional Chart Suite Generator
Produces 20 publication-grade 300 DPI PNG charts + chart_index.txt directly from:
  - research/companies/BX/data/model_summary.json (recalculated Excel single source of truth)
  - research/companies/BX/data/bx_price_history.csv, gspc_price_history.csv, xlf_price_history.csv
  - Primary SEC Q3 2026 & FY2025 filings
"""

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates

DATA_DIR = Path("research/companies/BX/data")
CHART_DIR = Path("research/companies/BX/reports/charts")
CHART_DIR.mkdir(parents=True, exist_ok=True)

with open(DATA_DIR / "model_summary.json") as f:
    M = json.load(f)

# Institutional Styling (Calibri-compatible clean sans-serif, Navy/Steel/Gold/Slate palette)
plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E5E5",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 8.5,
    "ytick.labelsize": 8.5,
    "legend.fontsize": 8.5,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

NAVY = "#1F4E79"
BLUE = "#2E75B6"
STEEL = "#5B9BD5"
LIGHT_BLUE = "#9DC3E6"
GOLD = "#C59B27"
AMBER = "#ED7D31"
GREEN = "#2E7D32"
RED = "#C00000"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"

S = M["series"]
YRS_FULL = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
YRS_SHORT = ["21A", "22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
CHART_LOG = []

def save_fig(fig, filename, fig_num, title, source):
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=7.5, color="#555555", style="italic")
    fig.text(0.99, 0.008, "DRAFT — INTERNAL REVIEW ONLY", fontsize=7.0, color="#888888", ha="right")
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18, facecolor="white")
    plt.close(fig)
    CHART_LOG.append((fig_num, filename, title, source))
    print(f"Saved {filename}")

# ── CHART 01: Figure 1 — 24-Month Stock Price Performance vs. S&P 500 & XLF ──
bx_df = pd.read_csv(DATA_DIR / "bx_price_history.csv", index_col=0, parse_dates=True)
sp_df = pd.read_csv(DATA_DIR / "gspc_price_history.csv", index_col=0, parse_dates=True)
xlf_df = pd.read_csv(DATA_DIR / "xlf_price_history.csv", index_col=0, parse_dates=True)
bx_df.index = pd.to_datetime(bx_df.index, utc=True).tz_localize(None)
sp_df.index = pd.to_datetime(sp_df.index, utc=True).tz_localize(None)
xlf_df.index = pd.to_datetime(xlf_df.index, utc=True).tz_localize(None)

cutoff = pd.Timestamp("2024-11-27")
b2 = bx_df.loc[bx_df.index >= cutoff, "Close"]
s2 = sp_df.loc[sp_df.index >= cutoff, "Close"].reindex(b2.index).ffill()
x2 = xlf_df.loc[xlf_df.index >= cutoff, "Close"].reindex(b2.index).ffill()

fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.plot(b2.index, b2.values, color=NAVY, lw=2.2, label=f"Blackstone (BX): ${M['current_price']:.2f}")
ax1.axhline(M["target_rounded"], color=GOLD, ls="--", lw=1.5, label=f"12M Target Price: ${M['target_rounded']} (+5.0%)")
ax1.axhline(M["week52_high"], color=GREEN, ls=":", lw=1.0, alpha=0.7, label=f"52W High: ${M['week52_high']:.2f}")
ax1.axhline(M["week52_low"], color=RED, ls=":", lw=1.0, alpha=0.7, label=f"52W Low: ${M['week52_low']:.2f}")
ax1.set_ylabel("BX Share Price ($ USD)", color=NAVY, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.grid(True, alpha=0.5)

ax2 = ax1.twinx()
b_idx = (b2 / b2.iloc[0]) * 100
s_idx = (s2 / s2.iloc[0]) * 100
x_idx = (x2 / x2.iloc[0]) * 100
ax2.plot(s2.index, s_idx.values, color=SLATE, lw=1.3, ls="-.", alpha=0.85, label="S&P 500 (Rebased = 100)")
ax2.plot(x2.index, x_idx.values, color=STEEL, lw=1.3, ls=":", alpha=0.9, label="XLF Financials ETF (Rebased = 100)")
ax2.set_ylabel("Benchmarks Rebased (Nov 2024 = 100)", color=SLATE)

ax1.set_title("Blackstone Inc. (NYSE: BX) — 24-Month Share Price vs. S&P 500 & XLF", color=NAVY, pad=10)
ax1.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=7.5, ncol=2)
save_fig(fig, "chart_01_stock_price_performance.png", 1,
         "Blackstone Inc. (NYSE: BX) — 24-Month Share Price vs. S&P 500 & XLF",
         "Yahoo Finance (yfinance) daily closes through November 27, 2026; internal draft target.")

# ── CHART 02: Total AUM & Fee-Earning AUM Trajectory (FY21A–FY31E) ──
aum_vals = [S["aum_total"][y] / 1000 for y in YRS_FULL]
feaum_vals = [S["feaum_total"][y] / 1000 for y in YRS_FULL]
x = np.arange(len(YRS_SHORT))
fig, ax = plt.subplots(figsize=(8.2, 4.4))
w = 0.38
b_a = ax.bar(x - w/2, aum_vals, width=w, color=NAVY, label="Total AUM ($B)")
b_f = ax.bar(x + w/2, feaum_vals, width=w, color=STEEL, label="Fee-Earning AUM ($B)")
ax.axvline(4.5, color=GOLD, ls="--", lw=1.2)
ax.text(4.6, max(aum_vals)*0.96, "Forecast →", color=GOLD, fontsize=8.5, fontweight="bold")
for i in [0, 4, 6, 10]:
    ax.text(x[i]-w/2, aum_vals[i]+25, f"${aum_vals[i]:,.0f}B", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.text(x[i]+w/2, feaum_vals[i]+25, f"${feaum_vals[i]:,.0f}B", ha="center", fontsize=7.5, color=BLUE)
ax.set_xticks(x); ax.set_xticklabels(YRS_SHORT)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Blackstone Total AUM & Fee-Earning AUM Trajectory (FY2021A–FY2031E)", color=NAVY, pad=10)
ax.set_ylim(0, max(aum_vals)*1.16)
ax.grid(True, axis="y", alpha=0.5)
ax.legend(loc="upper left", frameon=True)
save_fig(fig, "chart_02_total_aum_trajectory.png", 2,
         "Blackstone Total AUM & Fee-Earning AUM Trajectory (FY2021A–FY2031E)",
         "Blackstone FY2025 10-K, Q3 2026 Earnings Release, and internal Base Case model [ASSUMPTION].")

# ── CHART 03 (CORE PRIORITY): Total AUM by Operating Segment (Stacked Area) ──
re_a = [S["aum_re"][y]/1000 for y in YRS_FULL]
pe_a = [S["aum_pe"][y]/1000 for y in YRS_FULL]
ci_a = [S["aum_ci"][y]/1000 for y in YRS_FULL]
ma_a = [S["aum_ma"][y]/1000 for y in YRS_FULL]
fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.stackplot(x, ci_a, pe_a, re_a, ma_a,
             labels=["Credit & Insurance (BXCI)", "Private Equity (incl. BIP/BXPE)", "Real Estate", "Multi-Asset Investing (BXMA)"],
             colors=[NAVY, BLUE, GOLD, LIGHT_BLUE], alpha=0.92)
ax.axvline(4.5, color="white", ls="--", lw=1.4)
ax.text(4.6, 2150, "Forecast →", color=NAVY, fontsize=8.5, fontweight="bold", bbox=dict(facecolor="white", alpha=0.8, edgecolor="none"))
ax.set_xticks(x); ax.set_xticklabels(YRS_SHORT)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Total Assets Under Management (AUM) by Operating Segment (FY2021A–FY2031E)", color=NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.4)
ax.legend(loc="upper left", frameon=True, facecolor="white")
save_fig(fig, "chart_03_segment_aum_stacked_area.png", 3,
         "Total Assets Under Management (AUM) by Operating Segment (FY2021A–FY2031E)",
         "Blackstone FY2025 10-K, Q4 2022/2023/2025 & Q3 2026 Releases, and internal Base Case model [ASSUMPTION].")

# ── CHART 04 (CORE PRIORITY): Segment Management Fees (Stacked Bar) + Fee Rates ──
m_re = [S["mgmt_re"][y] for y in YRS_FULL]
m_pe = [S["mgmt_pe"][y] for y in YRS_FULL]
m_ci = [S["mgmt_ci"][y] for y in YRS_FULL]
m_ma = [S["mgmt_ma"][y] for y in YRS_FULL]
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3), gridspec_kw={"width_ratios": [2.2, 1.0]})
ax1.bar(x, m_pe, color=NAVY, label="Private Equity")
ax1.bar(x, m_re, bottom=m_pe, color=GOLD, label="Real Estate")
b2_sum = np.array(m_pe) + np.array(m_re)
ax1.bar(x, m_ci, bottom=b2_sum, color=BLUE, label="Credit & Insurance")
b3_sum = b2_sum + np.array(m_ci)
ax1.bar(x, m_ma, bottom=b3_sum, color=LIGHT_BLUE, label="Multi-Asset (BXMA)")
ax1.axvline(4.5, color=RED, ls="--", lw=1.0, alpha=0.7)
ax1.set_xticks(x); ax1.set_xticklabels(YRS_SHORT, fontsize=8)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax1.set_title("Segment Management Fees, Net ($M)", color=NAVY, fontsize=11)
ax1.grid(True, axis="y", alpha=0.4)
ax1.legend(loc="upper left", fontsize=7.5, frameon=True)

segs = ["Private\nEquity", "Real\nEstate", "Credit &\nInsurance", "Multi-\nAsset", "Blended\nFirm"]
bps = [107, 94, 66, 66, 86]
cols_b = [NAVY, GOLD, BLUE, LIGHT_BLUE, SLATE]
bars = ax2.barh(segs, bps, color=cols_b)
ax2.invert_yaxis()
for bar, v in zip(bars, bps):
    ax2.text(v + 2, bar.get_y() + bar.get_height()/2, f"{v} bps", va="center", fontsize=8.5, fontweight="bold")
ax2.set_xlim(0, 130)
ax2.set_title("FY2025 Base Fee Rate (bps)", color=NAVY, fontsize=11)
ax2.grid(True, axis="x", alpha=0.4)
fig.suptitle("Blackstone Management Fee Mix by Segment & Annualized Base Fee Rates", color=NAVY, fontsize=12.5, fontweight="bold", y=1.01)
save_fig(fig, "chart_04_segment_fee_rates_mix.png", 4,
         "Blackstone Management Fee Mix by Segment & Annualized Base Fee Rates",
         "Blackstone FY2025 10-K (p. 84) & Base Case model [ASSUMPTION]. (Note: 10-K does not disclose geographic revenue splits.)")

# ── CHART 05: Perpetual Capital AUM & % of Total AUM ──
perp = [S["perp_aum"][y]/1000 for y in YRS_FULL]
perp_pct = [(S["perp_aum"][y]/S["aum_total"][y])*100 for y in YRS_FULL]
fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
ax1.bar(x, perp, color=BLUE, width=0.58, label="Perpetual Capital AUM ($B)")
ax1.axvline(4.5, color=GOLD, ls="--", lw=1.2)
ax1.set_ylabel("Perpetual Capital AUM ($B)", color=BLUE, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax1.set_xticks(x); ax1.set_xticklabels(YRS_SHORT)
ax1.grid(True, axis="y", alpha=0.4)
ax2 = ax1.twinx()
ax2.plot(x, perp_pct, color=GOLD, marker="o", lw=2.2, label="% of Total AUM (RHS)")
ax2.set_ylabel("Perpetual Capital % of Total AUM", color=GOLD, fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(25, 55)
for i in [0, 4, 6, 10]:
    ax1.text(x[i], perp[i]+22, f"${perp[i]:,.0f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.set_title("Perpetual Capital Flywheel — AUM ($B) & Share of Total AUM (FY2021A–FY2031E)", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True)
save_fig(fig, "chart_05_perpetual_capital_flywheel.png", 5,
         "Perpetual Capital Flywheel — AUM ($B) & Share of Total AUM (FY2021A–FY2031E)",
         "Blackstone Q3 2026 & Q4 2025 Releases ($562.3B Q3'26 Perpetual AUM; 47.4% of FEAUM) & Base Case model [ASSUMPTION].")

# ── CHART 06: Q3'26 LTM Inflows, Deployment & Realizations by Segment ──
segs6 = ["Credit &\nInsurance", "Private\nEquity", "Real\nEstate", "Multi-Asset\nInvesting"]
inflows = [142.8, 77.8, 29.6, 21.4]
deploy  = [62.1,  50.7, 24.4,  4.8]
realiz  = [68.2,  46.2, 29.3,  3.3]
x6 = np.arange(len(segs6))
fig, ax = plt.subplots(figsize=(8.2, 4.3))
w6 = 0.26
ax.bar(x6 - w6, inflows, w6, color=NAVY, label="LTM Inflows ($271.6B Total)")
ax.bar(x6,      deploy,  w6, color=STEEL, label="LTM Deployment ($142.0B Total)")
ax.bar(x6 + w6, realiz,  w6, color=GOLD, label="LTM Realizations ($147.0B Total)")
for i in range(4):
    ax.text(x6[i]-w6, inflows[i]+2.5, f"${inflows[i]:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(x6[i],    deploy[i]+2.5,  f"${deploy[i]:.1f}B",  ha="center", fontsize=7.5, color=BLUE)
    ax.text(x6[i]+w6, realiz[i]+2.5,  f"${realiz[i]:.1f}B",  ha="center", fontsize=7.5, color="#8C6D14")
ax.set_xticks(x6); ax.set_xticklabels(segs6)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylim(0, 165)
ax.set_title("Q3 2026 LTM Capital Velocity — Inflows, Deployment & Realizations by Segment", color=NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.4)
ax.legend(loc="upper right", frameon=True)
save_fig(fig, "chart_06_inflows_deployment_realizations.png", 6,
         "Q3 2026 LTM Capital Velocity — Inflows, Deployment & Realizations by Segment",
         "Blackstone Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed October 22, 2026), p. 5.")

# ── CHART 07: Fee-Related Earnings (FRE) & FRE Margin Trajectory ──
fre_v = [S["fre"][y] for y in YRS_FULL]
frem_v = [S["fre_margin"][y]*100 for y in YRS_FULL]
fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
ax1.bar(x, fre_v, color=NAVY, width=0.58, label="Fee-Related Earnings ($M)")
ax1.axvline(4.5, color=GOLD, ls="--", lw=1.2)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax1.set_ylabel("Fee-Related Earnings ($M)", color=NAVY, fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(YRS_SHORT)
ax1.set_ylim(0, max(fre_v)*1.18)
ax1.grid(True, axis="y", alpha=0.4)
for i in [0, 4, 6, 10]:
    ax1.text(x[i], fre_v[i]+220, f"${fre_v[i]:,.0f}M", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x, frem_v, color=AMBER, marker="s", lw=2.2, label="FRE Operating Margin % (RHS)")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(45, 68)
ax2.set_ylabel("FRE Margin (%)", color=AMBER, fontweight="bold")
ax1.set_title("Fee-Related Earnings (FRE) Growth & Operating Margin (FY2021A–FY2031E)", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True)
save_fig(fig, "chart_07_fre_and_margin_trajectory.png", 7,
         "Fee-Related Earnings (FRE) Growth & Operating Margin (FY2021A–FY2031E)",
         "Blackstone SEC filings (FY21A–FY25A) and internal Base Case model [ASSUMPTION].")

# ── CHART 08: 9M'26 YTD vs 9M'25 YTD Segment FRE Comparison ──
segs8 = ["Private\nEquity", "Real\nEstate", "Credit &\nInsurance", "Multi-Asset\n(BXMA)"]
fre_9m25 = [1387.3, 1578.3, 1044.7, 191.9]
fre_9m26 = [1932.7, 1659.4, 1065.0, 246.3]
yoy8 = ["+39%", "+5%", "+2%", "+28%"]
x8 = np.arange(4)
fig, ax = plt.subplots(figsize=(8.0, 4.2))
ax.bar(x8 - 0.19, fre_9m25, 0.36, color=LIGHT_BLUE, label="9M 2025 YTD FRE ($4,202M Total)")
ax.bar(x8 + 0.19, fre_9m26, 0.36, color=NAVY, label="9M 2026 YTD FRE ($4,903M Total, +17%)")
for i in range(4):
    ax.text(x8[i]+0.19, fre_9m26[i]+40, f"${fre_9m26[i]:,.0f}M\n({yoy8[i]})", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(x8); ax.set_xticklabels(segs8)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax.set_ylim(0, 2350)
ax.set_title("9M 2026 YTD vs. 9M 2025 YTD Fee-Related Earnings (FRE) by Segment", color=NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.4)
ax.legend(loc="upper right", frameon=True)
save_fig(fig, "chart_08_segment_fre_composition.png", 8,
         "9M 2026 YTD vs. 9M 2025 YTD Fee-Related Earnings (FRE) by Segment",
         "Blackstone Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed October 22, 2026), pp. 10–13.")

# ── CHART 09: Headline DE vs. Strictly SBC-Expensed Economic DE ──
hde = [S["headline_de"][y] for y in YRS_FULL]
ede = [S["econ_de"][y] for y in YRS_FULL]
sbc_pct_de = [(abs(S["sbc_pretax"][y]) / S["headline_de"][y])*100 for y in YRS_FULL]
fig, ax1 = plt.subplots(figsize=(8.4, 4.4))
w9 = 0.38
ax1.bar(x - w9/2, hde, w9, color=STEEL, label="Headline DE (Excl. SBC, Mgmt Non-GAAP)")
ax1.bar(x + w9/2, ede, w9, color=NAVY, label="SBC-Adjusted Economic DE (DCF Cash Flow)")
ax1.axvline(4.5, color=GOLD, ls="--", lw=1.2)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax1.set_ylabel("Distributable Earnings ($M)", color=NAVY, fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(YRS_SHORT)
ax1.set_ylim(0, max(hde)*1.20)
ax1.grid(True, axis="y", alpha=0.4)
ax2 = ax1.twinx()
ax2.plot(x, sbc_pct_de, color=RED, marker="o", lw=2.0, label="Pre-Tax SBC % of Headline DE (RHS)")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(0, 32)
ax2.set_ylabel("Pre-Tax SBC % of Headline DE", color=RED, fontweight="bold")
ax1.set_title("Earnings Quality — Headline DE vs. Strictly SBC-Expensed Economic DE", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, fontsize=8)
save_fig(fig, "chart_09_headline_de_vs_sbc_econ_de.png", 9,
         "Earnings Quality — Headline DE vs. Strictly SBC-Expensed Economic DE",
         "Blackstone SEC 10-K/8-K Equity-Based Compensation reconciliations & Base Case DCF model [ASSUMPTION].")

# ── CHART 10: Net Accrued Performance Revenues ($7.26B / $5.84/sh) Breakdown ──
napr_lbls = ["Energy / Transition", "Secondaries (SP)", "BCP Global", "Infrastructure (BIP)", "BREP Global", "Other PE (Core/LS/Asia/BTAS)", "Other RE (BPP/Eur/Asia)", "Multi-Asset (BXMA)", "Credit & Ins. (BXCI)"]
napr_vals = [1271, 1196, 1158, 1100, 521, 1142, 362, 271, 241]
cols10 = [NAVY, NAVY, NAVY, BLUE, GOLD, STEEL, "#E0B94B", LIGHT_BLUE, SLATE]
fig, ax = plt.subplots(figsize=(8.2, 4.4))
bars = ax.barh(napr_lbls, napr_vals, color=cols10)
ax.invert_yaxis()
for bar, v in zip(bars, napr_vals):
    ax.text(v + 20, bar.get_y()+bar.get_height()/2, f"${v:,.0f}M (${v/1243.4:.2f}/sh)", va="center", fontsize=8, fontweight="bold")
ax.set_xlim(0, 1650)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax.set_title("Stored Carry Energy — Q3 2026 Net Accrued Performance Revenues ($7,263M / $5.84/sh)", color=NAVY, pad=10)
ax.grid(True, axis="x", alpha=0.4)
save_fig(fig, "chart_10_napr_backlog_by_strategy.png", 10,
         "Stored Carry Energy — Q3 2026 Net Accrued Performance Revenues ($7,263M / $5.84/sh)",
         "Blackstone Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed October 22, 2026), p. 18.")

# ── CHART 11: Flagship Fund Investment Performance (Q3'26 LTM Appreciation / Returns) ──
strats = ["Infrastructure\n(BIP)", "Corporate\nPrivate Equity", "Multi-Asset\n(Abs. Return)", "Secondaries\n(SP)", "Tactical\nOpps.", "Private Credit\n(Gross)", "Core+\nReal Estate", "Liquid Credit\n(Gross)", "Opportunistic\nReal Estate"]
rets = [28.9, 14.7, 12.8, 9.3, 8.9, 6.7, 4.3, 3.7, -4.0]
cols11 = [GREEN if r >= 10 else (BLUE if r > 0 else RED) for r in rets]
fig, ax = plt.subplots(figsize=(8.4, 4.2))
bars = ax.bar(strats, rets, color=cols11, width=0.6)
ax.axhline(0, color="black", lw=0.9)
for bar, v in zip(bars, rets):
    y_pos = v + 0.8 if v >= 0 else v - 2.2
    ax.text(bar.get_x()+bar.get_width()/2, y_pos, f"{v:+.1f}%", ha="center", fontsize=8, fontweight="bold", color=cols11[bars.index(bar)])
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(-8, 34)
ax.set_title("Q3 2026 LTM Investment Performance Across Flagship Strategies (Gross Appreciation / Return)", color=NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.4)
plt.xticks(fontsize=7.8)
save_fig(fig, "chart_11_fund_performance_benchmarking.png", 11,
         "Q3 2026 LTM Investment Performance Across Flagship Strategies",
         "Blackstone Q3 2026 Earnings Release (p. 4). Net returns: Private Credit +3.9%, Liquid Credit +3.2%, Abs. Return +11.5%.")

# ── CHART 12: Private Wealth & Perpetual Flagship Vehicles ($B AUM & Inception Net Return) ──
pw_names = ["BCRED\n(Direct Lending)", "BIP\n(Infrastructure)", "BPP\n(Core+ RE)", "BREIT\n(Retail RE)", "BXPE\n(Retail PE)", "BXSL\n(Public BDC)", "BXGP\n(GP Stakes)", "BXINFRA\n(Retail Infra)"]
pw_aum = [93.2, 81.0, 57.8, 57.7, 28.5, 16.6, 10.0, 7.4]
pw_irr = [9, 19, 2, 9, 18, 11, 12, 16]
fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
x12 = np.arange(len(pw_names))
ax1.bar(x12, pw_aum, color=NAVY, width=0.55, label="Total Vehicle AUM ($B, Q3'26)")
for i, v in enumerate(pw_aum):
    ax1.text(x12[i], v+2.2, f"${v:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_xticks(x12); ax1.set_xticklabels(pw_names, fontsize=8)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax1.set_ylim(0, 112)
ax1.set_ylabel("Total Vehicle AUM ($B)", color=NAVY, fontweight="bold")
ax1.grid(True, axis="y", alpha=0.4)
ax2 = ax1.twinx()
ax2.plot(x12, pw_irr, color=GOLD, marker="D", lw=2.0, markersize=7, label="Annualized Net Return Since Inception (%, RHS)")
for i, r in enumerate(pw_irr):
    ax2.text(x12[i], r+1.0, f"{r}%", ha="center", fontsize=8, fontweight="bold", color="#9C7810")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(0, 25)
ax2.set_ylabel("Inception-to-Date Annualized Net Return (%)", color="#9C7810", fontweight="bold")
ax1.set_title("Selected Perpetual Capital Flagships — Q3 2026 AUM & Inception Net Returns", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, fontsize=8)
save_fig(fig, "chart_12_private_wealth_platforms.png", 12,
         "Selected Perpetual Capital Flagships — Q3 2026 AUM & Inception Net Returns",
         "Blackstone Q3 2026 Earnings Release (p. 21). BIP shown at fee-paying $81.0B ($91.9B incl. co-invest); BCRED gross AUM ($41.1B NAV).")

# ── CHART 13: Q3'26 LTM GAAP to Non-GAAP DE to SBC-Expensed Economic DE Bridge ──
steps = ["GAAP NI\nto BX", "+ Holdings\n& Fund NCI\n& Taxes", "GAAP\nPretax Inc.", "- Fund VIE\n& Unreal.\nMarks", "+ Equity\nBased\nComp", "- Cash Tax\n& TRA\nPayables", "Headline\nDE\n(Non-GAAP)", "- After-Tax\nSBC\n(Expensed)", "SBC-Adj.\nEconomic\nDE"]
vals13 = [3556, 4595, 8151, -1221, 1603, -830, 7703, -1338, 6364]
is_tot = [True, False, True, False, False, False, True, False, True]
bottoms = []
cur = 0
for v, t in zip(vals13, is_tot):
    if t:
        bottoms.append(0)
        cur = v
    else:
        if v >= 0:
            bottoms.append(cur); cur += v
        else:
            cur += v; bottoms.append(cur)
heights = [abs(v) for v in vals13]
cols13 = [NAVY if t else (GREEN if v > 0 else RED) for v, t in zip(vals13, is_tot)]
cols13[6] = STEEL; cols13[8] = NAVY
fig, ax = plt.subplots(figsize=(9.0, 4.4))
x13 = np.arange(len(steps))
ax.bar(x13, heights, bottom=bottoms, color=cols13, width=0.58)
for i, (v, b, h, t) in enumerate(zip(vals13, bottoms, heights, is_tot)):
    lbl = f"${v:,.0f}M" if t else (f"+${v:,.0f}M" if v > 0 else f"-${abs(v):,.0f}M")
    ax.text(x13[i], b + h + 180, lbl, ha="center", fontsize=7.6, fontweight="bold", color=cols13[i])
ax.set_xticks(x13); ax.set_xticklabels(steps, fontsize=7.6)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax.set_ylim(0, 10200)
ax.set_title("Q3 2026 LTM Earnings Bridge — GAAP Net Income to Headline DE to SBC-Expensed Economic DE", color=NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.4)
save_fig(fig, "chart_13_gaap_vs_nongaap_reconciliation.png", 13,
         "Q3 2026 LTM Earnings Bridge — GAAP Net Income to Headline DE to SBC-Expensed Economic DE",
         "Blackstone Q3 2026 Earnings Release (p. 27 GAAP-to-Non-GAAP Reconciliation) & internal Economic DE adjustment.")

# ── CHART 14: Deconsolidated Corporate Balance Sheet Bridge (Q3'26) ──
bs_steps = ["Corporate\nCash", "+ Corp Treas &\nOther Inv.", "+ GP / Fund\nCo-Inv.", "+ Net Accrued\nPerf. (NAPR)", "Total Cash &\nNet Inv.", "- Corp Debt\n(Par, ex-VIE)", "- 25% NAPR\nTax Haircut", "Deconsol.\nNet BS Value"]
bs_vals = [3038, 10155, 3061, 7263, 23517, -13076, -1816, 8625]
bs_tot = [False, False, False, False, True, False, False, True]
b14, cur = [], 0
for v, t in zip(bs_vals, bs_tot):
    if t: b14.append(0); cur = v
    else:
        if v >= 0: b14.append(cur); cur += v
        else: cur += v; b14.append(cur)
h14 = [abs(v) for v in bs_vals]
c14 = [STEEL if not t and v > 0 else (RED if not t and v < 0 else (BLUE if i == 4 else NAVY)) for i, (v, t) in enumerate(zip(bs_vals, bs_tot))]
fig, ax = plt.subplots(figsize=(8.8, 4.3))
x14 = np.arange(len(bs_steps))
ax.bar(x14, h14, bottom=b14, color=c14, width=0.58)
for i, (v, b, h, t) in enumerate(zip(bs_vals, b14, h14, bs_tot)):
    lbl = f"${v:,.0f}M\n(${v/1243.4:.2f}/sh)" if t else (f"+${v:,.0f}M" if v > 0 else f"-${abs(v):,.0f}M")
    ax.text(x14[i], b + h + 500, lbl, ha="center", fontsize=7.6, fontweight="bold", color=c14[i])
ax.set_xticks(x14); ax.set_xticklabels(bs_steps, fontsize=8)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax.set_ylim(0, 27500)
ax.set_title("Q3 2026 Deconsolidated Corporate Balance Sheet Bridge (Excludes Fund VIEs)", color=NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.4)
save_fig(fig, "chart_14_deconsolidated_balance_sheet.png", 14,
         "Q3 2026 Deconsolidated Corporate Balance Sheet Bridge (Excludes Fund VIEs)",
         "Blackstone Q3 2026 Earnings Release (pp. 17 & 31); 25% realization tax haircut on NAPR [ASSUMPTION].")

# ── CHART 15: Corporate Senior Notes Maturity Profile (Pro Forma Nov 2026 $1.1B Notes) ──
mat_yrs = ["2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034", "2036", "2042–47", "2049–52"]
# From FY25 10-K Senior Notes schedule (2026 €600M matured Oct 5, 2026) + Nov 2, 2026 8-K ($600M 2031 + $500M 2033); EUR converted ~1.08
mat_amt = [900, 650, 648, 1100, 1100, 1300, 1400, 1290, 600, 1400, 2350]
fig, ax = plt.subplots(figsize=(8.2, 4.1))
bars = ax.bar(mat_yrs, mat_amt, color=NAVY, width=0.6)
bars[4].set_color(GOLD); bars[6].set_color(GOLD)  # highlight Nov 2026 new issuances included
for bar, v in zip(bars, mat_amt):
    ax.text(bar.get_x()+bar.get_width()/2, v+45, f"${v:,.0f}M", ha="center", fontsize=7.8, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax.set_ylim(0, 2750)
ax.set_title("Pro Forma Corporate Senior Notes Maturity Ladder (A+/A+ Rated, incl. Nov 2026 $1.1B Notes)", color=NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.4)
from matplotlib.patches import Patch
ax.legend(handles=[Patch(color=NAVY, label="Existing Senior Notes (10-K)"), Patch(color=GOLD, label="Includes Nov 2026 $1.1B Issuance ($600M '31 / $500M '33)")], loc="upper left", frameon=True, fontsize=8)
save_fig(fig, "chart_15_debt_maturity_profile.png", 15,
         "Pro Forma Corporate Senior Notes Maturity Ladder (A+/A+ Rated)",
         "Blackstone FY2025 10-K (Senior Notes Schedule) & Nov 2, 2026 Form 8-K ($1.1B 5.65%/5.90% Senior Notes). Excludes VIE debt.")

# ── CHART 16: Variable Dividend per Share & Total DE Share Count Dilution ──
divs = [S["div_ps"][y] for y in YRS_FULL]
shs  = [S["de_shares"][y] for y in YRS_FULL]
fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
ax1.bar(x, divs, color=GREEN, alpha=0.85, width=0.55, label="Variable Dividend per Common Share ($/sh)")
ax1.axvline(4.5, color=GOLD, ls="--", lw=1.2)
for i in [0, 4, 6, 10]:
    ax1.text(x[i], divs[i]+0.22, f"${divs[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax1.set_xticks(x); ax1.set_xticklabels(YRS_SHORT)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
ax1.set_ylim(0, 10.8)
ax1.set_ylabel("Variable Dividend per Share ($)", color=GREEN, fontweight="bold")
ax1.grid(True, axis="y", alpha=0.4)
ax2 = ax1.twinx()
ax2.plot(x, shs, color=NAVY, marker="o", lw=2.1, label="Total Economic DE Shares (M, RHS)")
ax2.set_ylim(1160, 1320)
ax2.set_ylabel("Total Distributable Earnings Shares (M)", color=NAVY, fontweight="bold")
ax1.set_title("Variable Dividend Trajectory (~85% Payout) & Total DE Share Count (FY2021A–FY2031E)", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, fontsize=8)
save_fig(fig, "chart_16_variable_dividend_capital_return.png", 16,
         "Variable Dividend Trajectory (~85% Payout) & Total DE Share Count (FY2021A–FY2031E)",
         "Blackstone SEC 8-K/10-K dividend & share summaries and internal Base Case model [ASSUMPTION].")

# ── CHART 17: Alternative Asset Manager Peer Valuation Multiples (P / FY2027E DE) ──
peers_sorted = sorted(M["peers"], key=lambda p: p["p_fy27"], reverse=True)
tks = [p["ticker"] for p in peers_sorted]
mults = [p["p_fy27"] for p in peers_sorted]
cols17 = [GOLD if t == "BX" else NAVY for t in tks]
fig, ax = plt.subplots(figsize=(8.2, 4.3))
bars = ax.bar(tks, mults, color=cols17, width=0.58)
ax.axhline(M["peer_median_fy27_pde"], color=RED, ls="--", lw=1.4, label=f"All-8 Peer Median: {M['peer_median_fy27_pde']:.1f}x")
ax.axhline(M["feecentric_fy27_pde"], color=GREEN, ls="-.", lw=1.4, label=f"Fee-Centric Subset Mean (BAM/ARES/TPG): {M['feecentric_fy27_pde']:.1f}x")
for bar, v in zip(bars, mults):
    ax.text(bar.get_x()+bar.get_width()/2, v+0.45, f"{v:.1f}x", ha="center", fontsize=8.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
ax.set_ylim(0, 29)
ax.set_title("Alternative Asset Manager Peer Valuation — P / FY2027E Distributable Earnings (DE)", color=NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.4)
ax.legend(loc="upper right", frameon=True)
save_fig(fig, "chart_17_peer_valuation_multiples.png", 17,
         "Alternative Asset Manager Peer Valuation — P / FY2027E Distributable Earnings (DE)",
         "Yahoo Finance (2026-11-27 closes & consensus FY27E DE/ANI); BX at 17.1x internal Base Case ($7.14/sh; 16.6x cons.).")

# ── CHART 18: Peer Positioning Matrix — FRE Margin vs. P/FY27E DE (Bubble = AUM) ──
fig, ax = plt.subplots(figsize=(8.2, 4.5))
for p in M["peers"]:
    is_bx = p["ticker"] == "BX"
    ax.scatter(p["fre_margin"]*100, p["p_fy27"], s=p["aum_b"]*0.45,
               color=GOLD if is_bx else BLUE, edgecolors=NAVY, lw=1.8 if is_bx else 1.0, alpha=0.82, zorder=5 if is_bx else 3)
    dx = 0.8 if p["ticker"] not in ("BAM", "APO") else (-3.2 if p["ticker"] == "APO" else 1.2)
    dy = 0.9 if p["ticker"] not in ("BN", "OWL") else -1.3
    ax.annotate(f"{p['ticker']} (${p['aum_b']:,.0f}B)", (p["fre_margin"]*100, p["p_fy27"]),
                xytext=(p["fre_margin"]*100 + dx, p["p_fy27"] + dy),
                fontsize=8.2, fontweight="bold" if is_bx else "normal", color=NAVY)
ax.set_xlabel("Fee-Related Earnings (FRE) Margin (%)", fontweight="bold")
ax.set_ylabel("Forward P / FY2027E DE Multiple (x)", fontweight="bold")
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.0fx"))
ax.set_xlim(38, 76); ax.set_ylim(5, 28)
ax.set_title("Peer Positioning — FRE Operating Margin vs. P/FY2027E DE (Bubble Size = Q3'26 AUM)", color=NAVY, pad=10)
ax.grid(True, alpha=0.4)
save_fig(fig, "chart_18_peer_scale_margin_scatter.png", 18,
         "Peer Positioning — FRE Operating Margin vs. P/FY2027E DE (Bubble Size = Q3'26 AUM)",
         "Peer Q3 2026 SEC Earnings Releases & Yahoo Finance market data as of November 27, 2026.")

# ── CHART 28 (CORE PRIORITY): DCF 2-Way Sensitivity Heatmap (Ke vs. Terminal g) ──
grid = np.array(M["dcf_sens_grid"])
ke_lbls = [f"{v*100:.2f}%" for v in M["dcf_sens_ke"]]
g_lbls  = [f"{v*100:.2f}%" for v in M["dcf_sens_g"]]
fig, ax = plt.subplots(figsize=(8.0, 4.5))
im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=90, vmax=165)
ax.set_xticks(np.arange(5)); ax.set_xticklabels(g_lbls, fontweight="bold")
ax.set_yticks(np.arange(5)); ax.set_yticklabels(ke_lbls, fontweight="bold")
ax.set_xlabel("Terminal Growth Rate (Perpetuity g)", fontweight="bold", labelpad=6)
ax.set_ylabel("CAPM Cost of Equity (Ke)", fontweight="bold", labelpad=6)
for i in range(5):
    for j in range(5):
        val = grid[i, j]
        is_c = (i == 2 and j == 2)
        txt = f"${val:.2f}\n(Base)" if is_c else f"${val:.2f}"
        ax.text(j, i, txt, ha="center", va="center",
                fontsize=9 if is_c else 8.8, fontweight="bold" if is_c else "normal",
                color="black", bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor=NAVY, lw=1.8) if is_c else None)
cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
cbar.set_label("Implied Intrinsic Share Price ($)", fontsize=9)
ax.set_title("Equity DCF Sensitivity Heatmap (SBC Strictly Expensed) — Ke vs. Terminal Growth (g)", color=NAVY, pad=10)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", 19,
         "Equity DCF Sensitivity Heatmap (SBC Strictly Expensed) — Ke vs. Terminal Growth (g)",
         "Internal draft model BX_Financial_Model_2026-11-30.xlsx (DCF!A55:F60); Base Ke=11.44%, g=4.50%, Spot=$121.96.")

# ── CHART 32 (CORE PRIORITY): Valuation Football Field ──
ff_labels = [
    "Bear / Base / Bull\nScenarios (20/60/20)",
    "52-Week Trading\nRange (NYSE: BX)",
    "P / FY27E FRE\nCross-Check (18x–25x)",
    "DCF Exit Multiple\nCross-Check (17.5x)",
    "Trading Comps\n(25% Wt: 15x–21.5x DE)",
    "Sum-of-the-Parts\n(35% Wt: FRE+PRE+BS)",
    "Equity DCF (SBC Exp.)\n(40% Wt: Ke 11.44%)",
    "Blended 12M Target\n(40/35/25 Weighted)",
]
lows  = [75.00, 101.73, 102.60, 119.45, 107.12, 109.96, 105.66, 107.53]
mids  = [128.00, 121.96, 122.55, 132.72, 132.11, 135.66, 119.12, 128.00]
highs = [206.00, 165.14, 142.50, 145.99, 153.54, 161.36, 138.77, 150.37]
cols32 = [LIGHT_GREY, "#D9E1F2", "#BDD7EE", "#BDD7EE", STEEL, BLUE, NAVY, GOLD]

fig, ax = plt.subplots(figsize=(8.8, 5.0))
y32 = np.arange(len(ff_labels))
for i in range(len(ff_labels)):
    ax.barh(y32[i], highs[i]-lows[i], left=lows[i], height=0.55, color=cols32[i], edgecolor=NAVY, lw=0.9)
    ax.plot(mids[i], y32[i], marker="D", color="white" if cols32[i] in (NAVY, BLUE) else NAVY, markersize=5.5, zorder=6)
    ax.text(lows[i]-2.5, y32[i], f"${lows[i]:.0f}", ha="right", va="center", fontsize=8, fontweight="bold", color=SLATE)
    ax.text(highs[i]+2.5, y32[i], f"${highs[i]:.0f}", ha="left", va="center", fontsize=8, fontweight="bold", color=SLATE)
    ax.text(mids[i], y32[i]+0.36, f"${mids[i]:.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)

ax.axvline(M["current_price"], color=RED, ls="--", lw=1.7, label=f"Current Price (2026-11-27): ${M['current_price']:.2f}")
ax.axvline(M["target_rounded"], color=GREEN, ls="-", lw=1.8, label=f"12M Target Price (HOLD): ${M['target_rounded']} (+5.0%)")
ax.set_yticks(y32); ax.set_yticklabels(ff_labels, fontsize=8.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlim(55, 225)
ax.set_title("Blackstone Inc. (NYSE: BX) — Multi-Methodology Valuation Football Field", color=NAVY, pad=12)
ax.grid(True, axis="x", alpha=0.4)
ax.legend(loc="lower right", frameon=True, facecolor="white")
save_fig(fig, "chart_32_valuation_football_field.png", 20,
         "Blackstone Inc. (NYSE: BX) — Multi-Methodology Valuation Football Field",
         "Internal draft model BX_Financial_Model_2026-11-30.xlsx (Valuation Summary & DCF tabs) and yfinance (2026-11-27).")

# ── Write chart_index.txt ──
idx_lines = [
    "BLACKSTONE INC. (NYSE: BX) — CHART INDEX (300 DPI PNG SUITE)",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($121.96) | Target: $128 (HOLD)",
    "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    "=" * 95,
    "",
]
for fnum, fname, title, src in CHART_LOG:
    idx_lines.append(f"Figure {fnum:02d} | {fname}")
    idx_lines.append(f"          Title : {title}")
    idx_lines.append(f"          Source: {src}")
    idx_lines.append("")
idx_lines.extend([
    "=" * 95,
    "DISCLOSURE & NO-FABRICATION NOTES:",
    "- Geographic revenue chart omitted as standalone geography split: Blackstone Inc. does not",
    "  disclose GAAP revenue breakdown by geographic region in its FY2025 Form 10-K or Q3 2026",
    "  Form 10-Q; per the no-fabrication rule, chart_04 presents disclosed Segment Management",
    "  Fees and FY2025 Annualized Base Management Fee Rates (bps) instead.",
    "- Private cohort / customer-level retention charts omitted (not disclosed in primary filings).",
    f"- Total publication-grade 300 DPI PNG charts generated: {len(CHART_LOG)}",
])
(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
print(f"Generated {len(CHART_LOG)} charts + chart_index.txt successfully!")
