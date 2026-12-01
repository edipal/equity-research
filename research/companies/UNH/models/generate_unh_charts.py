#!/usr/bin/env python3
"""
Generate 22 institutional-grade 300 DPI PNG charts + chart_index.txt for UnitedHealth Group (UNH)
directly from model_snapshot.json and verified yfinance CSVs.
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

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/UNH")
CHARTS_DIR = BASE / "reports/charts"
CHARTS_DIR.mkdir(parents=True, exist_ok=True)
SNAP = json.loads((BASE / "data/model_snapshot.json").read_text())

M = SNAP["meta"]
V = SNAP["valuation"]
IS = SNAP["is"]
SEG = SNAP["segments"]
CF = SNAP["cf"]
BS = SNAP["bs"]
UFCF = SNAP["ufcf_5y"]
PEERS = SNAP["peers"]
SWG = SNAP["sensitivity_wacc_g"]

# Global institutional styling
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
LIGHT = "#9DC3E6"
SLATE = "#595959"
GRAY = "#A6A6A6"
RED = "#C00000"
GREEN = "#385723"
GOLD = "#BF9000"
TEAL = "#2F8F9D"

FY_YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
FY_SHORT = ["22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E"]
BS_YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

CHART_LOG = []


def save_chart(fig, fname: str, title: str, source: str):
    fig.text(0.01, 0.01, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#666666", style="italic")
    path = CHARTS_DIR / fname
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    CHART_LOG.append((fname, title, source))
    print(f"Saved {fname}")


def vlist(d: dict, keys=FY_YEARS, scale=1.0):
    return [d[k] * scale for k in keys]


# -------------------------------------------------------------------------
# 1. chart_01_stock_price_vs_benchmarks.png (Page 1 Figure 1)
# -------------------------------------------------------------------------
unh_df = pd.read_csv(BASE / "data/price_history_5y.csv", index_col=0, parse_dates=True)
spx_df = pd.read_csv(BASE / "data/bench_GSPC_5y.csv", index_col=0, parse_dates=True)
xlv_df = pd.read_csv(BASE / "data/bench_XLV_5y.csv", index_col=0, parse_dates=True)
for df_ in (unh_df, spx_df, xlv_df):
    df_.index = pd.to_datetime(df_.index, utc=True).tz_convert("America/New_York").tz_localize(None)
unh_27 = unh_df.loc[:"2026-11-27"]
spx_27 = spx_df.loc[:"2026-11-27"]
xlv_27 = xlv_df.loc[:"2026-11-27"]

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.2), gridspec_kw={"height_ratios": [3.2, 1.0]}, sharex=True)
ax1.plot(unh_27.index, unh_27["Close"], color=NAVY, lw=1.8, label="UNH Closing Price ($)")
ax1.axhline(M["target_rounded"], color=GREEN, ls="--", lw=1.3, label=f"12M Target Price (${M['target_rounded']}.00, +28.3%)")
ax1.axhline(M["current_price"], color=RED, ls=":", lw=1.0, label=f"Current Close (${M['current_price']:.2f})")
# Annotate key milestones
ath_dt = unh_27["Close"].idxmax()
ath_px = unh_27["Close"].max()
ax1.annotate(f"Peak ${ath_px:.0f}\n(Nov 2024)", xy=(ath_dt, ath_px), xytext=(ath_dt - pd.Timedelta(days=340), ath_px - 25),
             fontsize=8, fontweight="bold", color=NAVY, arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
low_dt = unh_27.loc["2025-01-01":]["Close"].idxmin()
low_px = unh_27.loc["2025-01-01":]["Close"].min()
ax1.annotate(f"Reset Low ${low_px:.0f}\n(Aug 2025)", xy=(low_dt, low_px), xytext=(low_dt - pd.Timedelta(days=260), low_px - 10),
             fontsize=8, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
ax1.annotate(f"Nov 2026 RADV\nSelloff (${M['current_price']:.2f})", xy=(unh_27.index[-1], M["current_price"]),
             xytext=(unh_27.index[-1] - pd.Timedelta(days=240), 275),
             fontsize=8, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
ax1.set_ylabel("Share Price ($)", fontweight="bold", color=NAVY)
ax1.set_title("UnitedHealth Group (NYSE: UNH) — 5-Year Share Price History & 12M Target Price", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")

# Bottom panel: Relative indexed performance (UNH vs S&P 500 & XLV, Base=100)
common = pd.concat([unh_27["Close"], spx_27["Close"], xlv_27["Close"]], axis=1, keys=["UNH", "SPX", "XLV"]).dropna()
rel = common / common.iloc[0] * 100
ax2.plot(rel.index, rel["UNH"], color=NAVY, lw=1.3, label="UNH")
ax2.plot(rel.index, rel["SPX"], color=GRAY, lw=1.1, label="S&P 500")
ax2.plot(rel.index, rel["XLV"], color=SKY, lw=1.1, label="XLV (Health Care)")
ax2.set_ylabel("Indexed (100)", fontsize=8.5, fontweight="bold", color=SLATE)
ax2.legend(loc="upper left", ncol=3, fontsize=7.5, frameon=False)
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_01_stock_price_vs_benchmarks.png", "UNH 5-Year Stock Price History vs. S&P 500 & XLV", "yfinance market data through 2026-11-27; Analyst 12M Target")

# -------------------------------------------------------------------------
# 2. chart_02_consolidated_revenue_growth.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
revs_b = vlist(IS["revenue"], scale=1e-3)
grs = [np.nan] + [IS["rev_growth"][y] * 100 for y in FY_YEARS[1:]]
colors_bar = [NAVY]*4 + [SKY]*5
bars = ax1.bar(FY_SHORT, revs_b, color=colors_bar, width=0.58, zorder=3)
for b, val in zip(bars, revs_b):
    ax1.text(b.get_x() + b.get_width()/2, val + 8, f"${val:.0f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Consolidated Revenue ($ Billions)", fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(revs_b)*1.18)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax2 = ax1.twinx()
ax2.plot(FY_SHORT[1:], grs[1:], color=RED, marker="o", lw=2.0, markersize=5, label="YoY Growth %")
for x, g in zip(FY_SHORT[1:], grs[1:]):
    ax2.text(x, g + 0.8, f"{g:.1f}%", ha="center", va="bottom", fontsize=8, color=RED, fontweight="bold")
ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=RED)
ax2.set_ylim(-2, 20)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Consolidated GAAP Revenue & YoY Growth Trajectory (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_02_consolidated_revenue_growth.png", "Consolidated GAAP Revenue & YoY Growth (FY22A–FY30E)", "UNH FY24/FY25 10-K; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.4, 4.6))
x = np.arange(len(FY_SHORT))
uhc_b = vlist(SEG["uhc_total"], scale=1e-3)
opt_ext_b = [(SEG["optum_total"][y] + SEG["cons_elim"][y]) / 1e3 for y in FY_YEARS]
elim_abs = [-SEG["cons_elim"][y] / 1e3 for y in FY_YEARS]
ax.stackplot(x, uhc_b, opt_ext_b, colors=[NAVY, SKY], labels=["UnitedHealthcare (Insurance Benefits)", "Optum External (Unaffiliated Services & Rx)"], alpha=0.88)
ax.plot(x, [u + o for u, o in zip(uhc_b, opt_ext_b)], color="#000000", lw=1.8, marker="o", markersize=4, label="Total Consolidated Revenue")
ax.plot(x, elim_abs, color=GOLD, ls="--", lw=1.8, marker="s", markersize=4, label="Intercompany Eliminations (UHC→Optum Memo)")
for xi, tot in zip(x, [u + o for u, o in zip(uhc_b, opt_ext_b)]):
    ax.text(xi, tot + 12, f"${tot:.0f}B", ha="center", fontsize=8, fontweight="bold", color="#000000")
ax.set_xticks(x); ax.set_xticklabels(FY_SHORT)
ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 650)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Revenue by Operating Platform & Intercompany Eliminations (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Operating Platform (Stacked Area, Core Priority)", "UNH FY24/FY25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.4))
us_b = vlist(SEG["geo_us"], scale=1e-3)
intl_b = vlist(SEG["geo_intl"], scale=1e-3)
ax.bar(FY_SHORT, us_b, color=NAVY, width=0.58, label="United States Domestic (>99% Post-2026)")
ax.bar(FY_SHORT, intl_b, bottom=us_b, color=GOLD, width=0.58, label="International / South America (Banmédica HFS)")
for i, (u, it) in enumerate(zip(us_b, intl_b)):
    pct = u / (u + it) * 100
    ax.text(i, u + it + 8, f"{pct:.1f}% US", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
ax.set_ylabel("Revenue ($ Billions)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 640)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Geographic Revenue Mix: U.S. Domestic vs. International Exit (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar, Core Priority)", "UNH FY24/FY25 10-K, Q3 2026 10-Q Note 8; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 5. chart_05_uhc_subsegment_revenue_mix.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.5))
mr_b = vlist(SEG["uhc_mr"], scale=1e-3)
cs_b = vlist(SEG["uhc_cs"], scale=1e-3)
ei_b = [(SEG["uhc_ei_dom"][y] + SEG["uhc_ei_glb"][y])/1e3 for y in FY_YEARS]
ax.bar(FY_SHORT, mr_b, color=NAVY, width=0.58, label="Medicare & Retirement")
ax.bar(FY_SHORT, cs_b, bottom=mr_b, color=BLUE, width=0.58, label="Community & State (Medicaid)")
ax.bar(FY_SHORT, ei_b, bottom=[a+b for a,b in zip(mr_b, cs_b)], color=LIGHT, width=0.58, label="Employer & Individual")
for i, tot in enumerate([a+b+c for a,b,c in zip(mr_b, cs_b, ei_b)]):
    ax.text(i, tot + 6, f"${tot:.0f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_ylabel("UHC Revenue ($ Billions)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 480)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("UnitedHealthcare Revenue Breakdown by Business Line (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_05_uhc_subsegment_revenue_mix.png", "UnitedHealthcare Revenue by Business Line (FY22A–FY30E)", "UNH FY24/FY25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 6. chart_06_optum_subsegment_revenue_mix.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.5))
rx_b = vlist(SEG["optum_rx"], scale=1e-3)
hl_b = vlist(SEG["optum_health"], scale=1e-3)
in_b = vlist(SEG["optum_insight"], scale=1e-3)
ax.bar(FY_SHORT, rx_b, color=NAVY, width=0.58, label="Optum Rx")
ax.bar(FY_SHORT, hl_b, bottom=rx_b, color=TEAL, width=0.58, label="Optum Health")
ax.bar(FY_SHORT, in_b, bottom=[a+b for a,b in zip(rx_b, hl_b)], color=GOLD, width=0.58, label="Optum Insight (incl. Optum Financial FY26E+)")
for i, tot in enumerate([a+b+c for a,b,c in zip(rx_b, hl_b, in_b)]):
    ax.text(i, tot + 6, f"${tot:.0f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_ylabel("Optum Gross Revenue ($ Billions)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 420)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Optum Gross Segment Revenue Breakdown (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_06_optum_subsegment_revenue_mix.png", "Optum Gross Segment Revenue Breakdown (FY22A–FY30E)", "UNH FY24/FY25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 7. chart_07_mcr_and_ocr_trajectory.png
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.0), sharex=True)
mcr_v = vlist(IS["mcr"], scale=100)
ocr_v = vlist(IS["ocr"], scale=100)
ax1.plot(FY_SHORT, mcr_v, color=RED, marker="o", lw=2.2, markersize=6, label="Medical Care Ratio (MCR %)")
ax1.axvspan(2.5, 3.5, color="#FCE4D6", alpha=0.6, label="FY2025 V28 / Utilization Peak")
for i, v in enumerate(mcr_v):
    ax1.text(i, v + 0.35, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
ax1.set_ylabel("MCR (% of Premiums)", fontweight="bold", color=RED)
ax1.set_ylim(80.5, 91.2)
ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
ax1.set_title("Medical Care Ratio (MCR) & Operating Cost Ratio (OCR) Turnaround Trajectory", fontsize=11.5, fontweight="bold", color=NAVY, pad=8)

ax2.plot(FY_SHORT, ocr_v, color=NAVY, marker="s", lw=2.0, markersize=5.5, label="Operating Cost Ratio (OCR %)")
for i, v in enumerate(ocr_v):
    ax2.text(i, v + 0.18, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2.set_ylabel("OCR (% of Revenues)", fontweight="bold", color=NAVY)
ax2.set_ylim(11.8, 15.8)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax2.legend(loc="upper right", fontsize=8, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_07_mcr_and_ocr_trajectory.png", "Medical Care Ratio (MCR) & Operating Cost Ratio (OCR) Trajectory", "UNH FY24/FY25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 8. chart_08_segment_ebit_evolution.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.4, 4.6))
e_uhc = vlist(SEG["ebit_uhc"], scale=1e-3)
e_oh = vlist(SEG["ebit_opt_health"], scale=1e-3)
e_oi = vlist(SEG["ebit_opt_insight"], scale=1e-3)
e_or = vlist(SEG["ebit_opt_rx"], scale=1e-3)
# Handle FY25 Optum Health negative (-0.278B) cleanly
pos_oh = [max(0, v) for v in e_oh]
neg_oh = [min(0, v) for v in e_oh]
ax.bar(FY_SHORT, e_uhc, color=NAVY, width=0.58, label="UnitedHealthcare")
ax.bar(FY_SHORT, pos_oh, bottom=e_uhc, color=TEAL, width=0.58, label="Optum Health")
ax.bar(FY_SHORT, neg_oh, color=RED, width=0.58)
b2 = [a+b for a,b in zip(e_uhc, pos_oh)]
ax.bar(FY_SHORT, e_oi, bottom=b2, color=GOLD, width=0.58, label="Optum Insight")
b3 = [a+b for a,b in zip(b2, e_oi)]
ax.bar(FY_SHORT, e_or, bottom=b3, color=SKY, width=0.58, label="Optum Rx")
for i, tot in enumerate(vlist(IS["ebit"], scale=1e-3)):
    ax.text(i, max(tot, b3[i] + e_or[i]) + 0.8, f"${tot:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.axhline(0, color="#333333", lw=0.8)
ax.set_ylabel("GAAP Operating Earnings ($ Billions)", fontweight="bold", color=NAVY)
ax.set_ylim(-2, 53)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Segment GAAP Operating Earnings (EBIT) Recovery Mix (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", ncol=2, fontsize=8, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_08_segment_ebit_evolution.png", "Segment Operating Earnings (EBIT) Evolution (FY22A–FY30E)", "UNH FY24/FY25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 9. chart_09_segment_operating_margins.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.5))
m_uhc = [SEG["ebit_uhc"][y]/SEG["uhc_total"][y]*100 for y in FY_YEARS]
m_oh = [SEG["ebit_opt_health"][y]/SEG["optum_health"][y]*100 for y in FY_YEARS]
m_oi = [SEG["ebit_opt_insight"][y]/SEG["optum_insight"][y]*100 for y in FY_YEARS]
m_or = [SEG["ebit_opt_rx"][y]/SEG["optum_rx"][y]*100 for y in FY_YEARS]
m_cons = vlist(IS["ebit_margin"], scale=100)
ax.plot(FY_SHORT, m_oi, color=GOLD, marker="^", lw=2.0, label="Optum Insight (22–24%)")
ax.plot(FY_SHORT, m_cons, color=NAVY, marker="o", lw=2.2, label="Consolidated GAAP EBIT Margin")
ax.plot(FY_SHORT, m_oh, color=TEAL, marker="s", lw=1.8, label="Optum Health")
ax.plot(FY_SHORT, m_uhc, color=SKY, marker="D", lw=1.8, label="UnitedHealthcare")
ax.plot(FY_SHORT, m_or, color=SLATE, marker="v", lw=1.6, ls="--", label="Optum Rx")
ax.axhline(0, color="#333333", lw=0.7)
ax.set_ylabel("Operating Margin (%)", fontweight="bold", color=NAVY)
ax.set_ylim(-2, 28)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Operating Margin Trajectory by Reporting Segment (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="center left", bbox_to_anchor=(0.01, 0.56), fontsize=8, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_09_segment_operating_margins.png", "Segment Operating Margin Comparison (FY22A–FY30E)", "UNH FY24/FY25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 10. chart_10_gaap_vs_adjusted_eps.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.5))
x = np.arange(len(FY_SHORT)); w = 0.36
g_eps = vlist(IS["gaap_eps"])
a_eps = vlist(IS["adj_eps"])
b1 = ax.bar(x - w/2, g_eps, width=w, color=NAVY, label="GAAP Diluted EPS (SBC Expensed)")
b2 = ax.bar(x + w/2, a_eps, width=w, color=SKY, label="Non-GAAP Adjusted Diluted EPS")
for bar, val in zip(b1, g_eps):
    ax.text(bar.get_x() + bar.get_width()/2, val + 0.6, f"${val:.2f}", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)
for bar, val in zip(b2, a_eps):
    ax.text(bar.get_x() + bar.get_width()/2, val + 0.6, f"${val:.2f}", ha="center", fontsize=7.2, color=BLUE)
ax.set_xticks(x); ax.set_xticklabels(FY_SHORT)
ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 45)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_10_gaap_vs_adjusted_eps.png", "GAAP vs. Non-GAAP Adjusted Diluted EPS (FY22A–FY30E)", "UNH FY24/FY25 10-K, Q3 2026 ER; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 11. chart_11_uhc_membership_profile.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.5))
c_fee = vlist(SEG["mem_comm_fee"])
c_rsk = vlist(SEG["mem_comm_risk"])
ma = vlist(SEG["mem_ma"])
mcd = vlist(SEG["mem_medicaid"])
msup = vlist(SEG["mem_medsupp"])
ax.bar(FY_SHORT, c_fee, color=NAVY, width=0.58, label="Commercial Fee-Based (ASO)")
b1 = c_fee
ax.bar(FY_SHORT, c_rsk, bottom=b1, color=BLUE, width=0.58, label="Commercial Risk-Based")
b2 = [a+b for a,b in zip(b1, c_rsk)]
ax.bar(FY_SHORT, ma, bottom=b2, color=TEAL, width=0.58, label="Medicare Advantage")
b3 = [a+b for a,b in zip(b2, ma)]
ax.bar(FY_SHORT, mcd, bottom=b3, color=GOLD, width=0.58, label="Medicaid")
b4 = [a+b for a,b in zip(b3, mcd)]
ax.bar(FY_SHORT, msup, bottom=b4, color=GRAY, width=0.58, label="Medicare Supplement")
for i, tot in enumerate(vlist(SEG["mem_total"])):
    ax.text(i, tot + 0.7, f"{tot:.1f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_ylabel("Medical Members (Millions)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 62)
ax.set_title("UnitedHealthcare Medical Membership by Segment (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", ncol=3, fontsize=7.8, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_11_uhc_membership_profile.png", "UnitedHealthcare Medical Membership Profile (FY22A–FY30E)", "UNH FY24/FY25 10-K, Q3 2026 ER; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 12. chart_12_optum_rx_scripts_and_pmpm.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
scripts = vlist(SEG["optum_rx_scripts"])
pmpm = vlist(SEG["uhc_pmpm"])
bars = ax1.bar(FY_SHORT, scripts, color=[NAVY]*4 + [SKY]*5, width=0.55, label="Optum Rx Adjusted Scripts (M)")
for b, s in zip(bars, scripts):
    ax1.text(b.get_x() + b.get_width()/2, s + 22, f"{s:,.0f}M", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
ax1.set_ylabel("Optum Rx Annual Adjusted Scripts (Millions)", fontweight="bold", color=NAVY)
ax1.set_ylim(0, 2150)
ax2 = ax1.twinx()
ax2.plot(FY_SHORT, pmpm, color=GOLD, marker="o", lw=2.2, markersize=5.5, label="Implied UHC Revenue PMPM ($)")
for i, p in enumerate(pmpm):
    ax2.text(i, p + 18, f"${p:.0f}", ha="center", fontsize=7.8, color="#8A6500", fontweight="bold")
ax2.set_ylabel("Implied UHC Revenue PMPM ($/member/mo)", fontweight="bold", color="#8A6500")
ax2.set_ylim(350, 820)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.grid(False)
ax1.set_title("Operational Scale: Optum Rx Adjusted Scripts & UHC Revenue PMPM (FY22A–FY30E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_12_optum_rx_scripts_and_pmpm.png", "Optum Rx Adjusted Scripts & UHC Revenue PMPM", "UNH FY24/FY25 10-K, Q3 2026 ER; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 13. chart_13_cfo_capex_and_fcf.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
x = np.arange(len(FY_SHORT)); w = 0.36
cfo_b = vlist(CF["cfo"], scale=1e-3)
fcf_b = vlist(CF["fcf"], scale=1e-3)
ax1.bar(x - w/2, cfo_b, width=w, color=NAVY, label="Cash Flow from Operations (CFO)")
ax1.bar(x + w/2, fcf_b, width=w, color=TEAL, label="Levered Free Cash Flow (CFO - CapEx)")
for xi, val in zip(x + w/2, fcf_b):
    ax1.text(xi, val + 0.8, f"${val:.1f}B", ha="center", fontsize=7.5, fontweight="bold", color=TEAL)
ax1.set_xticks(x); ax1.set_xticklabels(FY_SHORT)
ax1.set_ylabel("Cash Flow ($ Billions)", fontweight="bold", color=NAVY)
ax1.set_ylim(0, 50)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax2 = ax1.twinx()
fcf_m = vlist(CF["fcf_margin"], scale=100)
ax2.plot(x, fcf_m, color=RED, marker="o", lw=1.8, markersize=5, label="Levered FCF Margin %")
ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=RED)
ax2.set_ylim(0, 12)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Operating Cash Flow, Levered Free Cash Flow & FCF Margin (FY2022A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
lines1, lbls1 = ax1.get_legend_handles_labels()
lines2, lbls2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, lbls1 + lbls2, loc="upper left", fontsize=8, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_13_cfo_capex_and_fcf.png", "Operating Cash Flow & Levered Free Cash Flow (FY22A–FY30E)", "UNH FY24/FY25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 14. chart_14_capital_allocation_returns.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
bb_b = [-CF["buybacks"][y]/1e3 for y in FY_YEARS]
dv_b = [-CF["dividends"][y]/1e3 for y in FY_YEARS]
dcap = [BS["debt_to_cap"][y]*100 for y in FY_YEARS]
ax1.bar(FY_SHORT, dv_b, color=NAVY, width=0.56, label="Cash Dividends Paid ($B)")
ax1.bar(FY_SHORT, bb_b, bottom=dv_b, color=SKY, width=0.56, label="Common Share Repurchases ($B)")
for i, tot in enumerate([a+b for a,b in zip(dv_b, bb_b)]):
    ax1.text(i, tot + 0.5, f"${tot:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Capital Returned to Shareholders ($B)", fontweight="bold", color=NAVY)
ax1.set_ylim(0, 26)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax2 = ax1.twinx()
ax2.plot(FY_SHORT, dcap, color=RED, marker="D", lw=2.0, markersize=5, label="Debt-to-Total-Capital (%)")
ax2.axhline(40.0, color=RED, ls=":", lw=1.1, label="40.0% Target Debt/Cap")
ax2.set_ylabel("Debt-to-Total-Capital (%)", fontweight="bold", color=RED)
ax2.set_ylim(25, 50)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Shareholder Capital Return & Deleveraging Toward 40% Debt/Cap Target", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1+l2, lb1+lb2, loc="upper left", ncol=2, fontsize=7.8, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_14_capital_allocation_returns.png", "Capital Allocation: Dividends, Buybacks & Debt/Cap Ratio", "UNH FY25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 15. chart_15_statutory_float_vs_parent_cash.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.0, 4.3))
cats = ["Consolidated Cash &\nInvestments (Q3 26)", "Medical Costs Payable\n(IBNR Reserves)", "Regulated Statutory\nSurplus (FY25A)", "Gross Financial Debt\n(Q3 26)", "Parent Unrestricted\nCash ONLY (Q3 26)"]
vals = [86.613, 39.352, 43.100, 74.331, 1.200]
cols = [GRAY, SKY, BLUE, RED, GREEN]
bars = ax.barh(cats[::-1], vals[::-1], color=cols[::-1], height=0.56)
for b, val in zip(bars, vals[::-1]):
    ax.text(val + 1.5, b.get_y() + b.get_height()/2, f"${val:.1f}B", va="center", fontsize=9, fontweight="bold", color=NAVY)
ax.set_xlabel("USD Billions ($B)", fontweight="bold", color=NAVY)
ax.set_xlim(0, 102)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Managed Care Balance Sheet Rigor: Why Regulated Insurance Float Cannot Offset Debt", fontsize=11, fontweight="bold", color=NAVY, pad=10)
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_15_statutory_float_vs_parent_cash.png", "Statutory Float vs. Parent Unrestricted Cash Bridge", "UNH Q3 2026 Form 10-Q (p. 24) & FY2025 Form 10-K (Note 10)")

# -------------------------------------------------------------------------
# 16. chart_16_peer_fwd_pe_comparison.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.4))
p_sorted = sorted(PEERS, key=lambda d: d["fwd_pe"] or 0, reverse=True)
tkrs = [p["ticker"] for p in p_sorted]
pes = [p["fwd_pe"] for p in p_sorted]
cols = [RED if t == "UNH" else NAVY for t in tkrs]
bars = ax.bar(tkrs, pes, color=cols, width=0.58)
med_pe = np.median([p["fwd_pe"] for p in PEERS if p["ticker"] != "UNH"])
ax.axhline(med_pe, color=GOLD, ls="--", lw=1.6, label=f"Peer Median Fwd P/E ({med_pe:.1f}x)")
ax.axhline(16.5, color=GREEN, ls=":", lw=1.4, label="Applied UNH Base P/E (16.5x)")
for b, val in zip(bars, pes):
    ax.text(b.get_x() + b.get_width()/2, val + 0.4, f"{val:.1f}x", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_ylabel("Forward P/E Multiple (x)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 26)
ax.set_title("Managed Care & Healthcare Services Peer Group — Forward P/E Comparison", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_16_peer_fwd_pe_comparison.png", "Managed Care Peer Group Forward P/E Comparison", "yfinance live data (2026-11-30); UNH on Base FY27E GAAP EPS")

# -------------------------------------------------------------------------
# 17. chart_17_peer_ev_ebitda_vs_margin.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.0, 4.5))
# Filter MOH 40x trough outlier for clean visual scale & annotate MOH explicitly in subtitle
plot_p = [p for p in PEERS if p["ticker"] != "MOH"]
for p in plot_p:
    is_unh = p["ticker"] == "UNH"
    ax.scatter(p["ebitda_margin"]*100, p["ev_ebitda"], s=180 if is_unh else 95,
               color=RED if is_unh else NAVY, edgecolors="white", lw=1.2, zorder=5 if is_unh else 3)
    dx, dy = (0.18, 0.4) if not is_unh else (0.18, -1.1)
    ax.text(p["ebitda_margin"]*100 + dx, p["ev_ebitda"] + dy, f"{p['ticker']} ({p['ev_ebitda']:.1f}x)",
            fontsize=8.5, fontweight="bold" if is_unh else "normal", color=RED if is_unh else NAVY)
ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", color=NAVY)
ax.set_ylabel("Economic LTM EV / EBITDA (x, Parent-Cash EV Basis)", fontweight="bold", color=NAVY)
ax.set_xlim(1.0, 7.2)
ax.set_ylim(5.0, 24.0)
ax.set_title("Peer Relative Valuation: Economic EV/EBITDA vs. EBITDA Margin (excl. MOH Trough Outlier)", fontsize=10.8, fontweight="bold", color=NAVY, pad=10)
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_17_peer_ev_ebitda_vs_margin.png", "Peer Economic EV/EBITDA vs. EBITDA Margin Scatter", "yfinance (2026-11-30); Parent-Cash Economic EV basis; MOH 40.2x excluded from axis")

# -------------------------------------------------------------------------
# 18. chart_18_wacc_and_capital_structure.png
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.0))
# Left: Capital structure gross-cap donut
sizes = [M["we"]*100, M["wd"]*100]
wedges, texts, autotexts = ax1.pie(
    sizes, labels=[f"Diluted Equity\n${M['market_cap']/1e3:.1f}B", f"Gross Debt\n${M['gross_debt']/1e3:.1f}B"],
    autopct="%1.1f%%", colors=[NAVY, SKY], startangle=90, wedgeprops=dict(width=0.42, edgecolor="white"),
    textprops=dict(fontsize=8.5, fontweight="bold", color=NAVY)
)
for at in autotexts:
    at.set_color("white"); at.set_fontsize(9)
ax1.set_title("Gross Capitalization Weights\n(Total Cap = $391.1B)", fontsize=10.5, fontweight="bold", color=NAVY)

# Right: WACC component bar chart
w_cats = ["Risk-Free\n(^TNX)", "Cost of\nEquity (Ke)", "Pre-Tax\nDebt (Kd)", "After-Tax\nDebt", "Gross-Cap\nWACC"]
w_vals = [M["rf"]*100, M["ke"]*100, M["kd_pretax"]*100, M["kd_aftertax"]*100, M["wacc"]*100]
w_cols = [GRAY, NAVY, SKY, TEAL, RED]
bars = ax2.bar(w_cats, w_vals, color=w_cols, width=0.58)
for b, val in zip(bars, w_vals):
    ax2.text(b.get_x() + b.get_width()/2, val + 0.2, f"{val:.2f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Annual Rate (%)", fontweight="bold", color=NAVY)
ax2.set_ylim(0, 10.5)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_title("WACC Component Build (7.68%)", fontsize=10.5, fontweight="bold", color=NAVY)
fig.tight_layout(rect=[0, 0.04, 1, 1])
save_chart(fig, "chart_18_wacc_and_capital_structure.png", "Gross-Capitalization WACC Build & Capital Structure", "yfinance ^TNX (4.94%), 5Y Blume Beta (0.71), A2/A+ Kd (5.75%)")

# -------------------------------------------------------------------------
# 19. chart_19_ufcf_bridge_and_pv.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.4))
yrs5 = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
x = np.arange(5); w = 0.36
uf_v = [UFCF[y]["ufcf"]/1e3 for y in yrs5]
pv_v = [UFCF[y]["pv_ufcf"]/1e3 for y in yrs5]
b1 = ax.bar(x - w/2, uf_v, width=w, color=NAVY, label="Undiscounted UFCF ($B, SBC Expensed)")
b2 = ax.bar(x + w/2, pv_v, width=w, color=SKY, label="Present Value of UFCF (EOY @ 7.68% WACC)")
for bar, val in zip(b1, uf_v):
    ax.text(bar.get_x() + bar.get_width()/2, val + 0.6, f"${val:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
for bar, val in zip(b2, pv_v):
    ax.text(bar.get_x() + bar.get_width()/2, val + 0.6, f"${val:.1f}B", ha="center", fontsize=8, color=BLUE)
ax.set_xticks(x); ax.set_xticklabels(yrs5)
ax.set_ylabel("USD Billions ($B)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 39)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("5-Year Explicit Unlevered Free Cash Flow & EOY Present Value (Sum PV = $104.2B)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_19_ufcf_bridge_and_pv.png", "5-Year Explicit UFCF & EOY Present Value", "UNH Integrated DCF Model [ASSUMPTION]; SBC Strictly Expensed")

# -------------------------------------------------------------------------
# 20. chart_20_sotp_ev_breakdown.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.4, 4.5))
seg_names = ["UnitedHealthcare\n(9.5x MCO)", "Optum Health\n(13.0x VBC)", "Optum Insight\n(16.5x HCIT/AI)", "Optum Rx\n(12.0x PBM)", "Less: Net Claims\n(Debt+NCI-Cash)", "Implied SOTP\nEquity Value"]
seg_evs = [s["ev_base"]/1e3 for s in V["sotp_segments"]]
net_cl = -(M["gross_debt"] + M["nci"] - M["parent_cash"]) / 1e3
sotp_eq = sum(seg_evs) + net_cl
bottoms = [0, seg_evs[0], seg_evs[0]+seg_evs[1], seg_evs[0]+seg_evs[1]+seg_evs[2], sum(seg_evs)+net_cl, 0]
heights = seg_evs + [abs(net_cl), sotp_eq]
cols = [NAVY, TEAL, GOLD, SKY, RED, GREEN]
bars = ax.bar(seg_names, heights, bottom=bottoms, color=cols, width=0.58)
labels_txt = [f"+${v:.1f}B" for v in seg_evs] + [f"-${abs(net_cl):.1f}B", f"${sotp_eq:.1f}B\n(${V['sotp_base']:.2f}/sh)"]
for i, (b, h, bt, lt) in enumerate(zip(bars, heights, bottoms, labels_txt)):
    y_pos = bt + h + 8
    ax.text(b.get_x() + b.get_width()/2, y_pos, lt, ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=cols[i])
ax.set_ylabel("USD Billions ($B)", fontweight="bold", color=NAVY)
ax.set_ylim(0, 495)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("UHC vs. Optum Sum-of-the-Parts (SOTP) Valuation Waterfall — FY2027E Segment EBITDA", fontsize=11, fontweight="bold", color=NAVY, pad=10)
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_20_sotp_ev_breakdown.png", "UHC vs. Optum SOTP Enterprise-to-Equity Waterfall", "UNH Valuation Summary Tab [ASSUMPTION]; Parent Cash $1.2B Only")

# -------------------------------------------------------------------------
# 21. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY — FLOAT fmt='.2f')
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.0, 4.8))
grid = np.array(SWG["grid"], dtype=float)
w_lbls = [f"{w*100:.2f}%" for w in SWG["wacc_axis"]]
g_lbls = [f"{g*100:.2f}%" for g in SWG["g_axis"]]
sns.heatmap(
    grid, annot=True, fmt=".2f", cmap="YlGnBu", cbar_kws={"label": "Implied Share Price ($)"},
    xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
    annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
)
# Highlight center cell (Base WACC 7.68% x Base g 2.50% = $529.46)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.6))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", color=NAVY, labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", color=NAVY, labelpad=8)
ax.set_title("DCF Perpetuity Growth Sensitivity: Implied Share Price ($) — WACC vs. Terminal g", fontsize=11.2, fontweight="bold", color=NAVY, pad=12)
fig.tight_layout(rect=[0, 0.03, 1, 1])
save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Sensitivity Heatmap: WACC vs. Terminal Growth (Core Priority)", "UNH DCF Tab Live SUMPRODUCT Formulas; Center = $529.46 (EOY)")

# -------------------------------------------------------------------------
# 22. chart_32_valuation_football_field.png (CORE PRIORITY)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.6, 5.0))
methods = [
    "52-Week Trading Range\n(Mar–Jul 2026)",
    "Bear / Base / Bull\nScenarios (25/55/20%)",
    "UHC vs. Optum SOTP\n(20% Weight, FY27E)",
    "Managed Care Comps\n(20% Weight, FY27E)",
    "DCF — Exit Multiple\n(20% Weight, 10.5x EOY)",
    "DCF — Perpetuity Growth\n(40% Weight, 2.50% EOY)",
    "Blended 12M Target\n(40/20/20/20 Weight)",
]
lows = [M["week52_low"], V["bear_target"], V["sotp_low"], V["comps_blend_low"], V["dcf_exit_low"], V["dcf_perp_low"], V["blended_low"]]
bases = [M["current_price"], V["base_target"], V["sotp_base"], V["comps_blend_base"], V["dcf_exit_base"], V["dcf_perp_base"], V["blended_base"]]
highs = [M["week52_high"], V["bull_target"], V["sotp_high"], V["comps_blend_high"], V["dcf_exit_high"], V["dcf_perp_high"], V["blended_high"]]
cols = [GRAY, LIGHT, TEAL, SKY, BLUE, NAVY, GREEN]

y_pos = np.arange(len(methods))
for i in range(len(methods)):
    ax.barh(y_pos[i], highs[i] - lows[i], left=lows[i], height=0.52, color=cols[i], alpha=0.88, edgecolor=NAVY, lw=0.7)
    ax.scatter(bases[i], y_pos[i], color="white", edgecolor="#000000", s=55, zorder=5, lw=1.3)
    ax.text(lows[i] - 7, y_pos[i], f"${lows[i]:.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=SLATE)
    ax.text(highs[i] + 7, y_pos[i], f"${highs[i]:.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=SLATE)

ax.axvline(M["current_price"], color=RED, ls="--", lw=1.8, label=f"Current Price: ${M['current_price']:.2f} (2026-11-27)")
ax.axvline(M["target_rounded"], color=GREEN, ls="-", lw=2.0, label=f"12M Target Price: ${M['target_rounded']}.00 (+28.3% BUY)")
ax.set_yticks(y_pos); ax.set_yticklabels(methods, fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold", color=NAVY)
ax.set_xlim(200, 710)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("UnitedHealth Group (UNH) — Institutional Valuation Football Field", fontsize=12, fontweight="bold", color=NAVY, pad=12)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, fontsize=8.5, frameon=True, facecolor="white")
fig.tight_layout(rect=[0, 0.06, 1, 1])
save_chart(fig, "chart_32_valuation_football_field.png", "Valuation Football Field (Core Priority)", "UNH Valuation Summary Tab & yfinance 52-Week Range")

# Write chart_index.txt
idx_lines = [
    "UNITEDHEALTH GROUP INCORPORATED (NYSE: UNH) — CHART INDEX",
    f"Report Date: {M['report_date']} | Market Close: {M['price_date']} | Total Charts: {len(CHART_LOG)} (All 300 DPI PNG)",
    "=" * 90,
    "",
]
for i, (fn, title, src) in enumerate(CHART_LOG, 1):
    idx_lines.append(f"{i:02d}. {fn}")
    idx_lines.append(f"    Title:  {title}")
    idx_lines.append(f"    Source: {src}")
    idx_lines.append("")
idx_lines.append("OMISSIONS LOG (No-Fabrication Rule):")
idx_lines.append("- Customer cohort retention / SaaS LTV-CAC charts omitted: UNH is a managed care & healthcare services issuer that does not disclose SaaS ARR or member-cohort LTV/CAC schedules in primary SEC filings.")
idx_lines.append("- Private funding / venture round charts omitted: UNH has been publicly traded on NYSE since 1984.")
(CHARTS_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
print(f"\nGenerated {len(CHART_LOG)} charts + chart_index.txt cleanly!")
