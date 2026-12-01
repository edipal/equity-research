#!/usr/bin/env python3
"""
Generate 21 Institutional 300 DPI Charts for Morgan Stanley (NYSE: MS) Initiating Coverage
Reads directly from verified MS_Financial_Model_2026-11-30.xlsx (data_only=True)
and live market CSVs in research/companies/MS/data/.

Core Priority Charts Included:
  - chart_01: Stock Price Performance vs. S&P 500 & XLF (Tear Sheet Figure 1)
  - chart_03: Revenue by Segment Stacked Area (IS, WM, IM)
  - chart_04: Revenue by Geography Stacked Bar (Americas, EMEA, Asia)
  - chart_28: DCF Sensitivity 2-Way Heatmap (Ke vs. Terminal g, float fmt='.2f')
  - chart_32: Valuation Football Field (with Current $170.88 & Target $195.00 markers)
Plus 16 Morgan Stanley-specific Wealth, IB, Capital, ROTCE, Peer & Scenario charts (21 total).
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
import matplotlib.dates as mdates
import seaborn as sns
import openpyxl

CHART_DIR = Path("research/companies/MS/reports/charts")
MODEL_PATH = Path("research/companies/MS/models/MS_Financial_Model_2026-11-30.xlsx")
DATA_DIR = Path("research/companies/MS/data")

# Institutional Styling
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "text.parse_math": False,
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

NAVY = "#1F4E79"
STEEL = "#2E75B6"
LTBLUE = "#7FA8D9"
TEAL = "#1F8A70"
GOLD = "#D99B26"
CORAL = "#C0504D"
SLATE = "#595959"
GRAY = "#A6A6A6"
GREEN = "#2E7D32"
PURPLE = "#6A4C93"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_bs = wb["Balance Sheet"]
ws_cf = wb["Cash Flow Statement"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

summary = json.loads((DATA_DIR / "model_summary.json").read_text())

# Years helper: Cols B(2), C(3), D(4), E(5), G(7), H(8), I(9), J(10), K(11), L(12) -> 10 full years FY22A..FY31E
FY_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
FY_LBLS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
FY_SHORT = ["22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]

def row_vals(ws, r, cols=FY_COLS, scale=1.0):
    return [float(ws.cell(r, c).value) * scale for c in cols]

def finish(fig, fname, title, subtitle, source):
    fig.suptitle(title, x=0.04, y=0.985, ha="left", fontsize=12.2, fontweight="bold", color=NAVY)
    if subtitle:
        fig.text(0.04, 0.922, subtitle, ha="left", fontsize=9.0, style="italic", color=SLATE)
    fig.text(0.04, 0.012, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", ha="left", fontsize=7.8, color="#666666")
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return fname

index_entries = []

def log_chart(fname, title, desc):
    index_entries.append((fname, title, desc))
    print(f"Generated {fname}")

# =============================================================================
# CHART 01: Stock Price Performance vs. S&P 500 & XLF (3-Year Normalized + Volume)
# =============================================================================
ms_df = pd.read_csv(DATA_DIR / "ms_price_history.csv", index_col=0, parse_dates=True)
sp_df = pd.read_csv(DATA_DIR / "gspc_price_history.csv", index_col=0, parse_dates=True)
xlf_df = pd.read_csv(DATA_DIR / "xlf_price_history.csv", index_col=0, parse_dates=True)
ms_df.index = pd.to_datetime(ms_df.index, utc=True).tz_localize(None)
sp_df.index = pd.to_datetime(sp_df.index, utc=True).tz_localize(None)
xlf_df.index = pd.to_datetime(xlf_df.index, utc=True).tz_localize(None)

cutoff = ms_df.index[-1] - pd.DateOffset(years=3)
m3 = ms_df[ms_df.index >= cutoff]["Close"]
s3 = sp_df[sp_df.index >= cutoff]["Close"].reindex(m3.index).ffill()
x3 = xlf_df[xlf_df.index >= cutoff]["Close"].reindex(m3.index).ffill()

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.3, 1]}, sharex=True)
fig.subplots_adjust(top=0.87, bottom=0.11, hspace=0.08)
ax1.plot(m3.index, m3, color=NAVY, lw=2.2, label=f"Morgan Stanley (MS: ${m3.iloc[-1]:.2f})")
ax1.axhline(195.0, color=TEAL, ls="--", lw=1.4, label="12M Target Price ($195.00, +14.1%)")
ax1.axhline(232.25, color=GOLD, ls=":", lw=1.1, label="52W High ($232.25)")
ax1.set_ylabel("Share Price ($)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

ax1r = ax1.twinx()
ms_rel = (m3 / m3.iloc[0] - 1) * 100
sp_rel = (s3 / s3.iloc[0] - 1) * 100
xlf_rel = (x3 / x3.iloc[0] - 1) * 100
ax1r.plot(s3.index, sp_rel, color=GRAY, lw=1.3, ls="-.", alpha=0.85, label=f"S&P 500 ({sp_rel.iloc[-1]:+.0f}%)")
ax1r.plot(x3.index, xlf_rel, color=CORAL, lw=1.3, ls=":", alpha=0.85, label=f"XLF Financials ({xlf_rel.iloc[-1]:+.0f}%)")
ax1r.set_ylabel("3-Year Relative Return (%)", fontsize=9, color=SLATE)
ax1r.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1r.grid(False)

h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax1r.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True, framealpha=0.92, ncol=2)

vol = ms_df[ms_df.index >= cutoff]["Volume"] / 1e6
ax2.bar(vol.index, vol, color=LTBLUE, width=2.5, alpha=0.8)
ax2.set_ylabel("Vol (M)", fontsize=8.5, color=SLATE)
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=4))
plt.setp(ax2.xaxis.get_majorticklabels(), fontsize=8.5)
finish(fig, "chart_01_stock_price_performance.png",
       "Morgan Stanley (NYSE: MS) — 3-Year Stock Performance vs. S&P 500 & XLF",
       f"Close: $170.88 (2026-11-27) | 52W Range: $152.80–$232.25 | 12M Target: $195.00 (+14.1% Price / +16.9% Total Return)",
       "Yahoo Finance daily closing prices through 2026-11-27; MS Financial Model")
log_chart("chart_01_stock_price_performance.png", "3-Year Stock Price Performance vs. Benchmarks", "MS share price vs. $195 target, 52W high, S&P 500, XLF, and daily volume.")

# =============================================================================
# CHART 02: Consolidated Net Revenue Trajectory & YoY Growth (FY22A–FY31E)
# =============================================================================
rev_tot = row_vals(ws_is, 15, scale=1e-3)
rev_yoy = [None] + [(rev_tot[i] / rev_tot[i-1] - 1) * 100 for i in range(1, len(rev_tot))]

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
colors = [NAVY if i < 4 else STEEL for i in range(len(FY_LBLS))]
bars = ax1.bar(FY_LBLS, rev_tot, color=colors, width=0.62, zorder=3)
ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
ax1.text(3.6, max(rev_tot)*1.04, "Forecast ->", fontsize=8.5, color=SLATE, fontweight="bold")
for b, v in zip(bars, rev_tot):
    ax1.text(b.get_x() + b.get_width()/2, v + 1.4, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Consolidated Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev_tot) * 1.18)

ax2 = ax1.twinx()
ax2.plot(FY_LBLS[1:], rev_yoy[1:], color=GOLD, marker="o", lw=2.2, ms=6, label="YoY Revenue Growth (%)")
ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=GOLD)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(-10, 30)
ax2.grid(False)
for i in range(1, len(FY_LBLS)):
    ax2.annotate(f"{rev_yoy[i]:+.1f}%", (i, rev_yoy[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=7.8, color="#9A6B00", fontweight="bold")
finish(fig, "chart_02_total_revenue_trajectory.png",
       "Consolidated GAAP Net Revenues & YoY Growth (FY2022A–FY2031E)",
       "Crosses $82.7B in FY26E (+17.0%) and compounds at +5.5% CAGR to $108.1B by FY31E (Base Case)",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 10-Q; MS Financial Model (Base Case)")
log_chart("chart_02_total_revenue_trajectory.png", "Consolidated Net Revenue Trajectory", "10-year GAAP net revenue bars ($B) and YoY growth overlay.")

# =============================================================================
# CHART 03 (CORE PRIORITY): Revenue by Segment — Stacked Area Chart (FY22A–FY31E)
# =============================================================================
is_rev = row_vals(ws_rev, 13, scale=1e-3)
wm_rev = row_vals(ws_rev, 30, scale=1e-3)
im_rev = row_vals(ws_rev, 38, scale=1e-3)

fig, ax = plt.subplots(figsize=(9.0, 4.9))
fig.subplots_adjust(top=0.85, bottom=0.14)
x = np.arange(len(FY_LBLS))
ax.stackplot(x, wm_rev, is_rev, im_rev,
             labels=["Wealth Management (WM)", "Institutional Securities (IS)", "Investment Management (IM)"],
             colors=[NAVY, STEEL, TEAL], alpha=0.88)
ax.axvline(3.5, color="white", ls="--", lw=1.4)
ax.set_xticks(x)
ax.set_xticklabels(FY_LBLS, fontsize=9)
ax.set_ylabel("Gross Segment Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 122)
# Annotate FY25A and FY31E mix
tot25 = wm_rev[3] + is_rev[3] + im_rev[3]
tot31 = wm_rev[-1] + is_rev[-1] + im_rev[-1]
ax.annotate(f"FY25A: ${tot25:.1f}B\nWM+IM: {(wm_rev[3]+im_rev[3])/tot25*100:.0f}%", xy=(3, tot25), xytext=(1.5, tot25+14),
            arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.5, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.3", fc="#F2F6FA", ec=NAVY))
ax.annotate(f"FY31E: ${tot31:.1f}B\nWM+IM: {(wm_rev[-1]+im_rev[-1])/tot31*100:.0f}%", xy=(9, tot31), xytext=(6.6, tot31+3),
            arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.5, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.3", fc="#F2F6FA", ec=NAVY))
ax.legend(loc="upper left", fontsize=8.8, frameon=True)
finish(fig, "chart_03_revenue_by_segment_stacked_area.png",
       "Revenue Mix Evolution by Business Segment (FY2022A–FY2031E)",
       "Durable Wealth & Investment Management expand from 50% (FY26E) to 55% of gross segment revenue by FY31E",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 Supplement; MS Financial Model (Excl. Intersegment Eliminations)")
log_chart("chart_03_revenue_by_segment_stacked_area.png", "Revenue by Segment (Stacked Area)", "Core priority chart showing WM, IS, and IM revenue compounding and structural mix shift.")

# =============================================================================
# CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar Chart (FY22A–FY31E)
# =============================================================================
amer = row_vals(ws_rev, 49, scale=1e-3)
emea = row_vals(ws_rev, 50, scale=1e-3)
asia = row_vals(ws_rev, 51, scale=1e-3)

fig, ax = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
ax.bar(FY_LBLS, amer, color=NAVY, label="Americas (~71–74%)")
ax.bar(FY_LBLS, asia, bottom=amer, color=TEAL, label="Asia (incl. MUFG Japan JV, ~15–17%)")
b_emea = [a + s for a, s in zip(amer, asia)]
ax.bar(FY_LBLS, emea, bottom=b_emea, color=GOLD, label="EMEA (~11–12%)")
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for i in range(len(FY_LBLS)):
    tot = amer[i] + asia[i] + emea[i]
    ax.text(i, tot + 1.5, f"${tot:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax.set_ylabel("Consolidated Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 122)
ax.legend(loc="upper left", fontsize=8.8, frameon=True, ncol=3)
finish(fig, "chart_04_revenue_by_geography_stacked_bar.png",
       "Geographic Net Revenue Breakdown: Americas, Asia & EMEA (FY2022A–FY2031E)",
       "Asia surged +56% YoY in 9M 2026A ($11.3B, 18.2% share) led by Japan/MUFG JV & Equities; Americas anchors >71%",
       "Morgan Stanley FY23/FY25 10-K Note 22, Q3 2026 Supplement; MS Financial Model")
log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar)", "Core priority chart of Americas, Asia, and EMEA revenue trajectory.")

# =============================================================================
# CHART 05: Wealth Management $10T+ Total Client Assets & Net New Assets Funnel
# =============================================================================
wm_ca = row_vals(ws_rev, 18, scale=1e-3)  # $Trillions
im_aum = row_vals(ws_rev, 35, scale=1e-3) # $Trillions
wm_nna = row_vals(ws_rev, 19, scale=1.0)  # $Billions

fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
fig.subplots_adjust(top=0.85, bottom=0.14)
ax1.bar(FY_LBLS, wm_ca, color=NAVY, width=0.58, label="Wealth Management Client Assets ($T)")
ax1.bar(FY_LBLS, im_aum, bottom=wm_ca, color=TEAL, width=0.58, label="Investment Management AUM ($T)")
ax1.axhline(10.0, color=CORAL, ls="--", lw=1.4, label="$10.0T Strategic Goal (Surpassed Q3 2026A: $10.48T)")
for i in range(len(FY_LBLS)):
    t = wm_ca[i] + im_aum[i]
    ax1.text(i, t + 0.25, f"${t:.1f}T", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Total Client Assets & AUM ($ Trillions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 19.5)

ax2 = ax1.twinx()
ax2.plot(FY_LBLS, wm_nna, color=GOLD, marker="s", lw=2.2, ms=6, label="WM Net New Assets — NNA ($B, RHS)")
ax2.set_ylabel("Wealth Management NNA ($ Billions)", fontsize=9.5, fontweight="bold", color="#9A6B00")
ax2.set_ylim(0, 800)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=True, ncol=2)
finish(fig, "chart_05_client_assets_10t_and_nna.png",
       "The $10T+ Asset-Gathering Machine: Total Client Assets & Annual NNA",
       "Reached $10.48T in Q3 2026A ahead of schedule (Q3 record $232.4B NNA); scales toward $16.4T by FY31E",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 Supplement; MS Financial Model (Base Case)")
log_chart("chart_05_client_assets_10t_and_nna.png", "$10T+ Client Assets & Annual NNA", "WM Client Assets + IM AUM stacked bars ($T) with WM NNA ($B) overlay.")

# =============================================================================
# CHART 06: Wealth Management Fee-Based Penetration & 30%+ Pre-Tax Margin
# =============================================================================
wm_fb = row_vals(ws_rev, 20, scale=1e-3)  # $T
wm_ptm = row_vals(ws_rev, 32, scale=100.0) # %

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
bars = ax1.bar(FY_LBLS, wm_fb, color=STEEL, width=0.58, label="Fee-Based Client Assets ($T)")
for b, v in zip(bars, wm_fb):
    ax1.text(b.get_x()+b.get_width()/2, v + 0.1, f"${v:.2f}T", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Fee-Based Client Assets ($ Trillions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 6.8)

ax2 = ax1.twinx()
ax2.plot(FY_LBLS, wm_ptm, color=TEAL, marker="o", lw=2.4, ms=6.5, label="WM Pre-Tax Margin (%)")
ax2.axhline(30.0, color=CORAL, ls="--", lw=1.2, label="30.0% Strategic Pre-Tax Margin Target")
ax2.set_ylabel("WM Pre-Tax Margin (%)", fontsize=9.5, fontweight="bold", color=TEAL)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(20, 36)
ax2.grid(False)
for i, v in enumerate(wm_ptm):
    ax2.annotate(f"{v:.1f}%", (i, v), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True)
finish(fig, "chart_06_wm_fee_based_and_margin.png",
       "Wealth Management Fee-Based Client Assets & 30%+ Pre-Tax Margin Expansion",
       "Fee-based assets reached $3.16T in Q3 2026A (+19% YoY), driving WM pre-tax margin past 30% (53% ROTCE)",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 Supplement; MS Financial Model")
log_chart("chart_06_wm_fee_based_and_margin.png", "WM Fee-Based Assets & Pre-Tax Margin", "Fee-based client asset growth ($T) paired with WM pre-tax margin trajectory vs. 30% target.")

# =============================================================================
# CHART 07: Wealth Management Revenue Composition (Asset Mgmt, NII, Transactional)
# =============================================================================
wm_am = row_vals(ws_rev, 25, scale=1e-3)
wm_nii = row_vals(ws_rev, 27, scale=1e-3)
wm_tr = [ws_rev.cell(26, c).value/1e3 + ws_rev.cell(28, c).value/1e3 for c in FY_COLS]

fig, ax = plt.subplots(figsize=(9.0, 4.7))
fig.subplots_adjust(top=0.85, bottom=0.14)
ax.bar(FY_LBLS, wm_am, color=NAVY, label="Asset Management Fees (Recurring)")
ax.bar(FY_LBLS, wm_nii, bottom=wm_am, color=TEAL, label="Net Interest Income (Deposits + SBL/Mortgages)")
b_tr = [a + n for a, n in zip(wm_am, wm_nii)]
ax.bar(FY_LBLS, wm_tr, bottom=b_tr, color=GOLD, label="Transactional & Other")
for i in range(len(FY_LBLS)):
    t = wm_am[i] + wm_nii[i] + wm_tr[i]
    ax.text(i, t + 0.8, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
ax.set_ylabel("Wealth Management Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 62)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)
finish(fig, "chart_07_wm_revenue_composition.png",
       "Wealth Management Revenue Engine: Recurring Fees, NII & Transactional Mix",
       "Asset Management fees (~61–67% of WM) compound steadily while NII stabilizes near $8.9B–$11.1B",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 Supplement; MS Financial Model")
log_chart("chart_07_wm_revenue_composition.png", "WM Revenue Composition", "Stacked bar breakdown of WM Asset Management, NII, and Transactional revenues.")

# =============================================================================
# CHART 08: Institutional Securities Engine (IB, Equities #1 Franchise, Fixed Income)
# =============================================================================
ib_tot = row_vals(ws_rev, 9, scale=1e-3)
eq_st = row_vals(ws_rev, 10, scale=1e-3)
fi_st = row_vals(ws_rev, 11, scale=1e-3)

fig, ax = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
x = np.arange(len(FY_LBLS))
w = 0.26
ax.bar(x - w, eq_st, width=w, color=NAVY, label="Equities Sales & Trading (#1 Global)")
ax.bar(x, fi_st, width=w, color=STEEL, label="Fixed Income Sales & Trading")
ax.bar(x + w, ib_tot, width=w, color=GOLD, label="Investment Banking (M&A + ECM/DCM)")
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x)
ax.set_xticklabels(FY_LBLS, fontsize=9)
ax.set_ylabel("Institutional Securities Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 29)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, ncol=3)
finish(fig, "chart_08_institutional_securities_engine.png",
       "Institutional Securities Revenue Drivers: Equities, Fixed Income & Investment Banking",
       "Equities jumped +44% YoY in 9M 2026A ($22.3B FY26E run-rate) before normalizing in FY27E; IB recovers to $12.9B by FY31E",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 Supplement; MS Financial Model")
log_chart("chart_08_institutional_securities_engine.png", "Institutional Securities Revenue Engine", "Grouped bar chart of Equities, Fixed Income, and Investment Banking revenues.")

# =============================================================================
# CHART 09: Investment Banking Sub-Segment Cyclical Recovery (Advisory, ECM, DCM)
# =============================================================================
adv = row_vals(ws_rev, 6, scale=1e-3)
ecm = row_vals(ws_rev, 7, scale=1e-3)
dcm = row_vals(ws_rev, 8, scale=1e-3)

fig, ax = plt.subplots(figsize=(9.0, 4.6))
fig.subplots_adjust(top=0.85, bottom=0.14)
ax.bar(FY_LBLS, adv, color=NAVY, label="M&A Advisory")
ax.bar(FY_LBLS, ecm, bottom=adv, color=TEAL, label="Equity Underwriting (ECM)")
b_dcm = [a + e for a, e in zip(adv, ecm)]
ax.bar(FY_LBLS, dcm, bottom=b_dcm, color=LTBLUE, label="Fixed Income Underwriting (DCM)")
for i in range(len(FY_LBLS)):
    t = adv[i] + ecm[i] + dcm[i]
    ax.text(i, t + 0.25, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
ax.set_ylabel("IS Investment Banking Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 15.2)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, ncol=3)
finish(fig, "chart_09_investment_banking_recovery.png",
       "Investment Banking Cyclical Recovery: Advisory, ECM & DCM (FY2022A–FY2031E)",
       "Rebounding from $4.6B FY23 trough to $9.0B FY26E (9M26 Advisory +52% YoY) and $12.9B by FY31E",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 Supplement; MS Financial Model")
log_chart("chart_09_investment_banking_recovery.png", "Investment Banking Cyclical Recovery", "Stacked bar of M&A Advisory, Equity Underwriting, and Fixed Income Underwriting.")

# =============================================================================
# CHART 10: Investment Management AUM Mix & Pre-Tax Margin (Eaton Vance / Parametric)
# =============================================================================
im_aum_b = row_vals(ws_rev, 35, scale=1.0)
im_ptm = row_vals(ws_rev, 39, scale=100.0)

fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
fig.subplots_adjust(top=0.85, bottom=0.14)
bars = ax1.bar(FY_LBLS, im_aum_b, color=TEAL, width=0.58, label="IM Total AUM ($ Billions)")
for b, v in zip(bars, im_aum_b):
    ax1.text(b.get_x()+b.get_width()/2, v + 40, f"${v:,.0f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
ax1.set_ylabel("Investment Management AUM ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 3400)

ax2 = ax1.twinx()
ax2.plot(FY_LBLS, im_ptm, color=NAVY, marker="D", lw=2.2, ms=6, label="IM Pre-Tax Margin (%)")
ax2.set_ylabel("IM Pre-Tax Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(10, 30)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5, frameon=True)
finish(fig, "chart_10_im_aum_and_margin.png",
       "Investment Management AUM Scale & Operating Leverage (FY2022A–FY2031E)",
       "Parametric & Alternatives drive AUM past $2.05T (Q3 2026A) toward $2.86T by FY31E; margin expands to 24.0%",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 Supplement; MS Financial Model")
log_chart("chart_10_im_aum_and_margin.png", "Investment Management AUM & Margin", "IM total AUM ($B) and pre-tax margin expansion trajectory.")

# =============================================================================
# CHART 11: Operating Efficiency & Compensation Discipline (SBC Strictly Expensed)
# =============================================================================
comp_r = row_vals(ws_is, 44, scale=100.0)
eff_r = row_vals(ws_is, 45, scale=100.0)
pt_m = row_vals(ws_is, 46, scale=100.0)

fig, ax = plt.subplots(figsize=(9.0, 4.7))
fig.subplots_adjust(top=0.85, bottom=0.14)
ax.plot(FY_LBLS, eff_r, color=NAVY, marker="o", lw=2.3, ms=6.5, label="Firm Expense Efficiency Ratio (OpEx / Net Rev)")
ax.plot(FY_LBLS, comp_r, color=STEEL, marker="s", lw=2.1, ms=6, label="Compensation Ratio (Incl. SBC Strictly Expensed)")
ax.plot(FY_LBLS, pt_m, color=TEAL, marker="^", lw=2.2, ms=6.5, label="Pre-Tax Profit Margin (%)")
ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
for i in [0, 3, 5, 9]:
    ax.annotate(f"{eff_r[i]:.1f}%", (i, eff_r[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.annotate(f"{comp_r[i]:.1f}%", (i, comp_r[i]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8, color=STEEL)
    ax.annotate(f"{pt_m[i]:.1f}%", (i, pt_m[i]), textcoords="offset points", xytext=(0, -14), ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax.set_ylabel("Percentage of Consolidated Net Revenues (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(18, 84)
ax.legend(loc="center right", fontsize=8.3, frameon=True)
finish(fig, "chart_11_operating_efficiency_and_comp.png",
       "Firmwide Expense Efficiency, Compensation Ratio & Pre-Tax Margin",
       "Efficiency ratio improves from 77.2% (FY23A) -> 66.3% (FY26E) -> 63.4% (FY31E) with SBC fully expensed",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 10-Q; MS Financial Model")
log_chart("chart_11_operating_efficiency_and_comp.png", "Operating Efficiency & Comp Ratio", "Efficiency ratio, GAAP compensation ratio, and pre-tax margin progression.")

# =============================================================================
# CHART 12: GAAP Earnings Applicable to Common & Diluted EPS (FY22A–FY31E)
# =============================================================================
ni_c = row_vals(ws_is, 37, scale=1e-3)
eps = row_vals(ws_is, 40, scale=1.0)

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
bars = ax1.bar(FY_LBLS, ni_c, color=[NAVY if i < 4 else STEEL for i in range(10)], width=0.6, label="Earnings Applicable to Common ($B)")
ax1.set_ylabel("Earnings to Common Shareholders ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 36)

ax2 = ax1.twinx()
ax2.plot(FY_LBLS, eps, color=GOLD, marker="o", lw=2.5, ms=6.5, label="GAAP Diluted EPS ($/sh, RHS)")
for i, v in enumerate(eps):
    ax2.annotate(f"${v:.2f}", (i, v), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8, fontweight="bold", color="#9A6B00")
ax2.set_ylabel("GAAP Diluted EPS ($ / Share)", fontsize=9.5, fontweight="bold", color="#9A6B00")
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.set_ylim(0, 28)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.5, frameon=True)
finish(fig, "chart_12_gaap_net_income_and_eps.png",
       "GAAP Common Earnings & Diluted EPS Compounding (FY2022A–FY2031E)",
       "GAAP EPS rises from $10.21 (FY25A) -> $13.00 (FY26E) -> $14.23 (FY27E) -> $22.39 (FY31E; +11.5% 5Y CAGR)",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 10-Q; MS Financial Model (SBC Expensed; Pref. Div. Deducted)")
log_chart("chart_12_gaap_net_income_and_eps.png", "GAAP Common Earnings & Diluted EPS", "Common net income ($B) and GAAP diluted EPS ($/sh) trajectory.")

# =============================================================================
# CHART 13: Balance Sheet Growth — Bank Deposits vs. Total Loans & Credit Quality
# =============================================================================
deps = row_vals(ws_bs, 20, scale=1e-3)
loans = [(ws_bs.cell(13, c).value + ws_bs.cell(14, c).value)/1e3 for c in FY_COLS]
prov_bps = [(ws_is.cell(18, c).value / (ws_bs.cell(13, c).value + ws_bs.cell(14, c).value)) * 10000 for c in FY_COLS]

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
x = np.arange(len(FY_LBLS))
w = 0.36
ax1.bar(x - w/2, deps, width=w, color=NAVY, label="Total Deposits ($B)")
ax1.bar(x + w/2, loans, width=w, color=TEAL, label="Total Loans HFI+HFS ($B)")
ax1.set_xticks(x); ax1.set_xticklabels(FY_LBLS, fontsize=9)
ax1.set_ylabel("Deposits & Loans ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 740)

ax2 = ax1.twinx()
ax2.plot(x, prov_bps, color=CORAL, marker="s", lw=2.0, ms=5.5, label="Credit Provision / Total Loans (bps, RHS)")
ax2.set_ylabel("Credit Provision Rate (bps)", fontsize=9.5, fontweight="bold", color=CORAL)
ax2.set_ylim(0, 45)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True)
finish(fig, "chart_13_balance_sheet_deposits_loans_credit.png",
       "Balance Sheet Funding & Credit Quality: Deposits, Loans & Provision Rate",
       "High-quality SBL/mortgage WM loan book keeps credit provisions ultra-low (~15–17 bps Base vs. 60+ bps universal banks)",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 10-Q; MS Financial Model")
log_chart("chart_13_balance_sheet_deposits_loans_credit.png", "Deposits, Loans & Credit Provision Rate", "Bank deposits vs. total loans ($B) with credit provision rate (bps).")

# =============================================================================
# CHART 14: Basel III Standardized CET1 Ratio, RWA & Regulatory Capital Buffer
# =============================================================================
rwa = row_vals(ws_bs, 46, scale=1e-3)
cet1 = row_vals(ws_bs, 48, scale=100.0)

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
bars = ax1.bar(FY_LBLS, rwa, color=LTBLUE, width=0.58, label="Standardized RWA ($ Billions)")
for b, v in zip(bars, rwa):
    ax1.text(b.get_x()+b.get_width()/2, v + 12, f"${v:.0f}B", ha="center", va="bottom", fontsize=7.6, color=NAVY)
ax1.set_ylabel("Basel III Standardized RWA ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 920)

ax2 = ax1.twinx()
ax2.plot(FY_LBLS, cet1, color=NAVY, marker="o", lw=2.4, ms=6.5, label="Standardized CET1 Ratio (%)")
ax2.axhline(11.8, color=CORAL, ls="--", lw=1.4, label="Fed Regulatory Minimum (11.8% = 4.5% + 4.3% SCB + 3.0% G-SIB)")
ax2.axhline(14.0, color=TEAL, ls=":", lw=1.3, label="Base Case Management Target CET1 (14.0%)")
for i in [0, 3, 4, 5, 9]:
    ax2.annotate(f"{cet1[i]:.1f}%", (i, cet1[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2.set_ylabel("Standardized CET1 Ratio (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax2.set_ylim(10.0, 18.0)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="lower left", fontsize=7.8, frameon=True, ncol=2)
finish(fig, "chart_14_cet1_rwa_and_regulatory_buffer.png",
       "Fortress Capitalization: Standardized CET1 Ratio, RWA & Buffer vs. 11.8% Min",
       "CET1 glides from 14.9% (Q3 2026A) toward 14.0%–14.3% target, maintaining +250–310 bps above Fed minimum",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 10-Q; MS Financial Model")
log_chart("chart_14_cet1_rwa_and_regulatory_buffer.png", "CET1 Ratio, RWA & Regulatory Buffer", "Standardized RWA ($B) and CET1 ratio vs. 11.8% Fed requirement and 14.0% target.")

# =============================================================================
# CHART 15: ROTCE Durability & TBVPS Compounding (FY22A–FY31E)
# =============================================================================
rotce = row_vals(ws_is, 49, scale=100.0)
tbvps = row_vals(ws_bs, 44, scale=1.0)

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
bars = ax1.bar(FY_LBLS, tbvps, color=STEEL, width=0.58, label="Ending TBVPS ($/sh)")
for b, v in zip(bars, tbvps):
    ax1.text(b.get_x()+b.get_width()/2, v + 1.2, f"${v:.1f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Tangible Book Value Per Share ($ / Share)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 102)

ax2 = ax1.twinx()
ax2.plot(FY_LBLS, rotce, color=TEAL, marker="o", lw=2.4, ms=6.5, label="Return on Tangible Common Equity — ROTCE (%)")
ax2.axhline(20.0, color=CORAL, ls="--", lw=1.3, label="Management 20% Through-the-Cycle ROTCE Goal")
for i in [0, 1, 3, 4, 5, 9]:
    ax2.annotate(f"{rotce[i]:.1f}%", (i, rotce[i]), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax2.set_ylabel("ROTCE (%)", fontsize=9.5, fontweight="bold", color=TEAL)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(10, 32)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True)
finish(fig, "chart_15_rotce_and_tbvps_compounding.png",
       "Durable 24%+ ROTCE & Tangible Book Value Per Share Compounding",
       "TBVPS compounds from $50.00 (FY25A) -> $53.96 (Q326A) -> $60.25 (FY27E) -> $82.61 (FY31E) while returning >80% of earnings",
       "Morgan Stanley FY23/FY25 10-K, Q3 2026 Supplement; MS Financial Model")
log_chart("chart_15_rotce_and_tbvps_compounding.png", "ROTCE & TBVPS Compounding", "Ending TBVPS ($/sh) and ROTCE (%) vs. management's 20% target.")

# =============================================================================
# CHART 16: Shareholder Capital Return Bridge (Common Dividends + Buybacks)
# =============================================================================
cdiv = [-ws_cf.cell(23, c).value / 1e3 for c in FY_COLS]
bb = [-ws_cf.cell(22, c).value / 1e3 for c in FY_COLS]
payout = [ws_cf.cell(31, c).value * 100 for c in FY_COLS]

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
ax1.bar(FY_LBLS, cdiv, color=NAVY, width=0.58, label="Common Cash Dividends ($B)")
ax1.bar(FY_LBLS, bb, bottom=cdiv, color=GOLD, width=0.58, label="Common Share Repurchases ($B)")
for i in range(len(FY_LBLS)):
    t = cdiv[i] + bb[i]
    ax1.text(i, t + 0.5, f"${t:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Total Common Capital Return ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 32)

ax2 = ax1.twinx()
ax2.plot(FY_LBLS, payout, color=TEAL, marker="D", lw=2.0, ms=5.5, label="Total Common Payout Ratio (% of NI, RHS)")
ax2.set_ylabel("Total Payout Ratio (% of NI Common)", fontsize=9.5, fontweight="bold", color=TEAL)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(50, 160)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.3, frameon=True)
finish(fig, "chart_16_capital_return_dividends_buybacks.png",
       "Shareholder Capital Return: Common Dividends & $20B Buyback Engine",
       "Cumulative FY27E–FY31E common capital return totals ~$112B (~42% of current Market Cap) via dividends & buybacks",
       "Morgan Stanley FY23/FY25 10-K, June 24, 2026 Form 8-K; MS Financial Model")
log_chart("chart_16_capital_return_dividends_buybacks.png", "Capital Return: Dividends & Buybacks", "Annual common dividends + share repurchases ($B) and total payout ratio (%).")

# =============================================================================
# CHART 17: Bear / Base / Bull Scenario Comparison (FY27E EPS & Implied Target)
# =============================================================================
scens = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)"]
s_vals = [summary["bear"]["blended_raw"], summary["base"]["blended_raw"], summary["bull"]["blended_raw"]]
s_eps = [summary["bear"]["eps"]["FY27E"], summary["base"]["eps"]["FY27E"], summary["bull"]["eps"]["FY27E"]]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.6))
fig.subplots_adjust(top=0.83, bottom=0.14, wspace=0.28)
b1 = ax1.bar(scens, s_vals, color=[CORAL, NAVY, TEAL], width=0.52)
ax1.axhline(170.88, color=GOLD, ls="--", lw=1.6, label="Current Price ($170.88)")
for b, v in zip(b1, s_vals):
    ret = (v / 170.88 - 1) * 100
    ax1.text(b.get_x()+b.get_width()/2, v + 5, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
ax1.set_title("Implied Blended Equity Value ($/sh)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 315)
ax1.legend(loc="upper left", fontsize=8.3)

b2 = ax2.bar(scens, s_eps, color=[CORAL, STEEL, TEAL], width=0.52)
ax2.axhline(13.66, color=SLATE, ls=":", lw=1.4, label="Street FY27E Consensus ($13.66)")
for b, v in zip(b2, s_eps):
    ax2.text(b.get_x()+b.get_width()/2, v + 0.35, f"${v:.2f}", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=NAVY)
ax2.set_title("FY2027E GAAP Diluted EPS ($/sh)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_ylim(0, 19.5)
ax2.legend(loc="upper left", fontsize=8.3)

finish(fig, "chart_17_scenario_comparison_bear_base_bull.png",
       "Scenario Valuation & FY2027E EPS: Bear ($121) vs. Base ($195) vs. Bull ($266)",
       "Probability-Weighted Expected Value = $194.21 (+13.7% upside), corroborating our $195.00 Base Target",
       "MS Financial Model (Scenarios & Valuation Summary tabs); Yahoo Finance consensus")
log_chart("chart_17_scenario_comparison_bear_base_bull.png", "Bear / Base / Bull Scenario Comparison", "Side-by-side comparison of implied share prices and FY2027E GAAP EPS across all 3 cases.")

# =============================================================================
# CHART 18: Peer Forward P/E Comparison (Global IB & Wealth/AM Universe)
# =============================================================================
p_tks = [ws_comp.cell(r, 2).value for r in range(6, 14)] + ["BLK", "MS (FY27E)"]
p_pes = [ws_comp.cell(r, 9).value for r in range(6, 14)] + [ws_comp.cell(19, 9).value, ws_comp.cell(20, 9).value]
order = np.argsort(p_pes)
p_tks_s = [p_tks[i] for i in order]
p_pes_s = [p_pes[i] for i in order]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.14)
cols_pe = [CORAL if "MS" in t else (TEAL if t in ("BLK", "SCHW", "RJF") else STEEL) for t in p_tks_s]
bars = ax.barh(p_tks_s, p_pes_s, color=cols_pe, height=0.62)
ax.axvline(ws_comp.cell(16, 9).value, color=NAVY, ls="--", lw=1.3, label=f"8-Peer Median ({ws_comp.cell(16,9).value:.1f}x)")
ax.axvline(14.2, color=GOLD, ls="-.", lw=1.4, label="MS Target Multiple (14.2x FY27E)")
for b, v in zip(bars, p_pes_s):
    ax.text(v + 0.25, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.8, fontweight="bold", color=NAVY)
ax.set_xlabel("Forward P/E Multiple (x)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_xlim(0, 20.5)
ax.legend(loc="lower right", fontsize=8.5, frameon=True)
finish(fig, "chart_18_peer_forward_pe_comparison.png",
       "Relative Valuation: Forward P/E Across Global IB, Wealth & Asset Mgmt Peers",
       "MS (12.0x FY27E) trades below JPM (12.6x) and well below BLK (18.0x) despite ~50% Wealth/IM mix",
       "Yahoo Finance (2026-11-27); MS Financial Model (Comparable Companies tab)")
log_chart("chart_18_peer_forward_pe_comparison.png", "Peer Forward P/E Comparison", "Horizontal bar ranking of NTM/FY27E P/E multiples across IB, wealth, and asset manager peers.")

# =============================================================================
# CHART 19: Peer P/TBV vs. ROTCE Regression (R² = 94.4%)
# =============================================================================
p_rot = np.array([ws_comp.cell(r, 7).value * 100 for r in range(6, 14)])
p_ptb = np.array([ws_comp.cell(r, 6).value for r in range(6, 14)])
p_lbl = [ws_comp.cell(r, 2).value for r in range(6, 14)]
slope = ws_comp.cell(24, 4).value / 100.0
intercept = ws_comp.cell(25, 4).value
r2 = ws_comp.cell(26, 4).value * 100

fig, ax = plt.subplots(figsize=(9.0, 5.0))
fig.subplots_adjust(top=0.85, bottom=0.14)
ax.scatter(p_rot, p_ptb, s=95, color=STEEL, edgecolors=NAVY, lw=1.2, zorder=4, label="Peer Banks & Wealth Managers (8 Peers)")
x_line = np.linspace(8, 42, 100)
ax.plot(x_line, intercept + slope * x_line, color=NAVY, ls="--", lw=1.8, label=f"OLS Regression Line (R² = {r2:.1f}%)")
# Plot MS current vs target
ms_rot27 = ws_is.cell(49, 8).value * 100
ms_ptb_cur = ws_comp.cell(20, 6).value
ms_ptb_just = ws_comp.cell(30, 4).value
ax.scatter([ms_rot27], [ms_ptb_cur], s=170, color=CORAL, marker="*", edgecolors="black", lw=0.8, zorder=5, label=f"MS Current: {ms_ptb_cur:.2f}x Q3 TBVPS (FY27E ROTCE {ms_rot27:.1f}%)")
ax.scatter([ms_rot27], [ms_ptb_just], s=130, color=TEAL, marker="D", edgecolors="black", lw=0.8, zorder=5, label=f"MS Justified P/TBV: {ms_ptb_just:.2f}x (50/50 Gordon/OLS)")

offsets = {"GS": (-14, -15), "JPM": (-18, 9), "SCHW": (-26, -15), "RJF": (-16, 10), "SF": (8, -12), "BAC": (8, -10), "C": (8, -10), "UBS": (8, 6)}
for tk, rx, py in zip(p_lbl, p_rot, p_ptb):
    dx, dy = offsets.get(tk, (6, 6))
    ax.annotate(f"{tk} ({py:.2f}x)", (rx, py), textcoords="offset points", xytext=(dx, dy), fontsize=8.3, fontweight="bold", color=NAVY)
ax.set_xlabel("Return on Tangible Common Equity — ROTCE (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylabel("Price / Tangible Book Value (P/TBV, x)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_xlim(7, 43); ax.set_ylim(0.5, 7.0)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
finish(fig, "chart_19_peer_ptbv_vs_rotce_regression.png",
       "Valuation Regression: Price / Tangible Book Value vs. ROTCE (R² = 94.4%)",
       "MS trades at 3.17x Q3 TBVPS (2.84x FY27E TBVPS) vs. 3.19x blended justified P/TBV on 24.6% FY27E ROTCE",
       "Q3 2026 SEC XBRL Filings, Yahoo Finance (2026-11-27); MS Financial Model")
log_chart("chart_19_peer_ptbv_vs_rotce_regression.png", "Peer P/TBV vs. ROTCE Regression", "OLS scatter regression (R² = 94.4%) positioning Morgan Stanley vs. 8 IB/wealth peers.")

# =============================================================================
# CHART 20: Sum-of-the-Parts (SOTP) Equity Value Bridge ($185.28/sh Cross-Check)
# =============================================================================
sotp_lbls = ["Wealth Mgmt\n(16.5x)", "Investment\nMgmt (14.0x)", "Institutional\nSec. (11.2x)", "Less: Pref &\nNCI", "Plus: Excess\nCET1", "Total SOTP\nEquity Value"]
sotp_vals = [
    ws_comp.cell(42, 10).value / 1e3,
    ws_comp.cell(43, 10).value / 1e3,
    ws_comp.cell(44, 10).value / 1e3,
    ws_comp.cell(45, 10).value / 1e3,
    ws_comp.cell(46, 10).value / 1e3,
    ws_comp.cell(47, 10).value / 1e3,
]
starts = [0, sotp_vals[0], sotp_vals[0]+sotp_vals[1], sum(sotp_vals[:3])+sotp_vals[3], sum(sotp_vals[:4]), 0]
heights = [sotp_vals[0], sotp_vals[1], sotp_vals[2], abs(sotp_vals[3]), sotp_vals[4], sotp_vals[5]]
cols_w = [NAVY, TEAL, STEEL, CORAL, GOLD, "#102A43"]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
fig.subplots_adjust(top=0.85, bottom=0.15)
for i in range(len(sotp_lbls)):
    ax.bar(i, heights[i], bottom=starts[i], color=cols_w[i], width=0.56, edgecolor="white")
    top_y = starts[i] + heights[i]
    lbl_v = f"${sotp_vals[i]:+.1f}B" if i in (3, 4) else f"${sotp_vals[i]:.1f}B"
    if i == 5: lbl_v += f"\n(${ws_comp.cell(48,10).value:.2f}/sh)"
    ax.text(i, top_y + 4, lbl_v, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
ax.set_xticks(range(len(sotp_lbls))); ax.set_xticklabels(sotp_lbls, fontsize=8.6)
ax.set_ylabel("Implied Equity Value ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 355)
finish(fig, "chart_20_sotp_valuation_bridge.png",
       "Sum-of-the-Parts (SOTP) Valuation Bridge — FY2027E Cross-Check ($185.28/sh)",
       "Capital-light Wealth ($151.0B) + Investment Management ($16.3B) contribute 56.3% of gross enterprise equity value",
       "MS Financial Model (Comparable Companies tab, SOTP section)")
log_chart("chart_20_sotp_valuation_bridge.png", "Sum-of-the-Parts Valuation Bridge", "Waterfall bridge decomposing SOTP value across WM, IM, IS, Preferred/NCI, and Excess CET1.")

# =============================================================================
# CHART 21: Excess-Capital DDM & Residual Income Present Value Decomposition
# =============================================================================
ddm_pv_cf = ws_dcf["C44"].value / 1e3
ddm_pv_tv = ws_dcf["C47"].value / 1e3
ddm_exc = ws_dcf["C48"].value / 1e3
ri_tce = ws_dcf["H58"].value / 1e3
ri_exp = ws_dcf["H62"].value / 1e3
ri_tv = ws_dcf["H63"].value / 1e3

fig, ax = plt.subplots(figsize=(8.6, 4.7))
fig.subplots_adjust(top=0.84, bottom=0.14)
cats = ["Excess-Capital Equity DDM\n($192.49 / sh)", "Residual Income Model\n($196.22 / sh)", "Current Market Cap\n($170.88 / sh)"]
# Stacked horizontal bars
ax.barh(0, ddm_pv_cf, color=NAVY, height=0.5, label="DDM: PV of 5-Yr Distributable CFs ($76.9B)")
ax.barh(0, ddm_pv_tv, left=ddm_pv_cf, color=STEEL, height=0.5, label="DDM: PV of Terminal Value ($218.6B, 72.5%)")
ax.barh(0, ddm_exc, left=ddm_pv_cf+ddm_pv_tv, color=GOLD, height=0.5, label="DDM: Initial Excess CET1 ($5.9B)")
ax.barh(1, ri_tce, color=TEAL, height=0.5, label="RI: FY26E Anchor TCE ($86.5B)")
ax.barh(1, ri_exp, left=ri_tce, color="#52B788", height=0.5, label="RI: PV of 5-Yr Excess Returns ($56.1B)")
ax.barh(1, ri_tv, left=ri_tce+ri_exp, color=LTBLUE, height=0.5, label="RI: PV of Continuing RI ($164.7B)")
ax.barh(2, ws_dcf["C13"].value/1e3, color=CORAL, height=0.5, label="Current Equity Market Cap ($267.6B)")

for idx, tot in [(0, ddm_pv_cf+ddm_pv_tv+ddm_exc), (1, ri_tce+ri_exp+ri_tv), (2, ws_dcf["C13"].value/1e3)]:
    ax.text(tot + 3.5, idx, f"${tot:.1f}B", va="center", fontsize=9.2, fontweight="bold", color=NAVY)
ax.set_yticks([0, 1, 2]); ax.set_yticklabels(cats, fontsize=9, fontweight="bold")
ax.set_xlabel("Common Equity Value ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_xlim(0, 365)
ax.legend(loc="lower right", fontsize=7.6, frameon=True, ncol=2)
finish(fig, "chart_21_ddm_vs_residual_income_bridge.png",
       "Intrinsic Value Convergence: Excess-Capital DDM ($192.49) vs. Residual Income ($196.22)",
       "Two mathematically distinct intrinsic equity models converge within 1.9% (+12.6% to +14.8% above current Market Cap)",
       "MS Financial Model (DCF tab; Ke = 10.43%, g = 3.50%, Strict EOY Discounting)")
log_chart("chart_21_ddm_vs_residual_income_bridge.png", "DDM vs. Residual Income Bridge", "Present value decomposition comparing Excess-Capital DDM, Residual Income, and Market Cap.")

# =============================================================================
# CHART 28 (CORE PRIORITY): DCF Sensitivity 2-Way Heatmap (Ke vs. Terminal g)
# =============================================================================
sens_mat = np.array(summary["base"]["sensitivity_5x5"])
ke_lbls = [f"{v:.2f}%" for v in summary["base"]["sensitivity_ke"]]
g_lbls = [f"{v:.2f}%" for v in summary["base"]["sensitivity_g"]]

fig, ax = plt.subplots(figsize=(8.6, 5.2))
fig.subplots_adjust(top=0.84, bottom=0.14)
hm = sns.heatmap(sens_mat, annot=True, fmt=".2f", cmap="RdYlGn", center=170.88,
                 xticklabels=g_lbls, yticklabels=ke_lbls, linewidths=0.8, linecolor="white",
                 cbar_kws={"label": "Implied Equity Value ($/Share)", "format": "$%.0f"},
                 annot_kws={"size": 9.5, "weight": "bold"}, ax=ax)
# Prefix $ on cell annotations and highlight Base Case center cell (2,2)
for t in ax.texts:
    t.set_text(f"${t.get_text()}")
rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8)
ax.add_patch(rect)
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
ax.set_ylabel("CAPM Cost of Equity (Ke)", fontsize=10, fontweight="bold", color=NAVY)
finish(fig, "chart_28_dcf_sensitivity_heatmap.png",
       "Excess-Capital Equity DDM Sensitivity Matrix: Ke vs. Terminal Growth ($/Share)",
       "Center Cell [10.43% Ke, 3.50% g] = $192.49 | ±50 bps Range: $170.94–$221.24 | Centered on $170.88 Current Price",
       "MS Financial Model (DCF tab, cells B70:F74, live closed-form formulas)")
log_chart("chart_28_dcf_sensitivity_heatmap.png", "DDM Sensitivity 2-Way Heatmap", "Core priority 5x5 sensitivity heatmap (Ke vs. g) formatted as $xx.xx floats.")

# =============================================================================
# CHART 32 (CORE PRIORITY): Valuation Football Field (All 7 Methodologies)
# =============================================================================
ff_labels = [
    "Excess-Capital Equity DDM\n(50% Wt; ±50 bps)",
    "Justified P/TBV vs. ROTCE\n(25% Wt; Gordon/OLS)",
    "Forward P/E Comps\n(25% Wt; 12.7x–15.7x)",
    "Cross-Check: Exit P/E DDM\n(0% Wt; 13.5x FY31E)",
    "Cross-Check: Residual Income\n(0% Wt; EOY at Ke)",
    "Cross-Check: SOTP\n(0% Wt; WM+IM+IS)",
    "52-Week NYSE Range\n(Market Reference)",
]
ff_low  = [ws_val.cell(r, 2).value for r in range(6, 13)]
ff_base = [ws_val.cell(r, 3).value for r in range(6, 13)]
ff_high = [ws_val.cell(r, 4).value for r in range(6, 13)]

fig, ax = plt.subplots(figsize=(9.4, 5.4))
fig.subplots_adjust(top=0.85, bottom=0.13, left=0.27)
y_pos = np.arange(len(ff_labels))[::-1]
bar_cols = [NAVY, STEEL, TEAL, LTBLUE, "#52B788", GOLD, GRAY]

for i, y in enumerate(y_pos):
    ax.barh(y, ff_high[i] - ff_low[i], left=ff_low[i], height=0.54, color=bar_cols[i], alpha=0.88, edgecolor=NAVY, lw=0.7)
    ax.scatter([ff_base[i]], [y], color="white", edgecolors="black", s=48, zorder=5)
    ax.text(ff_low[i] - 2.5, y, f"${ff_low[i]:.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color=SLATE)
    ax.text(ff_high[i] + 2.5, y, f"${ff_high[i]:.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.text(ff_base[i], y + 0.34, f"${ff_base[i]:.2f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)

ax.axvline(170.88, color=CORAL, ls="--", lw=1.8, label="Current Price: $170.88 (2026-11-27)")
ax.axvline(195.00, color=GREEN, ls="-", lw=2.0, label="12M Target Price: $195.00 (+14.1% | HOLD)")
ax.set_yticks(y_pos); ax.set_yticklabels(ff_labels, fontsize=8.5, fontweight="bold")
ax.set_xlabel("Implied Equity Value Per Share ($)", fontsize=9.8, fontweight="bold", color=NAVY)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlim(135, 255)
ax.legend(loc="lower right", fontsize=8.5, frameon=True, framealpha=0.95)
finish(fig, "chart_32_valuation_football_field.png",
       "Morgan Stanley (NYSE: MS) — Multi-Methodology Valuation Football Field",
       "Tight convergence across all 6 valuation methodologies ($185.28–$203.01) around $195.00 Target Price",
       "MS Financial Model (Valuation Summary tab); Yahoo Finance (2026-11-27)")
log_chart("chart_32_valuation_football_field.png", "Valuation Football Field", "Core priority football field comparing all 6 valuation methodologies and 52-week range vs. $170.88 & $195.00.")

# =============================================================================
# WRITE chart_index.txt
# =============================================================================
idx_lines = [
    "MORGAN STANLEY (NYSE: MS) — INITIATING COVERAGE CHART INDEX",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    f"Report Date: 2026-11-30 | Market Close: 2026-11-27 ($170.88) | Total Charts Generated: {len(index_entries)} (300 DPI PNG)",
    "=" * 95,
    "",
]
for i, (fn, title, desc) in enumerate(index_entries, start=1):
    idx_lines.append(f"{i:02d}. {fn}")
    idx_lines.append(f"    Title: {title}")
    idx_lines.append(f"    Description: {desc}")
    idx_lines.append("")

idx_lines.append("OMITTED NON-DISCLOSED CHARTS (Per No-Fabrication Guardrail):")
idx_lines.append("- Private funding rounds / startup cap-table charts: Not applicable to 91-year-old public G-SIB bank.")
idx_lines.append("- SaaS customer cohort / ARR waterfall charts: Not applicable to bank/wealth reporting; replaced with Wealth Management Client Assets, NNA, Fee-Based Penetration, CET1/RWA, ROTCE/TBVPS, and SOTP charts.")

(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
print(f"\nSuccessfully generated {len(index_entries)} charts + chart_index.txt in {CHART_DIR}")
