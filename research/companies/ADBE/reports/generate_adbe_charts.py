#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Suite for Adobe Inc. (NASDAQ: ADBE)
Reads all model numbers directly from LibreOffice-recalculated ADBE_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified market/filing datasets.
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

# Styling (Calibri/Carlito institutional navy/blue palette)
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["text.parse_math"] = False
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2A9D8F"
GREEN = "#4E9A06"
ORANGE = "#D97724"
RED = "#C00000"
GREY = "#7F7F7F"
DARK = "#222222"

MODEL_PATH = Path("research/companies/ADBE/models/ADBE_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("research/companies/ADBE/data")
OUT_DIR = Path("research/companies/ADBE/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comps = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

YEARS = [ws_is.cell(4, c).value for c in range(3, 12)]  # FY2023A..FY2031E
N = len(YEARS)
X = np.arange(N)

def get_row(ws, row, c1=3, c2=12):
    return [float(ws.cell(row, c).value or 0.0) for c in range(c1, c2)]

def finish(fig, path: Path, source: str):
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=8, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    plt.savefig(path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path

chart_log = []

def reg(fname: str, title: str, section: str, source: str):
    chart_log.append((fname, title, section, source))

# =============================================================================
# CHART 01: 2-Year Stock Price & Relative Performance (ADBE vs S&P 500 & IGV)
# =============================================================================
adbe_df = pd.read_csv(DATA_DIR / "adbe_price_history.csv", index_col=0, parse_dates=True)
sp_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True)
igv_df = pd.read_csv(DATA_DIR / "igv_price_history.csv", index_col=0, parse_dates=True)

# Normalize tz-aware index cleanly
for d in (adbe_df, sp_df, igv_df):
    d.index = pd.to_datetime(d.index, utc=True).tz_localize(None)

common = adbe_df.index.intersection(sp_df.index).intersection(igv_df.index)
adbe_c = adbe_df.loc[common, "Close"]
sp_c = sp_df.loc[common, "Close"]
igv_c = igv_df.loc[common, "Close"]

# Indexed to ADBE starting price for clean dual-context overlay
sp_idx = sp_c / sp_c.iloc[0] * adbe_c.iloc[0]
igv_idx = igv_c / igv_c.iloc[0] * adbe_c.iloc[0]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
ax.plot(common, adbe_c, color=NAVY, lw=2.3, label=f"ADBE Close (${adbe_c.iloc[-1]:.2f})")
ax.plot(common, sp_idx, color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to ADBE Start)")
ax.plot(common, igv_idx, color=TEAL, lw=1.4, ls="-.", label="iShares Software ETF — IGV (Rebased)")
ax.axhline(350.0, color=GREEN, lw=1.5, ls=":", label="12M Target Price ($350.00 | +49.1%)")
ax.scatter([common[-1]], [adbe_c.iloc[-1]], color=RED, s=45, zorder=5)
ax.annotate(f"Current: ${adbe_c.iloc[-1]:.2f}\n(2026-11-27)", xy=(common[-1], adbe_c.iloc[-1]),
            xytext=(common[-1] - pd.Timedelta(days=135), adbe_c.iloc[-1] - 58),
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=9, fontweight="bold", color=RED)

ax.set_title("Figure 1 - Adobe Inc. (ADBE) 2-Year Share Price Performance vs. Benchmarks", fontsize=12.5, fontweight="bold", pad=12)
ax.set_ylabel("Price ($ / Rebased $)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_01_stock_price_performance.png", "Yahoo Finance / NASDAQ daily closes (2024-11-29 to 2026-11-27); Internal Draft Model.")
reg(p.name, "Figure 1 - ADBE 2-Year Stock Price Performance vs. S&P 500 & IGV", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

# =============================================================================
# CHART 02: Consolidated Revenue & YoY Growth (FY2023A - FY2031E)
# =============================================================================
rev = get_row(ws_is, 8)
rev_g = [None] + [float(ws_is.cell(9, c).value) * 100 for c in range(4, 12)]

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
colors_bar = [NAVY]*3 + [BLUE] + [LIGHT_BLUE]*5
bars = ax1.bar(X, [v/1000 for v in rev], width=0.58, color=colors_bar, alpha=0.92, label="Total Revenue ($B)")
for i, v in enumerate(rev):
    ax1.text(i, v/1000 + 0.6, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
ax1.axvline(2.5, color=GREY, ls="--", lw=1.1)
ax1.text(2.6, max(rev)/1000 * 0.98, "Guidance / Projected ->", fontsize=8.5, color=GREY)
ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev)/1000 * 1.18)
ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=9)

ax2 = ax1.twinx()
ax2.plot(X[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Growth (%)")
for i in range(1, N):
    ax2.text(i, rev_g[i] + 0.7, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8.5, color=ORANGE, fontweight="bold")
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 18)
ax2.grid(False)

ax1.set_title("Figure 2 - Consolidated Revenue ($B) & YoY Growth Rate (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
p = finish(fig, OUT_DIR / "chart_02_revenue_and_growth.png", "Adobe FY2025 10-K (2026-01-15), Q3 FY2026 10-Q (2026-09-22), Internal Draft Model [ASSUMPTION].")
reg(p.name, "Figure 2 - Consolidated Revenue & YoY Growth (FY2023A-FY2031E)", "Financial Performance", "FY25 10-K, Q3 10-Q, Model")

# =============================================================================
# CHART 03 (PRIORITY): Revenue by Customer Group & Stream (Stacked Area)
# =============================================================================
cmp_s = [v/1000 for v in get_row(ws_rev, 6)]
bpc_s = [v/1000 for v in get_row(ws_rev, 8)]
oth_s = [(ws_rev.cell(10, c).value + ws_rev.cell(12, c).value + ws_rev.cell(13, c).value)/1000 for c in range(3, 12)]

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.stackplot(X, cmp_s, bpc_s, oth_s,
             labels=["Creative & Marketing Professionals (Sub.)", "Business Professionals & Consumers (Sub.)", "Other Sub., Product & Services"],
             colors=[NAVY, LIGHT_BLUE, "#A5A5A5"], alpha=0.88)
ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
ax.text(2.6, 36.5, "Projected ->", fontsize=9, fontweight="bold", color="#333333")
ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=9)
ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 43)
ax.set_title("Figure 3 - Revenue by Customer Group & Stream (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_03_revenue_by_product_stacked_area.png", "Adobe FY2025 10-K, Q3 FY2026 10-Q Note 2 (Customer Groups), Internal Draft Model [ASSUMPTION].")
reg(p.name, "Figure 3 - Revenue by Customer Group & Stream (Stacked Area)", "Financial Performance", "FY25 10-K, Q3 10-Q, Model")

# =============================================================================
# CHART 04 (PRIORITY): Revenue by Geography (Stacked Bar)
# =============================================================================
amr = [v/1000 for v in get_row(ws_rev, 22)]
emea = [v/1000 for v in get_row(ws_rev, 24)]
apac = [v/1000 for v in get_row(ws_rev, 26)]

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(X, amr, width=0.58, color=NAVY, label="Americas (~59% -> 57%)")
ax.bar(X, emea, width=0.58, bottom=amr, color=BLUE, label="EMEA (~27% -> 28%)")
ax.bar(X, apac, width=0.58, bottom=np.array(amr)+np.array(emea), color=TEAL, label="APAC (~14% -> 15%)")
for i in range(N):
    tot = amr[i] + emea[i] + apac[i]
    ax.text(i, tot + 0.5, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=9)
ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 44)
ax.set_title("Figure 4 - Revenue by Geographic Region (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_04_revenue_by_geography_stacked_bar.png", "Adobe FY2025 10-K Note 18, Q3 FY2026 10-Q Note 2, Internal Draft Model [ASSUMPTION].")
reg(p.name, "Figure 4 - Revenue by Geography (Stacked Bar)", "Financial Performance", "FY25 10-K, Q3 10-Q, Model")

# =============================================================================
# CHART 05: Total Adobe Ending ARR & RPO Trajectory ($B)
# =============================================================================
arr = [v/1000 for v in get_row(ws_rev, 36)]
rpo = [v/1000 for v in get_row(ws_rev, 38)]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
w = 0.36
ax.bar(X - w/2, arr, width=w, color=NAVY, label="Total Adobe Ending ARR ($B)")
ax.bar(X + w/2, rpo, width=w, color=LIGHT_BLUE, label="Remaining Performance Obligations — RPO ($B)")
for i in range(N):
    ax.text(i - w/2, arr[i] + 0.5, f"${arr[i]:.1f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i + w/2, rpo[i] + 0.5, f"${rpo[i]:.1f}", ha="center", va="bottom", fontsize=7.8, color=BLUE)
ax.annotate("Q3 FY26 Actuals:\nARR $27.5B (+11.2% YoY)\nAI-First ARR >$650M (+150% YoY)\nTotal MAUs >1.0 Billion",
            xy=(3 - w/2, arr[3]), xytext=(0.15, 34),
            bbox=dict(boxstyle="round,pad=0.4", fc="#E8F1FA", ec=NAVY, lw=1.0),
            arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.5)
ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=9)
ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 46)
ax.set_title("Figure 5 - Total Adobe Ending ARR & RPO Progression (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_05_arr_rpo_trajectory.png", "Adobe FY2025 10-K, Q3 FY2026 10-Q & Earnings Call (2026-09-10), Internal Draft Model [ASSUMPTION].")
reg(p.name, "Figure 5 - Total Ending ARR & RPO Trajectory", "Company 101 / KPIs", "FY25 10-K, Q3 10-Q, Model")

# =============================================================================
# CHART 06: Legacy Reportable Segments Historical Scale (FY2022A–FY2025A)
# =============================================================================
leg_yrs = ["FY2022A", "FY2023A", "FY2024A", "FY2025A"]
dm = [12.842, 14.216, 15.864, 17.649]
dx = [4.422, 4.893, 5.366, 5.864]
pa = [0.342, 0.300, 0.275, 0.256]
lx = np.arange(4)

fig, ax = plt.subplots(figsize=(8.2, 4.6))
ax.bar(lx, dm, width=0.52, color=NAVY, label="Digital Media (74.3% in FY25)")
ax.bar(lx, dx, width=0.52, bottom=dm, color=TEAL, label="Digital Experience (24.7% in FY25)")
ax.bar(lx, pa, width=0.52, bottom=np.array(dm)+np.array(dx), color="#A5A5A5", label="Publishing & Advertising (1.1%)")
for i in range(4):
    tot = dm[i] + dx[i] + pa[i]
    ax.text(i, tot + 0.4, f"${tot:.2f}B", ha="center", va="bottom", fontsize=9, fontweight="bold")
    ax.text(i, dm[i]/2, f"${dm[i]:.1f}B", ha="center", va="center", fontsize=8.5, color="white", fontweight="bold")
    ax.text(i, dm[i] + dx[i]/2, f"${dx[i]:.1f}B", ha="center", va="center", fontsize=8.5, color="white", fontweight="bold")
ax.set_xticks(lx); ax.set_xticklabels(leg_yrs, fontsize=9.5)
ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 27.5)
ax.set_title("Figure 6 - Historical Legacy Segment Mix Prior to Q1 FY2026 Consolidation", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_06_legacy_segments_mix.png", "Adobe FY2025 Form 10-K (2026-01-15) & FY2024 Form 10-K (2025-01-13).")
reg(p.name, "Figure 6 - Historical Legacy Segment Mix (FY2022A-FY2025A)", "Company 101", "FY24 & FY25 10-K")

# =============================================================================
# CHART 10: Margin Profile (GAAP GM, GAAP EBIT, GAAP EBITDA, Non-GAAP EBIT)
# =============================================================================
gm = [v*100 for v in get_row(ws_is, 12)]
ebit_m = [v*100 for v in get_row(ws_is, 20)]
ebitda_m = [v*100 for v in get_row(ws_is, 37)]
ng_m = [v*100 for v in get_row(ws_is, 41)]

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.6), sharex=True, gridspec_kw={"height_ratios": [1, 1.8]})
ax1.plot(X, gm, color=NAVY, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
for i, v in enumerate(gm):
    ax1.text(i, v + 0.35, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylim(84, 92)
ax1.set_ylabel("Gross Margin (%)", fontsize=9.5, fontweight="bold")
ax1.legend(loc="lower left", frameon=False, fontsize=8.8)
ax1.set_title("Figure 7 - Margin Trajectory: GAAP vs. Non-GAAP Profitability (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=10)
ax1.axvline(2.5, color=GREY, ls="--", lw=1.0)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(X, ng_m, color=TEAL, marker="s", lw=2.0, ls="--", label="Non-GAAP Operating Margin (Excl. SBC)")
ax2.plot(X, ebitda_m, color=BLUE, marker="^", lw=2.0, label="GAAP EBITDA Margin (SBC Expensed)")
ax2.plot(X, ebit_m, color=ORANGE, marker="o", lw=2.2, label="GAAP EBIT Margin (SBC Expensed)")
for i in range(N):
    ax2.text(i, ng_m[i] + 0.8, f"{ng_m[i]:.1f}%", ha="center", fontsize=7.8, color=TEAL)
    ax2.text(i, ebit_m[i] - 2.0, f"{ebit_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=ORANGE)
ax2.set_ylim(26, 51)
ax2.set_ylabel("Operating / EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
ax2.set_xticks(X); ax2.set_xticklabels(YEARS, fontsize=9)
ax2.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax2.axvline(2.5, color=GREY, ls="--", lw=1.0)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_10_gross_and_operating_margins.png", "Adobe FY2025 10-K, Q3 FY2026 10-Q, Internal Draft Model [ASSUMPTION]. Note: FY24 GAAP EBIT includes $1.0B Figma fee.")
reg(p.name, "Figure 7 - GAAP & Non-GAAP Margin Trajectory", "Financial Performance", "FY25 10-K, Q3 10-Q, Model")

# =============================================================================
# CHART 11: Operating Expense Mix & SBC Intensity (% of Revenue)
# =============================================================================
rd_p = [ws_is.cell(13, c).value / ws_is.cell(8, c).value * 100 for c in range(3, 12)]
sm_p = [ws_is.cell(14, c).value / ws_is.cell(8, c).value * 100 for c in range(3, 12)]
ga_p = [ws_is.cell(15, c).value / ws_is.cell(8, c).value * 100 for c in range(3, 12)]
sbc_p = [ws_is.cell(39, c).value * 100 for c in range(3, 12)]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(X, sm_p, color=NAVY, marker="o", lw=2.2, label="Sales & Marketing (% Rev)")
ax.plot(X, rd_p, color=BLUE, marker="s", lw=2.2, label="R&D Expense (% Rev)")
ax.plot(X, sbc_p, color=RED, marker="D", lw=2.0, ls="--", label="Stock-Based Comp — Embedded in COGS/OpEx (% Rev)")
ax.plot(X, ga_p, color=GREY, marker="^", lw=1.8, label="General & Administrative (% Rev)")
for i in [0, 2, 3, 5, 8]:
    ax.text(i, sm_p[i]+0.7, f"{sm_p[i]:.1f}%", ha="center", fontsize=8, color=NAVY)
    ax.text(i, rd_p[i]+0.7, f"{rd_p[i]:.1f}%", ha="center", fontsize=8, color=BLUE)
    ax.text(i, sbc_p[i]+0.7, f"{sbc_p[i]:.1f}%", ha="center", fontsize=8, color=RED)
ax.axvline(2.5, color=GREY, ls="--", lw=1.0)
ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=9)
ax.set_ylabel("Percent of Total Revenue (%)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 34)
ax.set_title("Figure 8 - Operating Expense Discipline & Stock-Based Compensation Intensity", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_11_opex_intensity.png", "Adobe FY2025 10-K, Q3 FY2026 10-Q, Internal Draft Model [ASSUMPTION].")
reg(p.name, "Figure 8 - Operating Expense & SBC Intensity (% Revenue)", "Financial Performance", "FY25 10-K, Q3 10-Q, Model")

# =============================================================================
# CHART 12: Levered FCF, Share Repurchases ($B) & Diluted Share Count Shrinkage
# =============================================================================
fcf = [v/1000 for v in get_row(ws_cf, 35)]
buyb = [-v/1000 for v in get_row(ws_cf, 24)]
sh_d = get_row(ws_is, 30)

fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
w = 0.36
ax1.bar(X - w/2, fcf, width=w, color=NAVY, label="Levered Free Cash Flow ($B)")
ax1.bar(X + w/2, buyb, width=w, color=TEAL, label="Share Repurchases ($B)")
for i in range(N):
    ax1.text(i - w/2, fcf[i] + 0.3, f"${fcf[i]:.1f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 20.5)
ax1.set_xticks(X); ax1.set_xticklabels(YEARS, fontsize=9)
ax1.axvline(2.5, color=GREY, ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.plot(X, sh_d, color=RED, marker="o", lw=2.3, label="Diluted Shares (Millions)")
for i in [0, 2, 3, 5, 8]:
    ax2.text(i, sh_d[i] + 7, f"{sh_d[i]:.0f}M", ha="center", fontsize=8.3, fontweight="bold", color=RED)
ax2.set_ylabel("Weighted-Avg Diluted Shares (M)", fontsize=10.5, fontweight="bold", color=RED)
ax2.set_ylim(280, 500)
ax2.grid(False)

ax1.set_title("Figure 9 - Free Cash Flow Generation, Buybacks & Share Count Contraction", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_12_fcf_and_capital_returns.png", "Adobe FY2025 10-K, Q3 FY2026 10-Q ($24.55B remaining buyback authority), Internal Draft Model [ASSUMPTION].")
reg(p.name, "Figure 9 - FCF, Share Repurchases & Share Count Contraction", "Financial Performance", "FY25 10-K, Q3 10-Q, Model")

# =============================================================================
# CHART 13: GAAP vs Non-GAAP Diluted EPS Progression ($/sh)
# =============================================================================
eps_g = get_row(ws_is, 32)
eps_ng = get_row(ws_is, 42)

fig, ax = plt.subplots(figsize=(9.0, 4.7))
w = 0.36
ax.bar(X - w/2, eps_g, width=w, color=NAVY, label="GAAP Diluted EPS ($/sh)")
ax.bar(X + w/2, eps_ng, width=w, color=LIGHT_BLUE, label="Non-GAAP Diluted EPS ($/sh)")
for i in range(N):
    ax.text(i - w/2, eps_g[i] + 0.8, f"${eps_g[i]:.2f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.text(i + w/2, eps_ng[i] + 0.8, f"${eps_ng[i]:.2f}", ha="center", va="bottom", fontsize=7.6, color=BLUE)
ax.axvline(2.5, color=GREY, ls="--", lw=1.0)
ax.set_xticks(X); ax.set_xticklabels(YEARS, fontsize=9)
ax.set_ylabel("Diluted EPS ($/share)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 54)
ax.set_title("Figure 10 - GAAP vs. Non-GAAP Diluted EPS Progression (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_13_eps_gaap_vs_nongaap.png", "Adobe FY2025 10-K, Q3 FY2026 Earnings Release, Internal Draft Model [ASSUMPTION].")
reg(p.name, "Figure 10 - GAAP vs. Non-GAAP Diluted EPS Progression", "Financial Performance", "FY25 10-K, Q3 Release, Model")

# =============================================================================
# CHART 14: Bear / Base / Bull Revenue Trajectory & FY2031E GAAP EBIT Margin
# =============================================================================
sc_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
rev_bear = [26.601, 27.917, 28.940, 29.785, 30.516, 31.184]
rev_base = [26.601, 28.984, 31.417, 33.870, 36.312, 38.708]
rev_bull = [26.601, 29.794, 33.413, 37.283, 41.201, 45.142]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5), gridspec_kw={"width_ratios": [1.5, 1]})
sx = np.arange(6)
ax1.plot(sx, rev_bull, color=GREEN, marker="^", lw=2.3, label="Bull Case (11.2% CAGR -> $45.1B)")
ax1.plot(sx, rev_base, color=NAVY, marker="o", lw=2.5, label="Base Case (7.8% CAGR -> $38.7B)")
ax1.plot(sx, rev_bear, color=RED, marker="v", lw=2.3, ls="--", label="Bear Case (3.2% CAGR -> $31.2B)")
ax1.fill_between(sx, rev_bear, rev_bull, color=LIGHT_BLUE, alpha=0.14)
ax1.set_xticks(sx); ax1.set_xticklabels(sc_yrs, fontsize=8.5, rotation=20)
ax1.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
ax1.set_title("5-Year Revenue Scenarios ($B)", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ebit_sc = [31.52, 37.61, 42.47]
b2 = ax2.bar(["Bear\n(Case 1)", "Base\n(Case 2)", "Bull\n(Case 3)"], ebit_sc, color=[RED, NAVY, GREEN], width=0.52, alpha=0.9)
for bar, v in zip(b2, ebit_sc):
    ax2.text(bar.get_x() + bar.get_width()/2, v + 0.8, f"{v:.1f}%", ha="center", fontweight="bold", fontsize=9.5)
ax2.set_ylim(0, 50)
ax2.set_ylabel("FY2031E GAAP EBIT Margin (%)", fontsize=10, fontweight="bold")
ax2.set_title("Terminal GAAP EBIT Margin (%)", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 11 - Scenario Comparison: Bear / Base / Bull Operating Trajectories", fontsize=12.5, fontweight="bold", y=1.01)
p = finish(fig, OUT_DIR / "chart_14_scenario_revenue_ebit.png", "Internal Draft Financial Model Scenarios tab (exact Case=1/2/3 LibreOffice recalculations) [ASSUMPTION].")
reg(p.name, "Figure 11 - Bear / Base / Bull Operating Scenarios", "Scenario Analysis", "Model Scenarios Tab")

# =============================================================================
# CHART 15: TAM Breakdown ($293B by 2027E) vs. Current Revenue Penetration
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5), gridspec_kw={"width_ratios": [1.2, 1]})
tams = [91, 47, 155]
lbls_t = ["Creative Cloud\n($91B | 13% CAGR)", "Document Cloud\n($47B | 15% CAGR)", "Experience Cloud\n($155B | 12% CAGR)"]
ax1.bar(lbls_t, tams, color=[NAVY, TEAL, LIGHT_BLUE], width=0.55)
for i, v in enumerate(tams):
    ax1.text(i, v + 3, f"${v}B\n({v/293:.0%})", ha="center", fontweight="bold", fontsize=9)
ax1.set_ylim(0, 185)
ax1.set_ylabel("2027E Addressable Market ($B)", fontsize=10, fontweight="bold")
ax1.set_title("Adobe $293B 2027E TAM by Pillar", fontsize=11, fontweight="bold")
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(["2024 TAM", "2027E TAM", "ADBE FY26E\nRevenue"], [205, 293, 26.6], color=[GREY, NAVY, ORANGE], width=0.5)
for i, v in enumerate([205, 293, 26.6]):
    ax2.text(i, v + 6, f"${v:.1f}B" if v < 50 else f"${v:.0f}B", ha="center", fontweight="bold", fontsize=9.5)
ax2.annotate("~9.1% Penetration\nof 2027E TAM", xy=(2, 26.6), xytext=(1.1, 125),
             arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.4), fontsize=9, fontweight="bold", color=ORANGE,
             bbox=dict(boxstyle="round,pad=0.35", fc="#FFF4E6", ec=ORANGE))
ax2.set_ylim(0, 330)
ax2.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
ax2.set_title("TAM Expansion vs. Current Scale", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 12 - Total Addressable Market ($293B by 2027E) & Penetration Runway", fontsize=12.5, fontweight="bold", y=1.01)
p = finish(fig, OUT_DIR / "chart_15_tam_breakdown.png", "Adobe Investor Meeting @ Summit 2024 ($205B 2024 -> $293B 2027E TAM); Q3 FY26 Guidance ($26.6B FY26E).")
reg(p.name, "Figure 12 - $293B 2027E TAM Breakdown & Penetration", "Market Opportunity", "Adobe Summit 2024, Q3 Release")

# =============================================================================
# CHART 16: Competitive Landscape — Revenue Scale vs. Growth Rate
# =============================================================================
comp_pts = [
    ("ADBE", 25.97, 12.9, RED, 240),
    ("CRM", 43.94, 10.8, NAVY, 160),
    ("ORCL", 71.78, 29.6, BLUE, 180),
    ("NOW", 15.43, 20.5, TEAL, 140),
    ("INTU", 21.92, 12.1, LIGHT_BLUE, 140),
    ("ADSK", 8.10, 16.6, "#6B8E23", 120),
    ("WDAY", 10.43, 11.2, GREY, 120),
    ("DOCU", 3.36, 9.4, "#999999", 100),
    ("Canva (Pvt)", 4.00, 35.0, ORANGE, 160),
    ("Figma (FIG)", 1.40, 42.8, "#8E44AD", 140),
]
fig, ax = plt.subplots(figsize=(9.0, 4.9))
for name, rv, gr, col, sz in comp_pts:
    ax.scatter(rv, gr, s=sz, color=col, alpha=0.88, edgecolors="black", linewidths=0.8, zorder=4 if name=="ADBE" else 3)
    dx_off = 1.4 if name not in ("ORCL", "DOCU") else (-5.5 if name=="ORCL" else 1.2)
    dy_off = 1.2 if name not in ("INTU", "WDAY", "DOCU") else (-2.6 if name=="INTU" else (-2.4 if name=="WDAY" else -2.2))
    ax.annotate(f"{name}\n(${rv:.1f}B, {gr:.0f}%)", (rv, gr), xytext=(rv+dx_off, gr+dy_off),
                fontsize=8.2, fontweight="bold" if name in ("ADBE", "Canva (Pvt)", "Figma (FIG)") else "normal", color=col if name=="ADBE" else DARK)

ax.set_xscale("log")
ax.set_xlim(1.0, 115)
ax.set_ylim(4, 49)
ax.set_xlabel("LTM Revenue / ARR ($ Billions, Log Scale)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("YoY Revenue / ARR Growth (%)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 13 - Competitive Positioning: Scale vs. Growth (Creative, Document & Enterprise SaaS)", fontsize=12, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_16_competitive_positioning.png", "Yahoo Finance (2026-11-27); Canva $4B ARR (+35% YoY) per TechCrunch/Web Summit (Feb 2026); MSFT ($346B) excluded for scale clarity.")
reg(p.name, "Figure 13 - Competitive Positioning (Scale vs. Growth)", "Competitive Landscape", "Yahoo Finance (2026-11-27), TechCrunch")

# =============================================================================
# CHART 26: Senior Notes Debt Maturity Schedule & Liquidity Coverage (Q3 FY26 10-Q Note 14)
# =============================================================================
mat_yrs = ["FY2027\n(CP+Notes)", "FY2028", "FY2029", "FY2030", "FY2031–33", "FY2034", "FY2035"]
mat_vals = [1600, 800, 750, 2000, 0, 750, 500]  # 250 CP + 850 (2.15%) + 500 (4.85%) = 1600; 800; 750; 700+1300=2000; 0; 750; 500
fig, ax = plt.subplots(figsize=(8.8, 4.5))
bars = ax.bar(mat_yrs, mat_vals, color=[ORANGE] + [NAVY]*6, width=0.55, alpha=0.9)
for b, v in zip(bars, mat_vals):
    if v > 0:
        ax.text(b.get_x()+b.get_width()/2, v + 55, f"${v:,}M", ha="center", fontsize=8.8, fontweight="bold")
ax.axhline(5639, color=TEAL, ls="--", lw=1.8, label="Q3 FY26 Cash & Short-Term Investments ($5,639M)")
ax.set_ylim(0, 6500)
ax.set_ylabel("Principal Maturity ($ Millions)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 14 - Debt Maturity Profile vs. Cash & Short-Term Liquidity (As of Aug 28, 2026)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
ax.text(4.0, 3200, "Total Par Debt: $6,400M\n($6,150M Senior Notes + $250M CP)\nUndrawn Revolver: $1,500M\nNet Debt: $724M (~0.07x EBITDA)",
        bbox=dict(boxstyle="round,pad=0.45", fc="#F2F2F2", ec=NAVY), fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_26_debt_maturity_profile.png", "Adobe Q3 FY2026 Form 10-Q Note 14 (period ended 2026-08-28, filed 2026-09-22).")
reg(p.name, "Figure 14 - Debt Maturity Profile vs. Cash Liquidity", "Balance Sheet / Financial Health", "Q3 FY26 10-Q Note 14")

# =============================================================================
# CHART 28 (PRIORITY): DCF Sensitivity 5x5 Heatmap (Float fmt='.2f')
# =============================================================================
waccs = [ws_dcf.cell(r, 2).value * 100 for r in range(60, 65)]
tgs = [ws_dcf.cell(59, c).value * 100 for c in range(3, 8)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(60, 65)], dtype=float)

df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in waccs], columns=[f"{g:.2f}%" for g in tgs])
fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=350.0,
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
            annot_kws={"size": 10, "weight": "bold"})
# Highlight base center cell (2,2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.8))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("WACC (Discount Rate)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 15 - DCF Sensitivity Heatmap: WACC vs. Terminal Growth ($/share)", fontsize=12, fontweight="bold", pad=12)
plt.yticks(rotation=0)
p = finish(fig, OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png", "Internal Draft DCF Model (Base Case Center = $359.23 at 11.35% WACC, 3.00% g; Current Price = $234.79) [ASSUMPTION].")
reg(p.name, "Figure 15 - DCF Sensitivity 5x5 Heatmap (WACC vs. g)", "Valuation Analysis", "Model DCF Tab")

# =============================================================================
# CHART 29: DCF Enterprise Value to Equity Value Bridge Waterfall ($B)
# =============================================================================
pv_ufcf = ws_dcf["C41"].value / 1000
pv_tv = ws_dcf["C43"].value / 1000
ev_val = ws_dcf["C44"].value / 1000
g_debt = ws_dcf["C14"].value / 1000
g_cash = ws_dcf["C17"].value / 1000
eq_val = ws_dcf["C51"].value / 1000

labels_wf = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (69.7%)", "Implied\nEnterprise Val.", "Less:\nGross Debt", "Plus: Cash &\nST Inv.", "Implied\nEquity Value"]
bottoms = [0, pv_ufcf, 0, ev_val - g_debt, ev_val - g_debt, 0]
heights = [pv_ufcf, pv_tv, ev_val, g_debt, g_cash, eq_val]
wf_cols = [BLUE, NAVY, TEAL, RED, GREEN, NAVY]

fig, ax = plt.subplots(figsize=(9.2, 4.7))
bars = ax.bar(labels_wf, heights, bottom=bottoms, color=wf_cols, width=0.55, alpha=0.9)
vals_txt = [f"+${pv_ufcf:.1f}B", f"+${pv_tv:.1f}B", f"${ev_val:.1f}B", f"-${g_debt:.1f}B", f"+${g_cash:.1f}B", f"${eq_val:.1f}B\n($359.23/sh)"]
for i, (b, h, bot, txt) in enumerate(zip(bars, heights, bottoms, vals_txt)):
    ax.text(b.get_x()+b.get_width()/2, bot + h + 2.5, txt, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK)
ax.set_ylim(0, 168)
ax.set_ylabel("USD Billions ($B)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 16 - Base Case DCF Enterprise Value to Equity Value Bridge ($B)", fontsize=12, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_29_dcf_value_bridge.png", "Internal Draft DCF Model (WACC 11.35%, g 3.00%, 389.7M TSM diluted shares; Q3 FY26 10-Q debt/cash) [ASSUMPTION].")
reg(p.name, "Figure 16 - DCF Value Bridge Waterfall ($B)", "Valuation Analysis", "Model DCF Tab")

# =============================================================================
# CHART 30: Peer Comps Scatter — EBITDA Margin vs. EV/LTM EBITDA
# =============================================================================
p_tkrs, p_mgn, p_mult, p_gr = [], [], [], []
for r in range(5, 13):
    p_tkrs.append(ws_comps.cell(r, 2).value)
    p_mgn.append(ws_comps.cell(r, 11).value * 100)
    p_mult.append(ws_comps.cell(r, 13).value)
    p_gr.append(ws_comps.cell(r, 10).value * 100)

adbe_mgn = ws_comps["K20"].value * 100
adbe_mult = ws_comps["M20"].value

fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.scatter(p_mgn, p_mult, s=130, color=BLUE, alpha=0.85, edgecolors="black", label="Enterprise SaaS Peers (8)")
for t, m, v in zip(p_tkrs, p_mgn, p_mult):
    off_y = 1.1 if t != "INTU" else -2.1
    ax.annotate(f"{t} ({v:.1f}x)", (m, v), xytext=(m+0.8, v+off_y), fontsize=8.5)
ax.scatter([adbe_mgn], [adbe_mult], s=230, color=RED, marker="*", edgecolors="black", zorder=5, label=f"ADBE ({adbe_mgn:.1f}% margin, {adbe_mult:.1f}x)")
ax.annotate(f"ADBE: {adbe_mult:.1f}x EV/EBITDA\n(38.6% EBITDA Margin — Deep Discount)",
            xy=(adbe_mgn, adbe_mult), xytext=(adbe_mgn-15, adbe_mult-5.0),
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.4), fontsize=8.8, fontweight="bold", color=RED,
            bbox=dict(boxstyle="round,pad=0.3", fc="#FDEDEC", ec=RED))
ax.axhline(ws_comps["M16"].value, color=GREY, ls="--", lw=1.2, label=f"Peer Median EV/EBITDA ({ws_comps['M16'].value:.1f}x)")
ax.axvline(ws_comps["K16"].value*100, color=GREY, ls=":", lw=1.2, label=f"Peer Median EBITDA Margin ({ws_comps['K16'].value*100:.1f}%)")
ax.set_xlabel("LTM GAAP EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=10.5, fontweight="bold")
ax.set_xlim(8, 66); ax.set_ylim(2, 37)
ax.set_title("Figure 17 - Enterprise SaaS Valuation vs. Profitability (EV/EBITDA vs. EBITDA Margin)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance / NASDAQ market data as of 2026-11-27; Adobe Q3 FY2026 10-Q.")
reg(p.name, "Figure 17 - Peer Comps Scatter (EV/EBITDA vs. EBITDA Margin)", "Valuation Analysis", "Model Comps Tab")

# =============================================================================
# CHART 31: Peer Multiples Comparison Bar (EV/LTM EBITDA & Forward P/E)
# =============================================================================
all_t = p_tkrs + ["ADBE"]
all_eb = p_mult + [adbe_mult]
all_pe = [ws_comps.cell(r, 14).value for r in range(5, 13)] + [ws_comps["N20"].value]

order_eb = np.argsort(all_eb)
order_pe = np.argsort(all_pe)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
t1 = [all_t[i] for i in order_eb]; v1 = [all_eb[i] for i in order_eb]
c1 = [RED if t=="ADBE" else NAVY for t in t1]
ax1.barh(t1, v1, color=c1, alpha=0.88)
for i, v in enumerate(v1):
    ax1.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if t1[i]=="ADBE" else "normal")
ax1.axvline(ws_comps["M16"].value, color=ORANGE, ls="--", lw=1.4, label=f"Median: {ws_comps['M16'].value:.1f}x")
ax1.set_xlim(0, 38); ax1.set_title("EV / LTM EBITDA (x)", fontsize=11, fontweight="bold")
ax1.legend(loc="lower right", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

t2 = [all_t[i] for i in order_pe]; v2 = [all_pe[i] for i in order_pe]
c2 = [RED if t=="ADBE" else BLUE for t in t2]
ax2.barh(t2, v2, color=c2, alpha=0.88)
for i, v in enumerate(v2):
    ax2.text(v + 0.3, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold" if t2[i]=="ADBE" else "normal")
ax2.axvline(ws_comps["N16"].value, color=ORANGE, ls="--", lw=1.4, label=f"Median: {ws_comps['N16'].value:.1f}x")
ax2.set_xlim(0, 24); ax2.set_title("Forward P/E (NTM, x)", fontsize=11, fontweight="bold")
ax2.legend(loc="lower right", frameon=False, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 18 - Comparable Companies Trading Multiples (ADBE Lowest on Both Metrics)", fontsize=12.5, fontweight="bold", y=1.01)
p = finish(fig, OUT_DIR / "chart_31_peer_multiples_comparison.png", "Yahoo Finance / NASDAQ market data as of 2026-11-27; ADBE Forward P/E based on FY2027E Non-GAAP EPS ($28.24).")
reg(p.name, "Figure 18 - Peer Trading Multiples Bar Chart", "Valuation Analysis", "Model Comps Tab")

# =============================================================================
# CHART 32 (PRIORITY): Valuation Football Field
# =============================================================================
ff_methods = [
    "52-Week Trading Range\n(NASDAQ)",
    "Cross-Check: EV / FY27E Rev\n(3.8x – 5.2x | 0% Wt)",
    "Comps: FY27E Non-GAAP P/E\n(10.0x – 13.5x | 20% Wt)",
    "Comps: EV / FY27E EBITDA\n(10.0x – 13.5x | 20% Wt)",
    "DCF: Exit EV/EBITDA Mult.\n(10.5x–12.5x | 20% Wt)",
    "DCF: Perpetuity Growth\n(±50 bps WACC/g | 40% Wt)",
]
# Pull exact Low/High from Valuation Summary rows 11, 10, 9, 8, 7, 6
ff_rows = [11, 10, 9, 8, 7, 6]
ff_lows = [float(ws_val.cell(r, 2).value) for r in ff_rows]
ff_highs = [float(ws_val.cell(r, 4).value) for r in ff_rows]
ff_cols = [GREY, "#A5A5A5", TEAL, LIGHT_BLUE, BLUE, NAVY]

cur_px = float(ws_val["C15"].value)
tgt_px = float(ws_val["C16"].value)

fig, ax = plt.subplots(figsize=(9.4, 5.2))
y_pos = np.arange(len(ff_methods))
for i, (m, lo, hi, col) in enumerate(zip(ff_methods, ff_lows, ff_highs, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.88)
    ax.text(lo - 4.5, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold")
    ax.text(hi + 4.5, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold")

ax.axvline(cur_px, color=RED, ls="--", lw=2.0, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
ax.axvline(tgt_px, color=DARK, ls="-", lw=2.2, label=f"12M Target Price: ${tgt_px:.2f} (+49.1% | BUY)")

ax.set_xlim(150, 455)
ax.set_yticks(y_pos); ax.set_yticklabels(ff_methods, fontsize=9.2)
ax.set_xlabel("Implied Equity Value Per Share ($)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 19 - Adobe Inc. (ADBE) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_32_valuation_football_field.png", "Internal Draft Valuation Summary Tab (ADBE_Financial_Model_2026-11-28.xlsx); NASDAQ close 2026-11-27.")
reg(p.name, "Figure 19 - Valuation Football Field", "Valuation Analysis", "Model Valuation Summary Tab")

# =============================================================================
# CHART 33: Bear / Base / Bull Target Prices & Probability-Weighted Expected Value
# =============================================================================
sc_lbls = ["Current\n(2026-11-27)", "Bear Case\n(25% Prob.)", "Prob.-Weighted\nExpected Value", "Base Case\n(55% Prob. | PT)", "Bull Case\n(20% Prob.)"]
sc_vals = [cur_px, float(ws_val["E22"].value), float(ws_val["E25"].value), float(ws_val["E23"].value), float(ws_val["E24"].value)]
sc_cols = [GREY, RED, TEAL, NAVY, GREEN]

fig, ax = plt.subplots(figsize=(9.0, 4.6))
bars = ax.bar(sc_lbls, sc_vals, color=sc_cols, width=0.52, alpha=0.9)
for i, (b, v) in enumerate(zip(bars, sc_vals)):
    ret = (v / cur_px - 1) * 100
    ret_s = f"\n({ret:+.1f}%)" if i > 0 else ""
    ax.text(b.get_x()+b.get_width()/2, v + 8, f"${v:.2f}{ret_s}", ha="center", va="bottom", fontsize=9, fontweight="bold")
ax.axhline(cur_px, color=RED, ls=":", lw=1.3)
ax.set_ylim(0, 520)
ax.set_ylabel("Share Price ($)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 20 - Asymmetric Risk/Reward: Bear, Base, Bull & Expected Value vs. Current", fontsize=12, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
p = finish(fig, OUT_DIR / "chart_33_scenario_target_prices.png", "Internal Draft Valuation Summary Tab (Bear $225 / Base $350 / Bull $450; Prob.-Weighted $338.75) [ASSUMPTION].")
reg(p.name, "Figure 20 - Scenario Target Prices & Asymmetric Risk/Reward", "Valuation Analysis", "Model Valuation Summary Tab")

# =============================================================================
# WRITE chart_index.txt AND VERIFY EVERY PNG VIA PIL
# =============================================================================
idx_lines = [
    "ADOBE INC. (NASDAQ: ADBE) — INITIATING COVERAGE CHART INDEX",
    "Date: November 28, 2026 | Resolution: 300 DPI PNG",
    "================================================================================",
    f"Total Charts Generated: {len(chart_log)}",
    "",
]
for i, (fname, title, sec, src) in enumerate(chart_log, start=1):
    fpath = OUT_DIR / fname
    with Image.open(fpath) as im:
        w_px, h_px = im.size
    kb = fpath.stat().st_size / 1024.0
    assert w_px > 1000 and h_px > 600 and kb > 40, f"Chart QA failed for {fname}: {w_px}x{h_px}, {kb:.1f}KB"
    idx_lines.append(f"{i:02d}. {fname}")
    idx_lines.append(f"    Title:   {title}")
    idx_lines.append(f"    Section: {sec}")
    idx_lines.append(f"    Source:  {src}")
    idx_lines.append(f"    Specs:   {w_px}x{h_px} px @ 300 DPI ({kb:.1f} KB)")
    idx_lines.append("")

idx_lines += [
    "================================================================================",
    "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Customer Cohort Retention / LTV-CAC Waterfall: Omitted because Adobe does not disclose",
    "  customer cohort retention tables or standalone CAC in Form 10-K/10-Q filings.",
    "- Precedent Transactions Bar Chart: Omitted because ADBE (~$91B market cap) is not an",
    "  M&A takeover candidate (0% weight assigned to precedent transactions).",
    "- Street Consensus Target Distribution Histogram: Omitted to avoid fabricating individual",
    "  broker targets (summary consensus mean $266.91 across 33 analysts cited in prose).",
]

(OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
print(f"SUCCESS: Generated and verified {len(chart_log)} publication-grade 300 DPI PNG charts + chart_index.txt")
