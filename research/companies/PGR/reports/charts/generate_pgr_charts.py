#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for The Progressive Corporation (NYSE: PGR)
Reads cached values directly from recalculated PGR_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified market/SEC filing datasets.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl
from PIL import Image

MODEL_PATH = Path("research/companies/PGR/models/PGR_Financial_Model_2026-11-28.xlsx")
DATA_DIR = Path("research/companies/PGR/data")
OUT_DIR = Path("research/companies/PGR/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2B8A89"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

# Annual columns only (exclude Col G LTM/Q3 stub for clean annual time-series charts!)
ANN_COLS = ["C", "D", "E", "F", "H", "I", "J", "K", "L"]
ANN_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
PROJ_COLS_M = ["H", "I", "J", "K", "L"]
PROJ_LABELS = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

def read_row(ws, row, cols=ANN_COLS):
    return [float(ws[f"{c}{row}"].value) for c in cols]

def finish_fig(fig, filename, source_text):
    fig.text(0.06, 0.012, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 0.98))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_manifest = []

def reg(fig_num, filename, title, section, source):
    chart_manifest.append((fig_num, filename, title, section, source))

# =========================================================================
# CHART 01: 24-Month Stock Price Performance vs. S&P 500
# =========================================================================
pgr_df = pd.read_csv(DATA_DIR / "pgr_price_history.csv", parse_dates=["Date"])
gspc_df = pd.read_csv(DATA_DIR / "gspc_price_history.csv", parse_dates=["Date"])
pgr_df["Date"] = pd.to_datetime(pgr_df["Date"], utc=True).dt.tz_localize(None)
gspc_df["Date"] = pd.to_datetime(gspc_df["Date"], utc=True).dt.tz_localize(None)
cutoff = pgr_df["Date"].max() - pd.Timedelta(days=730)
m = pd.merge(pgr_df[pgr_df["Date"] >= cutoff][["Date", "Close", "Volume"]],
             gspc_df[gspc_df["Date"] >= cutoff][["Date", "Close"]], on="Date", suffixes=("_PGR", "_SPX"))
m["SPX_Rebased"] = m["Close_SPX"] / m["Close_SPX"].iloc[0] * m["Close_PGR"].iloc[0]

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.2), gridspec_kw={"height_ratios": [3.5, 1]}, sharex=True)
ax1.plot(m["Date"], m["Close_PGR"], color=NAVY, linewidth=2.1, label=f"Progressive (PGR): ${m['Close_PGR'].iloc[-1]:.2f}")
ax1.plot(m["Date"], m["SPX_Rebased"], color=LTGREY, linewidth=1.6, linestyle="--", label="S&P 500 (Rebased to PGR Start)")
ax1.axhline(240.0, color=GREEN, linestyle=":", linewidth=1.5, label="12M Target Price: $240.00 (HOLD)")
ax1.axhline(241.02, color=ORANGE, linestyle="-.", linewidth=1.0, alpha=0.75, label="52W High: $241.02")
ax1.axhline(189.20, color=RED, linestyle="-.", linewidth=1.0, alpha=0.75, label="52W Low: $189.20")
ax1.set_ylabel("Share Price ($)", fontsize=10, fontweight="bold")
ax1.set_title("Figure 1 - Progressive (NYSE: PGR) 24-Month Stock Price Performance vs. S&P 500", fontsize=12, fontweight="bold", pad=10)
ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.3, ncol=2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(m["Date"], m["Volume"] / 1e6, color=LTBLUE, alpha=0.65, width=1.8)
ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
finish_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through November 27, 2026; internal draft target price ($240.00).")
reg(1, "chart_01_stock_price_performance.png", "PGR 24-Month Stock Price Performance vs. S&P 500", "Page 1 / Summary", "Yahoo Finance (Nov 27, 2026)")

# =========================================================================
# CHART 02: NPW & NPE Growth Trajectory (FY22A-FY30E)
# =========================================================================
npw = np.array(read_row(ws_rev, 12)) / 1000.0
npe = np.array(read_row(ws_rev, 22)) / 1000.0
npw_g = [10.1] + [(npw[i]/npw[i-1]-1)*100 for i in range(1, len(npw))]

fig, ax = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ANN_LABELS))
w = 0.36
ax.bar(x - w/2, npw, w, label="Net Premiums Written ($B)", color=NAVY, alpha=0.92)
ax.bar(x + w/2, npe, w, label="Net Premiums Earned ($B)", color=LTBLUE, alpha=0.92)
ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.1)
ax.text(3.62, max(npw)*1.02, "Projected ->", fontsize=9, color=GREY, fontweight="bold")
for i in range(len(x)):
    ax.text(x[i] - w/2, npw[i] + 1.2, f"${npw[i]:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax2 = ax.twinx()
ax2.plot(x, npw_g, color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="NPW YoY Growth (%)")
ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 28)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
for i, g in enumerate(npw_g):
    ax2.text(x[i], g + 0.9, f"{g:.1f}%", ha="center", va="bottom", fontsize=7.8, color=ORANGE, fontweight="bold")

ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Premiums ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(npw)*1.18)
ax.set_title("Figure 2 - Net Premiums Written (NPW), Earned (NPE) & YoY Growth (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_fig(fig, "chart_02_npw_and_npe_growth.png", "Progressive FY2024–FY2025 Form 10-K/Ex.13, Q3 2026 10-Q, Oct 2026 8-K, and internal draft model [ASSUMPTION] for FY26E–FY30E.")
reg(2, "chart_02_npw_and_npe_growth.png", "NPW, NPE & YoY Growth (FY22A-FY30E)", "Financial Analysis", "SEC Filings & Draft Model")

# =========================================================================
# CHART 03 (CORE PRIORITY): Net Premiums Written by Segment & Channel (Stacked Area)
# =========================================================================
direct_npw = np.array(read_row(ws_rev, 7)) / 1000.0
agency_npw = np.array(read_row(ws_rev, 6)) / 1000.0
comm_npw = np.array(read_row(ws_rev, 10)) / 1000.0
prop_npw = np.array(read_row(ws_rev, 8)) / 1000.0

fig, ax = plt.subplots(figsize=(9.0, 5.1))
ax.stackplot(x, direct_npw, agency_npw, comm_npw, prop_npw,
             labels=["Personal Vehicles — Direct", "Personal Vehicles — Agency", "Commercial Lines", "Personal Property"],
             colors=[NAVY, BLUE, TEAL, ORANGE], alpha=0.88)
ax.axvline(3.5, color="#333333", linestyle="--", linewidth=1.2)
ax.text(3.62, max(npw)*0.96, "Projected ->", fontsize=9.5, color="#333333", fontweight="bold")
for i in [0, 3, 4, 8]:
    ax.text(x[i], npw[i] + 1.8, f"${npw[i]:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Net Premiums Written ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(npw)*1.16)
ax.set_title("Figure 3 - Net Premiums Written by Segment & Distribution Channel (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_03_segment_premiums_stacked_area.png", "Progressive FY2024–FY2025 Form 10-K/Ex.13, Q3 2026 10-Q, and internal draft model (Revenue Model tab) [ASSUMPTION] for FY26E–FY30E.")
reg(3, "chart_03_segment_premiums_stacked_area.png", "NPW by Segment & Channel Stacked Area (FY22A-FY30E)", "Financial Analysis", "Revenue Model Tab / 10-K")

# =========================================================================
# CHART 04 (CORE PRIORITY): GAAP Combined Ratio, Loss/LAE & Expense Ratio Trends
# =========================================================================
loss_r = np.array(read_row(ws_is, 44)) * 100
exp_r = np.array(read_row(ws_is, 45)) * 100
cr_r = np.array(read_row(ws_is, 46)) * 100

fig, ax = plt.subplots(figsize=(9.0, 5.1))
ax.bar(x, loss_r, width=0.56, label="Loss & LAE Ratio (%)", color=NAVY, alpha=0.88)
ax.bar(x, exp_r, width=0.56, bottom=loss_r, label="Underwriting Expense Ratio (Net of Fees, %)", color=LTBLUE, alpha=0.90)
ax.axhline(96.0, color=RED, linestyle="--", linewidth=1.8, label="Progressive 96.0% Combined Ratio Ceiling")
ax.axvline(3.5, color=GREY, linestyle=":", linewidth=1.2)
for i in range(len(x)):
    ax.text(x[i], cr_r[i] + 1.0, f"{cr_r[i]:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#111111")
    ax.text(x[i], loss_r[i] / 2, f"{loss_r[i]:.1f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
    ax.text(x[i], loss_r[i] + exp_r[i] / 2, f"{exp_r[i]:.1f}%", ha="center", va="center", fontsize=7.6, color="#111111")

ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Ratio (% of Net Premiums Earned)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 108)
ax.set_title("Figure 4 - GAAP Combined Ratio Decomposition vs. 96.0% Target Ceiling (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_04_combined_ratio_trends.png", "Progressive FY2024–FY2025 10-K/Ex.13 (FY25 incl. 1.5pt FL credit), 10M 2026 actual 87.9% (Oct'26 8-K), and draft model [ASSUMPTION].")
reg(4, "chart_04_combined_ratio_trends.png", "GAAP Combined Ratio Decomposition vs. 96% Ceiling (FY22A-FY30E)", "Financial Analysis", "Income Statement Tab / 10-K")

# =========================================================================
# CHART 05: Policies in Force (PIF) Growth by Product Line (Millions)
# =========================================================================
pif_dir = np.array(read_row(ws_rev, 35)) / 1000.0
pif_agn = np.array(read_row(ws_rev, 34)) / 1000.0
pif_spc = np.array(read_row(ws_rev, 36)) / 1000.0
pif_prp = np.array(read_row(ws_rev, 37)) / 1000.0
pif_com = np.array(read_row(ws_rev, 39)) / 1000.0
pif_tot = np.array(read_row(ws_rev, 40)) / 1000.0

fig, ax = plt.subplots(figsize=(9.0, 5.0))
b1 = pif_dir; b2 = b1 + pif_agn; b3 = b2 + pif_spc; b4 = b3 + pif_prp
ax.bar(x, pif_dir, width=0.58, label="Direct Auto", color=NAVY)
ax.bar(x, pif_agn, width=0.58, bottom=b1, label="Agency Auto", color=BLUE)
ax.bar(x, pif_spc, width=0.58, bottom=b2, label="Special Lines (Moto/Boat/RV)", color=TEAL)
ax.bar(x, pif_prp, width=0.58, bottom=b3, label="Personal Property", color=ORANGE)
ax.bar(x, pif_com, width=0.58, bottom=b4, label="Commercial Lines", color=GREEN)
ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(x[i], pif_tot[i] + 0.8, f"{pif_tot[i]:.1f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Policies in Force (Millions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(pif_tot)*1.16)
ax.set_title("Figure 5 - Policies in Force (PIF) Scale & Composition (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.3, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_05_pif_growth_by_line.png", "Progressive FY24–FY25 10-K/Ex.13, Oct 2026 8-K (40.53M actual PIF), and internal draft model [ASSUMPTION].")
reg(5, "chart_05_pif_growth_by_line.png", "Policies in Force (PIF) Scale & Composition", "Company 101 / Operating KPIs", "Revenue Model Tab / Oct 2026 8-K")

# =========================================================================
# CHART 06: Segment & Channel Underwriting Combined Ratios (FY23A-10M26A)
# =========================================================================
segs = ["Agency Vehicles", "Direct Vehicles", "Personal Property", "Commercial Lines", "Companywide"]
cr_23 = [95.1, 92.7, 98.9, 98.8, 94.9]
cr_24 = [86.1, 89.7, 98.3, 89.4, 88.8]
cr_25 = [85.4, 90.1, 75.1, 87.0, 87.4]
cr_26 = [85.6, 90.2, 74.7, 88.6, 87.9]

fig, ax = plt.subplots(figsize=(9.0, 4.9))
xs = np.arange(len(segs))
bw = 0.19
ax.bar(xs - 1.5*bw, cr_23, bw, label="FY2023A", color=LTGREY)
ax.bar(xs - 0.5*bw, cr_24, bw, label="FY2024A", color=LTBLUE)
ax.bar(xs + 0.5*bw, cr_25, bw, label="FY2025A", color=BLUE)
ax.bar(xs + 1.5*bw, cr_26, bw, label="10M 2026A (YTD Oct)", color=NAVY)
ax.axhline(96.0, color=RED, linestyle="--", linewidth=1.6, label="96.0% Target Ceiling")
for i in range(len(segs)):
    ax.text(xs[i] + 1.5*bw, cr_26[i] + 0.8, f"{cr_26[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax.set_xticks(xs); ax.set_xticklabels(segs, fontsize=9.5)
ax.set_ylabel("GAAP Combined Ratio (%)", fontsize=10, fontweight="bold")
ax.set_ylim(60, 105)
ax.set_title("Figure 6 - Underwriting Combined Ratio by Segment & Channel (FY23A–10M26A)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3, ncol=3)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_06_channel_profitability_comparison.png", "Progressive FY2025 Form 10-K/Ex.13 (Table 66) and October 2026 Monthly Form 8-K (filed Nov 18, 2026).")
reg(6, "chart_06_channel_profitability_comparison.png", "Underwriting Combined Ratio by Segment & Channel", "Company 101 / Products", "FY25 10-K & Oct 2026 8-K")

# =========================================================================
# CHART 07: Investment Portfolio & Net Investment Income Dual-Axis
# =========================================================================
inv_port = np.array(read_row(ws_bs, 10)) / 1000.0
net_ii = np.array(read_row(ws_is, 37)) / 1000.0

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(x, inv_port, width=0.55, color=NAVY, alpha=0.88, label="Total Invested Assets ($B, Left Axis)")
ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(x[i], inv_port[i] + 1.8, f"${inv_port[i]:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
ax2 = ax.twinx()
ax2.plot(x, net_ii, color=ORANGE, marker="s", linewidth=2.3, markersize=6, label="Net Investment Income ($B, Right Axis)")
ax2.set_ylabel("Net Investment Income ($ Billions)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 6.2)
ax2.grid(False)
for i in range(len(x)):
    ax2.text(x[i], net_ii[i] + 0.16, f"${net_ii[i]:.2f}B", ha="center", va="bottom", fontsize=8.0, color=ORANGE, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Total Investment Portfolio ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(inv_port)*1.18)
ax.set_title("Figure 7 - Investment Portfolio Scale ($100B+ AA-) & Net Investment Income (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_fig(fig, "chart_07_investment_portfolio_and_yield.png", "Progressive FY24–FY25 10-K/Ex.13, Oct 2026 8-K ($100.2B portfolio, 3.6yr duration, AA- avg quality), and draft model [ASSUMPTION].")
reg(7, "chart_07_investment_portfolio_and_yield.png", "Investment Portfolio Scale & Net Investment Income", "Financial Analysis", "Balance Sheet & IS Tabs")

# =========================================================================
# CHART 08: Dual-Engine Pre-Tax Core Operating Earnings Composition
# =========================================================================
uw_prof = np.array(read_row(ws_is, 36)) / 1000.0
tot_eng = uw_prof + net_ii

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(x, uw_prof, width=0.56, label="Pre-Tax Underwriting Profit ($B)", color=NAVY)
ax.bar(x, net_ii, width=0.56, bottom=uw_prof, label="Net Investment Income ($B)", color=TEAL)
ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(x[i], tot_eng[i] + 0.3, f"${tot_eng[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color="#111111")
    pct_ii = net_ii[i] / tot_eng[i] * 100
    ax.text(x[i], uw_prof[i] + net_ii[i]/2, f"{pct_ii:.0f}%", ha="center", va="center", fontsize=7.6, color="white", fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Pre-Tax Operating Profit ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(tot_eng)*1.18)
ax.set_title("Figure 8 - Dual-Engine Pre-Tax Profit: Underwriting vs. Investment Float Income", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_08_earnings_engine_mix.png", "Progressive Income Statement & draft model [ASSUMPTION]; labels inside teal bars show Net Investment Income % share.")
reg(8, "chart_08_earnings_engine_mix.png", "Dual-Engine Pre-Tax Profit Mix (Underwriting vs. Float)", "Financial Analysis", "Income Statement Tab")

# =========================================================================
# CHART 09: GAAP Diluted EPS vs. Core Operating Diluted EPS
# =========================================================================
gaap_eps = np.array(read_row(ws_is, 33))
core_eps = np.array(read_row(ws_is, 40))

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(x - w/2, gaap_eps, w, label="GAAP Diluted EPS ($)", color=LTBLUE, alpha=0.88)
ax.bar(x + w/2, core_eps, w, label="Core Operating Diluted EPS (Ex-Realized Gains, $)", color=NAVY, alpha=0.95)
ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(x[i] + w/2, core_eps[i] + 0.35, f"${core_eps[i]:.2f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Diluted EPS ($/share)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(gaap_eps)*1.18)
ax.set_title("Figure 9 - GAAP vs. Core Operating Diluted EPS Trajectory (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_09_core_eps_and_gaap_eps.png", "Progressive FY24–FY25 10-K/Ex.13 & draft model [ASSUMPTION]; Core EPS removes non-operating security mark volatility.")
reg(9, "chart_09_core_eps_and_gaap_eps.png", "GAAP vs. Core Operating Diluted EPS (FY22A-FY30E)", "Financial Analysis", "Income Statement Tab")

# =========================================================================
# CHART 10: Book Value per Share (BVPS) & Core Operating ROE
# =========================================================================
bvps = np.array(read_row(ws_bs, 42))
core_roe = np.array(read_row(ws_is, 49)) * 100

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(x, bvps, width=0.54, color=BLUE, alpha=0.88, label="Book Value per Common Share ($, Left Axis)")
ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(x[i], bvps[i] + 1.4, f"${bvps[i]:.2f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
ax2 = ax.twinx()
ax2.plot(x, core_roe, color=RED, marker="o", linewidth=2.2, markersize=6, label="Core Operating ROE (%, Right Axis)")
ax2.set_ylabel("Core Operating ROE (%)", fontsize=10, fontweight="bold", color=RED)
ax2.set_ylim(0, 48)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
for i in range(len(x)):
    ax2.text(x[i], core_roe[i] + 1.3, f"{core_roe[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, color=RED, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Book Value per Share ($)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(bvps)*1.18)
ax.set_title("Figure 10 - Book Value per Share Compounding & Core Operating ROE (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_fig(fig, "chart_10_roe_and_bvps_compounding.png", "Progressive Balance Sheet & IS tabs; FY25A–FY30E BVPS reflects year-end Dec annual variable dividend accruals.")
reg(10, "chart_10_roe_and_bvps_compounding.png", "BVPS Compounding & Core Operating ROE", "Financial Analysis", "Balance Sheet & IS Tabs")

# =========================================================================
# CHART 11: Capital Return Mix (Dividends Declared + Buybacks) & NPW/Surplus
# =========================================================================
divs_decl = np.array(read_row(ws_cf, 34)) / 1000.0
buybacks = -np.array(read_row(ws_cf, 30)) / 1000.0
npw_surp = np.array(read_row(ws_bs, 46))

fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(x, divs_decl, width=0.54, label="Common Dividends Declared (Regular + Variable, $B)", color=NAVY)
ax.bar(x, buybacks, width=0.54, bottom=divs_decl, label="Common Share Repurchases ($B)", color=GREEN)
ax.axvline(3.5, color=GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    tot = divs_decl[i] + buybacks[i]
    ax.text(x[i], tot + 0.18, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color="#111111")
ax2 = ax.twinx()
ax2.plot(x, npw_surp, color=ORANGE, marker="D", linewidth=2.0, markersize=5.5, label="NPW / Statutory Surplus Ratio (x, Right)")
ax2.axhline(3.0, color=RED, linestyle="--", linewidth=1.3, label="3.0x Statutory Ceiling")
ax2.set_ylabel("NPW / Statutory Surplus (x)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.set_ylim(2.0, 3.4)
ax2.grid(False)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Annual Capital Return ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 10.5)
ax.set_title("Figure 11 - Capital Return Framework & Statutory Surplus Discipline (FY22A–FY30E)", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.0, ncol=2)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_fig(fig, "chart_11_capital_return_and_surplus.png", "Progressive FY25 10-K Note 14 (FY25 declared $7.91B variable + $235M regular), Q3'26 10-Q, and draft model [ASSUMPTION].")
reg(11, "chart_11_capital_return_and_surplus.png", "Capital Return Mix & Statutory Surplus Ratio", "Financial Analysis / Capital Allocation", "Cash Flow & BS Tabs")

# =========================================================================
# CHART 12: Distributable Excess Capital FCF Build (FY26E-FY30E)
# =========================================================================
nopat = np.array(read_row(ws_dcf, 36, ["C","D","E","F","G"])) / 1000.0
req_cap = -np.array(read_row(ws_dcf, 39, ["C","D","E","F","G"])) / 1000.0
ufcf = np.array(read_row(ws_dcf, 40, ["C","D","E","F","G"])) / 1000.0

fig, ax = plt.subplots(figsize=(8.8, 4.8))
xp = np.arange(5)
ax.bar(xp - 0.25, nopat, 0.24, label="Core Unlevered NOPAT ($B)", color=NAVY)
ax.bar(xp, req_cap, 0.24, label="Required Statutory Capital Retention ($B)", color=ORANGE)
ax.bar(xp + 0.25, ufcf, 0.24, label="Distributable Excess Capital FCF ($B)", color=GREEN)
for i in range(5):
    ax.text(xp[i] - 0.25, nopat[i] + 0.2, f"${nopat[i]:.1f}B", ha="center", va="bottom", fontsize=8.0, color=NAVY, fontweight="bold")
    ax.text(xp[i] + 0.25, ufcf[i] + 0.2, f"${ufcf[i]:.1f}B", ha="center", va="bottom", fontsize=8.0, color=GREEN, fontweight="bold")
ax.set_xticks(xp); ax.set_xticklabels(PROJ_LABELS)
ax.set_ylabel("$ Billions", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(nopat)*1.20)
ax.set_title("Figure 12 - Core NOPAT, Growth Capital Retention & Distributable FCF (FY26E–FY30E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_12_distributable_fcf_bridge.png", "Progressive DCF & Cash Flow tabs [ASSUMPTION]; growth capital retention = Delta NPW / 2.90x target NPW-to-surplus ratio.")
reg(12, "chart_12_distributable_fcf_bridge.png", "Distributable Excess Capital FCF Build (FY26E-FY30E)", "Valuation / Cash Flow", "DCF Tab")

# =========================================================================
# CHART 13: U.S. Private Passenger Auto Market Share (NAIC 2025)
# =========================================================================
carriers = ["State Farm", "Progressive (PGR)", "GEICO (BRK)", "Allstate (ALL)", "USAA (Est.)", "Liberty Mutual (Est.)", "Farmers (Est.)", "All Other (~220+)"]
shares = [18.64, 18.60, 11.56, 10.15, 6.50, 4.50, 4.00, 26.05]
bar_cols = [LTGREY, NAVY, BLUE, LTBLUE, "#8FAADC", "#B4C7E7", "#D9E1F2", "#E7E6E6"]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
yc = np.arange(len(carriers))[::-1]
ax.barh(yc, shares, color=bar_cols, height=0.62, edgecolor="#595959", linewidth=0.5)
for i, s in enumerate(shares):
    ax.text(s + 0.4, yc[i], f"{s:.2f}%" if i < 4 else f"~{s:.1f}%", va="center", ha="left",
            fontsize=9.0, fontweight="bold" if i == 1 else "normal", color=NAVY if i == 1 else "#222222")
ax.set_yticks(yc); ax.set_yticklabels(carriers, fontsize=9.5)
ax.set_xlabel("Share of U.S. Private Passenger Auto Direct Premiums Written (%)", fontsize=10, fontweight="bold")
ax.set_xlim(0, 31)
ax.set_title("Figure 13 - U.S. Private Passenger Auto Insurance Market Share (NAIC 2025; PGR #1 TTM in 2026)", fontsize=11.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_13_us_auto_market_share.png", "NAIC 2025 Market Share Report (Big 4 = 58.95%); S&P Global Market Intelligence (May 2026) estimates PGR #1 TTM; ranks 5–7 [ASSUMPTION].")
reg(13, "chart_13_us_auto_market_share.png", "U.S. Private Passenger Auto Market Share (NAIC 2025)", "Competitive Landscape", "NAIC 2025 & S&P Global")

# =========================================================================
# CHART 14: Bear / Base / Bull Scenario Comparison (Combined Ratio & Op EPS)
# =========================================================================
cr_bear = [89.3, 93.6, 94.8, 95.1, 95.3]
cr_base = [88.3, 91.2, 92.0, 92.2, 92.2]
cr_bull = [87.7, 89.2, 89.7, 89.9, 90.0]
eps_bear = [17.12, 12.48, 11.23, 11.17, 11.30]
eps_base = list(np.round(core_eps[4:], 2))
eps_bull = [19.58, 19.73, 21.07, 22.90, 24.99]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
ax1.plot(xp, cr_bear, color=RED, marker="v", linewidth=2.2, label="Bear Case (Case 1)")
ax1.plot(xp, cr_base, color=NAVY, marker="o", linewidth=2.4, label="Base Case (Case 2)")
ax1.plot(xp, cr_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull Case (Case 3)")
ax1.axhline(96.0, color="#666666", linestyle="--", linewidth=1.2, label="96.0% Ceiling")
ax1.set_xticks(xp); ax1.set_xticklabels(PROJ_LABELS)
ax1.set_ylabel("GAAP Combined Ratio (%)", fontsize=10, fontweight="bold")
ax1.set_ylim(85, 98)
ax1.set_title("Combined Ratio by Scenario", fontsize=11, fontweight="bold")
ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.0)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(xp, eps_bull, color=GREEN, marker="^", linewidth=2.2, label="Bull Case ($311 Target)")
ax2.plot(xp, eps_base, color=NAVY, marker="o", linewidth=2.4, label="Base Case ($240 Target)")
ax2.plot(xp, eps_bear, color=RED, marker="v", linewidth=2.2, label="Bear Case ($161 Target)")
for i in [0, 1, 4]:
    ax2.text(xp[i], eps_bull[i]+0.5, f"${eps_bull[i]:.2f}", ha="center", fontsize=7.8, color=GREEN, fontweight="bold")
    ax2.text(xp[i], eps_base[i]+0.5, f"${eps_base[i]:.2f}", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax2.text(xp[i], eps_bear[i]-1.2, f"${eps_bear[i]:.2f}", ha="center", fontsize=7.8, color=RED, fontweight="bold")
ax2.set_xticks(xp); ax2.set_xticklabels(PROJ_LABELS)
ax2.set_ylabel("Core Operating Diluted EPS ($)", fontsize=10, fontweight="bold")
ax2.set_ylim(8, 28)
ax2.set_title("Core Operating Diluted EPS by Scenario", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Trajectories (FY26E–FY30E)", fontsize=12.5, fontweight="bold", y=0.99)
finish_fig(fig, "chart_14_scenario_eps_and_cr.png", "Progressive Financial Model (Scenarios tab — verified live Case 1/2/3 toggle outputs) [ASSUMPTION].")
reg(14, "chart_14_scenario_eps_and_cr.png", "Bear / Base / Bull Scenario Trajectories", "Scenario Analysis", "Scenarios Tab")

# =========================================================================
# CHART 28 (CORE PRIORITY): 5x5 DCF Sensitivity Heatmap (Float-Safe Format!)
# =========================================================================
wacc_vals = [float(ws_dcf[f"B{r}"].value)*100 for r in range(72, 77)]
tg_vals = [float(ws_dcf[f"{c}71"].value)*100 for c in ["C","D","E","F","G"]]
mat = np.array([[float(ws_dcf[f"{c}{r}"].value) for c in ["C","D","E","F","G"]] for r in range(72, 77)], dtype=float)

df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in tg_vals])
fig, ax = plt.subplots(figsize=(8.0, 5.2))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=239.14,
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax, annot_kws={"size": 9.5, "weight": "bold"})
# Highlight center cell
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.5))
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 28 - Excess-Capital DCF Sensitivity Matrix ($/share; Center = $231.06 Base)", fontsize=12, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Progressive Financial Model (DCF tab, live SUMPRODUCT 5x5 grid); color scale centered on $239.14 current share price.")
reg(28, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 5x5 Heatmap (WACC vs. Terminal Growth)", "Valuation Analysis", "DCF Tab")

# =========================================================================
# CHART 29: Excess-Capital DCF Enterprise-to-Equity Value Bridge Waterfall
# =========================================================================
pv_fcf = float(ws_dcf["C46"].value) / 1000.0
pv_tv = float(ws_dcf["C49"].value) / 1000.0
ev_val = float(ws_dcf["C50"].value) / 1000.0
debt_v = float(ws_dcf["C52"].value) / 1000.0
cash_v = float(ws_dcf["C54"].value) / 1000.0
eq_val = float(ws_dcf["C55"].value) / 1000.0

labels_w = ["PV of 5Y\nDist. FCF", "PV of Terminal\nValue (75.9%)", "Implied Total\nCap. Value (EV)", "Less: Corp.\nGross Debt", "Plus: Corp.\nCash", "Implied Equity\nValue ($231.06/sh)"]
vals_w = [pv_fcf, pv_tv, ev_val, debt_v, cash_v, eq_val]
bottoms = [0, pv_fcf, 0, ev_val + debt_v, ev_val + debt_v, 0]
heights = [pv_fcf, pv_tv, ev_val, abs(debt_v), cash_v, eq_val]
cols_w = [BLUE, NAVY, TEAL, RED, GREEN, "#1F4E79"]

fig, ax = plt.subplots(figsize=(9.2, 4.9))
xw = np.arange(len(labels_w))
ax.bar(xw, heights, bottom=bottoms, width=0.55, color=cols_w, alpha=0.92, edgecolor="#333333", linewidth=0.5)
for i, (h, b, v) in enumerate(zip(heights, bottoms, vals_w)):
    y_txt = b + h + 2.5
    sign = "-" if v < 0 else ("+" if i in (1, 4) else "")
    ax.text(xw[i], y_txt, f"{sign}${abs(v):.1f}B", ha="center", va="bottom", fontsize=9.0, fontweight="bold", color=RED if v < 0 else "#111111")
ax.set_xticks(xw); ax.set_xticklabels(labels_w, fontsize=8.8)
ax.set_ylabel("Value ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, ev_val * 1.18)
ax.set_title("Figure 29 - Excess-Capital DCF Enterprise-to-Equity Valuation Bridge (Base Case)", fontsize=12, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_29_dcf_value_bridge.png", "Progressive Financial Model (DCF tab): WACC 8.11%, g 2.50%, 580.0M diluted shares; policyholder float excluded from financial debt.")
reg(29, "chart_29_dcf_value_bridge.png", "DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", "DCF Tab")

# =========================================================================
# CHART 30: P&C Peer Benchmarking — Price/Book vs. ROE Scatter & Forward P/E Bar
# =========================================================================
peer_syms = ["ALL", "CB", "TRV", "HIG", "CINF", "WRB", "ACGL"]
peer_pb = [float(ws_comp[f"J{r}"].value) for r in range(6, 13)]
peer_roe = [float(ws_comp[f"K{r}"].value)*100 for r in range(6, 13)]
peer_fpe = [float(ws_comp[f"I{r}"].value) for r in range(6, 13)]
pgr_pb_cur = float(ws_comp["J21"].value)
pgr_roe_norm = 25.6 # Avg FY27E-30E Core ROE
pgr_roe_ltm = float(ws_comp["K21"].value)*100
pgr_fpe_cur = float(ws_comp["I21"].value)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.8))
ax1.scatter(peer_roe, peer_pb, s=85, color=BLUE, alpha=0.85, edgecolors=NAVY, zorder=4, label="P&C Peers (LTM ROE)")
for sym, rx, py in zip(peer_syms, peer_roe, peer_pb):
    ax1.annotate(sym, (rx, py), textcoords="offset points", xytext=(5, 4), fontsize=8.5, fontweight="bold", color="#333333")
ax1.scatter([pgr_roe_ltm], [pgr_pb_cur], s=140, color=RED, marker="*", zorder=5, label=f"PGR Current (LTM ROE {pgr_roe_ltm:.1f}%)")
ax1.scatter([pgr_roe_norm], [pgr_pb_cur], s=120, color=GREEN, marker="D", zorder=5, label=f"PGR Normalized (FY27-30E ROE {pgr_roe_norm:.1f}%)")
# Gordon growth justified P/B curve (Ke=8.35%, g=2.50%)
roe_line = np.linspace(12, 40, 50)
just_pb = (roe_line/100.0 - 0.025) / (0.0835 - 0.025)
ax1.plot(roe_line, just_pb, color=ORANGE, linestyle="--", linewidth=1.6, label="Gordon Growth Justified P/B (Ke=8.35%)")
ax1.set_xlabel("Return on Equity (ROE, %)", fontsize=9.8, fontweight="bold")
ax1.set_ylabel("Price / Book Value (x)", fontsize=9.8, fontweight="bold")
ax1.set_ylim(1.0, 5.2); ax1.set_xlim(11, 42)
ax1.set_title("P/B vs. ROE Valuation Relationship", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=7.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

all_syms = peer_syms + ["PGR\n(FY27E)"]
all_fpe = peer_fpe + [pgr_fpe_cur]
b_cols = [LTBLUE]*len(peer_syms) + [NAVY]
xpe = np.arange(len(all_syms))
ax2.bar(xpe, all_fpe, color=b_cols, width=0.58)
med_fpe = float(ws_comp["I16"].value)
ax2.axhline(med_fpe, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Peer Median: {med_fpe:.1f}x")
for i, v in enumerate(all_fpe):
    ax2.text(xpe[i], v + 0.35, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY if i==len(all_syms)-1 else "#222222")
ax2.set_xticks(xpe); ax2.set_xticklabels(all_syms, fontsize=8.8)
ax2.set_ylabel("Forward P/E Multiple (x)", fontsize=9.8, fontweight="bold")
ax2.set_ylim(0, max(all_fpe)*1.18)
ax2.set_title("Forward P/E vs. P&C Peers", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 30 - P&C Insurance Peer Valuation Benchmarking (Nov 27, 2026)", fontsize=12.5, fontweight="bold", y=0.99)
finish_fig(fig, "chart_30_peer_pb_vs_roe_scatter.png", "Yahoo Finance closing prices (Nov 27, 2026) and Progressive Comparable Companies tab.")
reg(30, "chart_30_peer_pb_vs_roe_scatter.png", "P&C Peer Benchmarking: P/B vs. ROE & Forward P/E", "Valuation Analysis / Comps", "Comparable Companies Tab")

# =========================================================================
# CHART 32 (CORE PRIORITY): Valuation Football Field
# =========================================================================
ff_methods = [
    "Bear / Base / Bull\nScenarios (Case 1–3)",
    "52-Week Trading\nRange (Reference)",
    "DCF — Exit Multiple\nCross-Check (15.0x)",
    "Justified P/B vs. ROE\n(30% Wt: 3.1x–4.6x)",
    "Forward P/E Multiple\n(30% Wt: 12.9x–17.0x)",
    "Excess-Capital DCF\n(40% Wt: ±50bps)",
]
ff_lows = [160.59, 189.20, float(ws_val["C9"].value), float(ws_val["C8"].value), float(ws_val["C7"].value), float(ws_val["C6"].value)]
ff_bases = [239.83, 239.14, float(ws_val["D9"].value), float(ws_val["D8"].value), float(ws_val["D7"].value), float(ws_val["D6"].value)]
ff_highs = [311.13, 241.02, float(ws_val["E9"].value), float(ws_val["E8"].value), float(ws_val["E7"].value), float(ws_val["E6"].value)]
ff_cols = [ORANGE, LTGREY, TEAL, GREEN, BLUE, NAVY]

fig, ax = plt.subplots(figsize=(9.5, 5.2))
yf_pos = np.arange(len(ff_methods))
for i, (lo, ba, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor="#333333", linewidth=0.5)
    ax.plot(ba, i, marker="D", color="white", markeredgecolor="#000000", markersize=6.5, zorder=5)
    ax.text(lo - 3.5, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
    ax.text(hi + 3.5, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

ax.axvline(239.14, color=RED, linestyle="--", linewidth=1.8, label="Current Price: $239.14 (Nov 27, 2026)")
ax.axvline(240.00, color="#000000", linestyle="-", linewidth=1.8, label="Blended 12M Target: $240.00 (HOLD)")
ax.set_yticks(yf_pos); ax.set_yticklabels(ff_methods, fontsize=9.2)
ax.set_xlabel("Implied Share Price ($/share)", fontsize=10.5, fontweight="bold")
ax.set_xlim(135, 340)
ax.set_title("Figure 32 - Progressive (PGR) Valuation Football Field (12M Target: $240.00 | HOLD)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--")
finish_fig(fig, "chart_32_valuation_football_field.png", "Progressive Financial Model (Valuation Summary tab); white diamonds denote Base midpoint for each methodology.")
reg(32, "chart_32_valuation_football_field.png", "Valuation Football Field ($240.00 Target vs. $239.14 Current)", "Valuation Analysis", "Valuation Summary Tab")

# =========================================================================
# CHART 33: Historical & Projected Valuation Multiples (P/E & P/B)
# =========================================================================
# Historical year-end P/E & P/B from FY25 Ex.13 Table 90 (FY21-FY25) + Current (Nov 27, 2026) + Implied at Target ($240)
hist_yrs = ["FY21A", "FY22A*", "FY23A", "FY24A", "FY25A", "Current\n(FY27E)", "At $240\nTarget"]
pb_series = [3.4, 4.9, 4.7, 5.5, 4.4, float(ws_val["C34"].value), float(ws_val["D34"].value)]
pe_series = [18.1, 32.2, 24.2, 16.6, 11.8, float(ws_val["C31"].value), float(ws_val["D31"].value)]
# Note: FY22A GAAP P/E was 109.9x due to -$1.9B equity mark; FY22A Core Operating P/E = $129.71 / $4.03 = 32.2x! Disclosed cleanly.

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.5))
xh = np.arange(len(hist_yrs))
cols_h = [LTBLUE]*5 + [ORANGE, NAVY]
ax1.bar(xh, pe_series, color=cols_h, width=0.58)
ax1.axhline(med_fpe, color=RED, linestyle="--", linewidth=1.4, label=f"P&C Peer Median: {med_fpe:.1f}x")
for i, v in enumerate(pe_series):
    ax1.text(xh[i], v + 0.6, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
ax1.set_xticks(xh); ax1.set_xticklabels(hist_yrs, fontsize=8.3)
ax1.set_ylabel("Price / Earnings (x)", fontsize=9.8, fontweight="bold")
ax1.set_ylim(0, 38)
ax1.set_title("Historical & Forward P/E Multiple (*FY22 Core)", fontsize=10.5, fontweight="bold")
ax1.legend(loc="upper right", frameon=False, fontsize=8.2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(xh, pb_series, color=cols_h, width=0.58)
med_pb = float(ws_comp["J16"].value)
ax2.axhline(med_pb, color=RED, linestyle="--", linewidth=1.4, label=f"P&C Peer Median: {med_pb:.2f}x")
for i, v in enumerate(pb_series):
    ax2.text(xh[i], v + 0.12, f"{v:.2f}x", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
ax2.set_xticks(xh); ax2.set_xticklabels(hist_yrs, fontsize=8.3)
ax2.set_ylabel("Price / Book Value (x)", fontsize=9.8, fontweight="bold")
ax2.set_ylim(0, 6.4)
ax2.set_title("Historical & Forward Price / Book Multiple", fontsize=10.5, fontweight="bold")
ax2.legend(loc="upper right", frameon=False, fontsize=8.2)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 33 - Progressive Historical & Implied Valuation Multiples (FY21A–FY27E)", fontsize=12, fontweight="bold", y=0.99)
finish_fig(fig, "chart_33_historical_valuation_multiples.png", "Progressive FY2025 Ex.13 Table 90 (FY21–FY25 year-end multiples; *FY22A shown on Core Op. EPS $4.03) & Valuation Summary tab.")
reg(33, "chart_33_historical_valuation_multiples.png", "Historical & Forward P/E and P/B Multiples", "Valuation Analysis", "FY25 Ex.13 & Valuation Summary")

# Write chart_index.txt & verify all PNGs
index_lines = [
    "PROGRESSIVE CORPORATION (NYSE: PGR) — INITIATING COVERAGE CHART INDEX",
    "Generated: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 95,
    f"Total Charts Generated: {len(chart_manifest)}",
    "",
]
for fig_num, fn, title, sec, src in chart_manifest:
    p = OUT_DIR / fn
    im = Image.open(p)
    sz_kb = p.stat().st_size / 1024.0
    index_lines.append(f"Figure {fig_num:02d} | {fn:44s} | {im.size[0]}x{im.size[1]}px ({sz_kb:5.1f} KB) | Section: {sec} | {title} | Source: {src}")

index_lines += [
    "",
    "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
    "- Revenue by Geography (Stacked Bar): Omitted because Progressive operates 100% domestically within the United States (all 50 states & D.C.; FY2025 Form 10-K Item 1) and does not report international geographic segments.",
    "- Private Funding Rounds / Customer Cohort NDR: Not applicable / not disclosed for a mature public P&C insurer.",
    "- Precedent M&A Multiples Chart: Omitted (0% valuation weight; large-cap P&C M&A is not an active catalyst for $138B PGR).",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
print("\n".join(index_lines))
