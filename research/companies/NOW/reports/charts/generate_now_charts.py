#!/usr/bin/env python3
"""
ServiceNow, Inc. (NYSE: NOW) — Task 4 Publication-Grade Chart Generator (22 Charts, 300 DPI)
Reads verified cached values directly from NOW_Financial_Model_2026-11-28.xlsx (data_only=True)
plus verified 24-month historical market data via yfinance (NOW, ^GSPC, IGV).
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
import yfinance as yf
from PIL import Image

OUT_DIR = Path("research/companies/NOW/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)
MODEL_PATH = Path("research/companies/NOW/models/NOW_Financial_Model_2026-11-28.xlsx")

# Institutional Palette & Typography
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#C55A11"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"
GOLD = "#BF9000"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]


def row_vals(ws, r, cols):
    return [float(ws.cell(r, c).value or 0.0) for c in cols]


def finish(fig, fname, src_text):
    fig.text(0.06, 0.012, f"Source: {src_text}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.04, 1, 0.98))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


# Annual columns excluding LTM Q3 26A (Cols 2,3,4,5, 7,8,9,10,11,12 = FY22A..FY25A, FY26E..FY31E)
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]
ANN_LBLS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
HIST_IDX = 3.5  # vertical divider between FY25A (idx 3) and FY26E (idx 4)

chart_log = []


def record(fig_num, fname, section, source):
    chart_log.append((fig_num, fname, section, source))


# =============================================================================
# CHART 01: Stock Price Performance (24M Split-Adjusted NOW vs S&P 500 & IGV)
# =============================================================================
now_h = yf.Ticker("NOW").history(period="2y")["Close"]
spx_h = yf.Ticker("^GSPC").history(period="2y")["Close"]
igv_h = yf.Ticker("IGV").history(period="2y")["Close"]
df_px = pd.DataFrame({"NOW": now_h, "SPX": spx_h, "IGV": igv_h}).dropna()
df_norm = df_px / df_px.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.8, 5.4), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
ax1.plot(df_px.index, df_px["NOW"], color=NAVY, lw=2.0, label="ServiceNow (NOW) — Split-Adjusted Price ($)")
ax1.axhline(106.00, color=GREEN, ls="--", lw=1.2, label="12M Target Price: $106.00 (+14.2%)")
ax1.axhline(92.80, color=RED, ls=":", lw=1.1, label="Current Close (Nov 27, 2026): $92.80")
# Key event callouts
for dt_str, lbl, y_off in [
    ("2025-12-18", "5:1 Split &\nMoveworks Close", 18),
    ("2026-04-20", "Armis $7.6B\nClose", 16),
    ("2026-10-29", "Q3 26 cRPO\nGuide Sell-Off", 22),
]:
    dt = pd.Timestamp(dt_str).tz_localize(df_px.index.tz)
    idx_near = df_px.index.get_indexer([dt], method="nearest")[0]
    xd, yd = df_px.index[idx_near], df_px["NOW"].iloc[idx_near]
    ax1.annotate(lbl, xy=(xd, yd), xytext=(xd, yd + y_off),
                 fontsize=7.5, fontweight="bold", color="#333333", ha="center",
                 arrowprops=dict(arrowstyle="->", color="#666666", lw=0.8))
ax1.set_ylabel("Share Price ($, Split-Adj.)", fontsize=9.5, fontweight="bold")
ax1.set_title("Figure 1 - ServiceNow (NOW) 24-Month Stock Price & Relative Performance", fontsize=12, fontweight="bold", pad=10)
ax1.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.85, fontsize=8)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

ax2.plot(df_norm.index, df_norm["NOW"], color=NAVY, lw=1.8, label="NOW (Indexed = 100)")
ax2.plot(df_norm.index, df_norm["SPX"], color=GREY, lw=1.4, ls="--", label="S&P 500")
ax2.plot(df_norm.index, df_norm["IGV"], color=LTBLUE, lw=1.4, ls="-.", label="IGV Software ETF")
ax2.set_ylabel("Indexed (Base=100)", fontsize=9, fontweight="bold")
ax2.legend(loc="upper right", ncol=3, frameon=False, fontsize=8)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)
finish(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (Nov 2024 – Nov 27, 2026), split-adjusted for Dec 17, 2025 5-for-1 split.")
record(1, "chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

# =============================================================================
# CHART 02: Total Revenue & YoY Growth Trajectory (FY22A-FY31E)
# =============================================================================
rev_tot = row_vals(ws_is, 7, ANN_COLS)
rev_gr = [None] + [v * 100 for v in row_vals(ws_is, 8, ANN_COLS[1:])]

fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
x = np.arange(len(ANN_LBLS))
colors_bar = [NAVY]*4 + [BLUE]*6
bars = ax1.bar(x, [r/1000 for r in rev_tot], width=0.58, color=colors_bar, alpha=0.9, label="Total Revenue ($B)")
for i, b in enumerate(bars):
    ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.45, f"${rev_tot[i]/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
ax1.axvline(HIST_IDX, color="#595959", ls="--", lw=1.1)
ax1.text(HIST_IDX+0.12, max(rev_tot)/1000*1.02, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#595959")
ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev_tot)/1000 * 1.18)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LBLS, fontsize=9)
ax1.spines["top"].set_visible(False)

ax2 = ax1.twinx()
ax2.plot(x[1:], rev_gr[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Growth (%)")
for i in range(1, len(x)):
    ax2.text(x[i], rev_gr[i]+1.2, f"{rev_gr[i]:.1f}%", ha="center", fontsize=8, color=ORANGE, fontweight="bold")
ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 32)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 2 - ServiceNow Total Revenue & YoY Growth Trajectory (FY22A–FY31E)", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
finish(fig, "chart_02_revenue_and_growth.png", "ServiceNow FY2024/FY2025 10-Ks, Q3 2026 10-Q, internal draft Base Case model [ASSUMPTION].")
record(2, "chart_02_revenue_and_growth.png", "Financial Analysis", "SEC 10-K/10-Q & Draft Model")

# =============================================================================
# CHART 03 (CORE PRIORITY): Revenue by Stream (Stacked Area)
# =============================================================================
sub_rev = [v/1000 for v in row_vals(ws_rev, 6, ANN_COLS)]
ps_rev = [v/1000 for v in row_vals(ws_rev, 9, ANN_COLS)]

fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.stackplot(x, sub_rev, ps_rev, labels=["Subscription Revenues (~97% Mix)", "Professional Services & Other (~3% Mix)"],
             colors=[NAVY, ORANGE], alpha=0.88)
ax.axvline(HIST_IDX, color="#595959", ls="--", lw=1.1)
ax.text(HIST_IDX+0.15, max(rev_tot)/1000*0.95, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#595959")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LBLS, fontsize=9)
ax.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 3 - Revenue by Product / Stream: Subscription vs. Professional Services (FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_03_revenue_by_product_stacked_area.png", "ServiceNow FY2024/FY2025 10-Ks, Q3 2026 10-Q (ASC 606 revenue streams), internal draft model [ASSUMPTION].")
record(3, "chart_03_revenue_by_product_stacked_area.png", "Financial Analysis", "SEC 10-K/10-Q & Revenue Model")

# =============================================================================
# CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
# =============================================================================
na_rev = np.array(row_vals(ws_rev, 15, ANN_COLS)) / 1000
em_rev = np.array(row_vals(ws_rev, 16, ANN_COLS)) / 1000
ap_rev = np.array(row_vals(ws_rev, 17, ANN_COLS)) / 1000

fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.bar(x, na_rev, width=0.60, label="North America (~63% -> 60%)", color=NAVY)
ax.bar(x, em_rev, width=0.60, bottom=na_rev, label="EMEA (~25% -> 26%)", color=BLUE)
ax.bar(x, ap_rev, width=0.60, bottom=na_rev+em_rev, label="Asia Pacific & Other (~12% -> 14%)", color=LTBLUE)
for i in range(len(x)):
    tot = na_rev[i] + em_rev[i] + ap_rev[i]
    ax.text(x[i], tot + 0.45, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
ax.axvline(HIST_IDX, color="#595959", ls="--", lw=1.1)
ax.text(HIST_IDX+0.15, (na_rev+em_rev+ap_rev).max()*1.04, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#595959")
ax.set_xticks(x)
ax.set_xticklabels(ANN_LBLS, fontsize=9)
ax.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, (na_rev+em_rev+ap_rev).max()*1.16)
ax.set_title("Figure 4 - Revenue by Geography (FY22A–FY31E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_04_revenue_by_geography_stacked_bar.png", "ServiceNow FY2024/FY2025 10-Ks, Q3 2026 10-Q Note 19, internal draft model [ASSUMPTION].")
record(4, "chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis", "SEC 10-K/10-Q & Revenue Model")

# =============================================================================
# CHART 05: Total RPO & Current RPO (cRPO) Backlog Scaling
# =============================================================================
rpo_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
rpo_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
rpo_tot = np.array(row_vals(ws_rev, 25, rpo_cols)) / 1000
crpo_v = np.array(row_vals(ws_rev, 26, rpo_cols)) / 1000
xr = np.arange(len(rpo_lbls))

fig, ax = plt.subplots(figsize=(8.8, 4.7))
ax.bar(xr - 0.18, rpo_tot, width=0.35, color=NAVY, label="Total RPO ($B)")
ax.bar(xr + 0.18, crpo_v, width=0.35, color=LTBLUE, label="Current RPO / cRPO ($B)")
for i in [3, 4, 5, 10]:
    ax.text(xr[i]-0.18, rpo_tot[i]+0.8, f"${rpo_tot[i]:.1f}B", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.text(xr[i]+0.18, crpo_v[i]+0.8, f"${crpo_v[i]:.1f}B", ha="center", fontsize=7.5, fontweight="bold", color=BLUE)
ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
ax.set_xticks(xr)
ax.set_xticklabels(rpo_lbls, fontsize=8.5)
ax.set_ylabel("Contracted Backlog ($ Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 5 - Remaining Performance Obligations (Total RPO & cRPO, FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_05_rpo_and_crpo_growth.png", "ServiceNow FY2025 10-K, Q3 2026 10-Q ($29.7B RPO / $13.65B cRPO), draft projections [ASSUMPTION].")
record(5, "chart_05_rpo_and_crpo_growth.png", "Company 101 / KPIs", "SEC 10-K/10-Q & Revenue Model")

# =============================================================================
# CHART 06: Large Enterprise Accounts (>$5M ACV) & 98% Renewal Rate
# =============================================================================
acv_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 2026A"]
acv_cnt = [346, 420, 502, 603, 680]
ren_rt = [98, 98, 98, 98, 98]
xa = np.arange(len(acv_lbls))

fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
bars = ax1.bar(xa, acv_cnt, width=0.52, color=NAVY, alpha=0.9, label="Customers with ACV > $5M")
for i, b in enumerate(bars):
    ax1.text(b.get_x()+b.get_width()/2, b.get_height()+14, f"{acv_cnt[i]}", ha="center", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylabel("Customer Count (ACV > $5M)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 820)
ax1.set_xticks(xa)
ax1.set_xticklabels(acv_lbls, fontsize=9.5)
ax1.spines["top"].set_visible(False)

ax2 = ax1.twinx()
ax2.plot(xa, ren_rt, color=GREEN, marker="s", lw=2.4, markersize=7, label="Gross ACV Renewal Rate (%)")
for i in range(len(xa)):
    ax2.text(xa[i], ren_rt[i]+0.5, "98%", ha="center", fontsize=9, fontweight="bold", color=GREEN)
ax2.set_ylabel("Gross ACV Renewal Rate (%)", fontsize=10, fontweight="bold", color=GREEN)
ax2.set_ylim(90, 102)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 6 - Enterprise Land-and-Expand: >$5M ACV Customers & 98% Renewal Streak", fontsize=11.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
finish(fig, "chart_06_large_acv_customers_and_renewal.png", "ServiceNow FY2023/FY2025 Form 10-Ks, Q3 2026 Form 10-Q (680 customers >$5M ACV; 98% renewal).")
record(6, "chart_06_large_acv_customers_and_renewal.png", "Company 101 / Customers", "SEC 10-K/10-Q")

# =============================================================================
# CHART 07: 2025-2026 Strategic M&A Capital Deployment ($12.4B+)
# =============================================================================
deals = ["Armis Security\n(Apr 2026)", "Moveworks\n(Dec 2025)", "Veza Tech.\n(Mar 2026)", "5 Tuck-Ins\n(9M 2026)", "Logik.io CPQ\n(May 2025)"]
cash_c = np.array([7637, 940, 1237, 612, 72]) / 1000
stk_c = np.array([0, 1467, 0, 0, 434]) / 1000
xd = np.arange(len(deals))

fig, ax = plt.subplots(figsize=(8.4, 4.5))
ax.barh(xd, cash_c, height=0.55, color=NAVY, label="Cash / Loan Consideration ($B)")
ax.barh(xd, stk_c, left=cash_c, height=0.55, color=LTBLUE, label="Common Stock Consideration ($B)")
for i in range(len(deals)):
    tot = cash_c[i] + stk_c[i]
    ax.text(tot + 0.12, xd[i], f"${tot:.2f}B", va="center", fontsize=9.5, fontweight="bold", color="#222222")
ax.invert_yaxis()
ax.set_yticks(xd)
ax.set_yticklabels(deals, fontsize=9.5)
ax.set_xlabel("Total Purchase Consideration ($ Billions)", fontsize=10, fontweight="bold")
ax.set_xlim(0, 9.2)
ax.set_title("Figure 7 - ServiceNow 2025–2026 Transformational M&A Wave ($12.4B Disclosed Deals)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_07_ma_capital_deployment.png", "ServiceNow FY2025 Form 10-K Note 5 & Q3 2026 Form 10-Q Note 5 (excludes immaterial data.world deal).")
record(7, "chart_07_ma_capital_deployment.png", "Company History / M&A", "SEC 10-K & Q3 2026 10-Q Note 5")

# =============================================================================
# CHART 08: GAAP Total & Subscription Gross Margin Dynamics
# =============================================================================
gm_tot = [v*100 for v in row_vals(ws_is, 13, ANN_COLS)]
gm_sub = [v*100 for v in row_vals(ws_is, 14, ANN_COLS)]

fig, ax = plt.subplots(figsize=(8.6, 4.6))
ax.plot(x, gm_sub, color=NAVY, marker="o", lw=2.3, label="GAAP Subscription Gross Margin (%)")
ax.plot(x, gm_tot, color=BLUE, marker="s", lw=2.1, ls="--", label="GAAP Total Gross Margin (%)")
for i in [0, 2, 4, 9]:
    ax.text(x[i], gm_sub[i]+0.8, f"{gm_sub[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(x[i], gm_tot[i]-1.6, f"{gm_tot[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
ax.axvline(HIST_IDX, color="#595959", ls="--", lw=1.1)
ax.annotate("Armis/Veza Intangible Amort.\n& 3rd-Party Cloud Trough", xy=(4, gm_tot[4]), xytext=(4.4, 67.5),
            fontsize=8, color=RED, fontweight="bold", arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
ax.set_xticks(x)
ax.set_xticklabels(ANN_LBLS, fontsize=9)
ax.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold")
ax.set_ylim(64, 86)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 8 - GAAP Subscription & Total Gross Margin Trajectory (FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_08_gross_margin_dynamics.png", "ServiceNow SEC 10-Ks / Q3 2026 10-Q, internal draft Base Case model [ASSUMPTION].")
record(8, "chart_08_gross_margin_dynamics.png", "Financial Analysis", "Income Statement Tab")

# =============================================================================
# CHART 09: GAAP vs Non-GAAP Operating Margin & SBC Burden
# =============================================================================
gaap_opm = [v*100 for v in row_vals(ws_is, 21, ANN_COLS)]
ng_opm = [v*100 for v in row_vals(ws_is, 47, ANN_COLS)]
sbc_pct = [v*100 for v in row_vals(ws_is, 44, ANN_COLS)]

fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.plot(x, ng_opm, color=GREEN, marker="^", lw=2.3, label="Non-GAAP Operating Margin (Management Basis)")
ax.plot(x, gaap_opm, color=NAVY, marker="o", lw=2.3, label="GAAP Operating Margin (EBIT — SBC & Amort. Expensed)")
ax.bar(x, sbc_pct, width=0.45, color=ORANGE, alpha=0.35, label="Stock-Based Compensation (% of Revenue)")
for i in [0, 3, 4, 9]:
    ax.text(x[i], ng_opm[i]+1.1, f"{ng_opm[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax.text(x[i], gaap_opm[i]+1.1, f"{gaap_opm[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.axvline(HIST_IDX, color="#595959", ls="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LBLS, fontsize=9)
ax.set_ylabel("% of Total Revenue", fontsize=10, fontweight="bold")
ax.set_ylim(0, 42)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 9 - GAAP vs. Non-GAAP Operating Margin & SBC Burden (FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_09_gaap_vs_nongaap_operating_margin.png", "ServiceNow SEC 10-Ks / Q3 2026 10-Q Non-GAAP Reconciliations, internal draft model [ASSUMPTION].")
record(9, "chart_09_gaap_vs_nongaap_operating_margin.png", "Financial Analysis", "Income Statement Tab")

# =============================================================================
# CHART 10: Operating Expense Mix & Leverage (% of Revenue)
# =============================================================================
sm_pct = [a/b*100 for a, b in zip(row_vals(ws_is, 16, ANN_COLS), rev_tot)]
rd_pct = [a/b*100 for a, b in zip(row_vals(ws_is, 17, ANN_COLS), rev_tot)]
ga_pct = [a/b*100 for a, b in zip(row_vals(ws_is, 18, ANN_COLS), rev_tot)]

fig, ax = plt.subplots(figsize=(8.8, 4.7))
ax.plot(x, sm_pct, color=NAVY, marker="o", lw=2.2, label="Sales & Marketing (% Rev)")
ax.plot(x, rd_pct, color=BLUE, marker="s", lw=2.2, label="Research & Development (% Rev)")
ax.plot(x, ga_pct, color=GREY, marker="^", lw=2.0, label="General & Administrative (% Rev)")
for i in [0, 4, 9]:
    ax.text(x[i], sm_pct[i]+0.9, f"{sm_pct[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(x[i], rd_pct[i]+0.9, f"{rd_pct[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax.text(x[i], ga_pct[i]+0.9, f"{ga_pct[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=GREY)
ax.axvline(HIST_IDX, color="#595959", ls="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LBLS, fontsize=9)
ax.set_ylabel("Operating Expense (% of Total Revenue)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 45)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 10 - GAAP Operating Expense Leverage by Function (FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_10_opex_operating_leverage.png", "ServiceNow SEC 10-Ks / Q3 2026 10-Q, internal draft Base Case model [ASSUMPTION].")
record(10, "chart_10_opex_operating_leverage.png", "Financial Analysis", "Income Statement Tab")

# =============================================================================
# CHART 11: GAAP EBITDA & Margin Trajectory (SBC Strictly Expensed)
# =============================================================================
ebitda_v = [v/1000 for v in row_vals(ws_is, 41, ANN_COLS)]
ebitda_m = [v*100 for v in row_vals(ws_is, 42, ANN_COLS)]

fig, ax1 = plt.subplots(figsize=(8.8, 4.7))
bars = ax1.bar(x, ebitda_v, width=0.56, color=[NAVY]*4 + [BLUE]*6, alpha=0.9, label="GAAP EBITDA ($B, SBC Expensed)")
for i, b in enumerate(bars):
    ax1.text(b.get_x()+b.get_width()/2, b.get_height()+0.18, f"${ebitda_v[i]:.1f}B", ha="center", fontsize=8, fontweight="bold")
ax1.axvline(HIST_IDX, color="#595959", ls="--", lw=1.1)
ax1.set_ylabel("GAAP EBITDA ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(ebitda_v)*1.22)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LBLS, fontsize=9)
ax1.spines["top"].set_visible(False)

ax2 = ax1.twinx()
ax2.plot(x, ebitda_m, color=GREEN, marker="o", lw=2.2, label="GAAP EBITDA Margin (%)")
for i in [0, 3, 4, 9]:
    ax2.text(x[i], ebitda_m[i]+1.2, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
ax2.set_ylabel("GAAP EBITDA Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
ax2.set_ylim(0, 35)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 11 - GAAP EBITDA & Margin Trajectory (SBC Expensed, FY22A–FY31E)", fontsize=11.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
finish(fig, "chart_11_ebitda_margin_trajectory.png", "ServiceNow SEC 10-Ks / Q3 2026 10-Q, internal draft Base Case model [ASSUMPTION].")
record(11, "chart_11_ebitda_margin_trajectory.png", "Financial Analysis", "Income Statement Tab")

# =============================================================================
# CHART 12: Free Cash Flow Quality — Mgmt Non-GAAP FCF vs Economic FCF Ex-SBC
# =============================================================================
mgmt_fcf = [v/1000 for v in row_vals(ws_cf, 41, ANN_COLS)]
econ_fcf = [v/1000 for v in row_vals(ws_cf, 43, ANN_COLS)]

fig, ax = plt.subplots(figsize=(8.8, 4.7))
ax.bar(x - 0.19, mgmt_fcf, width=0.36, color=BLUE, label="Management Non-GAAP FCF ($B, Adds Back SBC)")
ax.bar(x + 0.19, econ_fcf, width=0.36, color=NAVY, label="Economic Levered FCF Ex-SBC ($B, Real Cash Basis)")
for i in [0, 3, 4, 9]:
    ax.text(x[i]-0.19, mgmt_fcf[i]+0.22, f"${mgmt_fcf[i]:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
    ax.text(x[i]+0.19, econ_fcf[i]+0.22, f"${econ_fcf[i]:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
ax.axvline(HIST_IDX, color="#595959", ls="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LBLS, fontsize=9)
ax.set_ylabel("Free Cash Flow ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(mgmt_fcf)*1.18)
ax.set_title("Figure 12 - Free Cash Flow Quality: Management Non-GAAP FCF vs. Economic FCF Ex-SBC", fontsize=11.2, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_12_fcf_reconciliation_sbc.png", "ServiceNow SEC 10-Ks / Q3 2026 10-Q Cash Flow Statements, internal draft model [ASSUMPTION].")
record(12, "chart_12_fcf_reconciliation_sbc.png", "Financial Analysis", "Cash Flow Statement Tab")

# =============================================================================
# CHART 13: Rule of 50+ Dashboard (Management Basis vs Economic Ex-SBC Basis)
# =============================================================================
mgmt_fcf_m = [v*100 for v in row_vals(ws_cf, 42, ANN_COLS)]
econ_fcf_m = [v*100 for v in row_vals(ws_cf, 44, ANN_COLS)]
r_mgmt = [rev_gr[i] + mgmt_fcf_m[i] for i in range(1, len(ANN_COLS))]
r_econ = [rev_gr[i] + econ_fcf_m[i] for i in range(1, len(ANN_COLS))]
x_r = np.arange(len(ANN_LBLS) - 1)

fig, ax = plt.subplots(figsize=(8.6, 4.6))
ax.plot(x_r, r_mgmt, color=GREEN, marker="o", lw=2.3, label="Rule of X — Management Basis (Rev Growth + Non-GAAP FCF %)")
ax.plot(x_r, r_econ, color=NAVY, marker="s", lw=2.3, label="Rule of X — Economic Basis (Rev Growth + Ex-SBC FCF %)")
ax.axhline(50, color=GOLD, ls="--", lw=1.2, label="Rule of 50 Elite SaaS Benchmark")
ax.axhline(40, color=GREY, ls=":", lw=1.1, label="Rule of 40 Institutional Benchmark")
for i in [0, 2, 3, 8]:
    ax.text(x_r[i], r_mgmt[i]+1.3, f"{r_mgmt[i]:.0f}", ha="center", fontsize=8.5, fontweight="bold", color=GREEN)
    ax.text(x_r[i], r_econ[i]-2.6, f"{r_econ[i]:.0f}", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
ax.set_xticks(x_r)
ax.set_xticklabels(ANN_LBLS[1:], fontsize=9)
ax.set_ylabel("Combined Score (Growth % + FCF Margin %)", fontsize=9.5, fontweight="bold")
ax.set_ylim(25, 68)
ax.set_title("Figure 13 - ServiceNow 'Rule of 50+' Profile: Management vs. Economic Ex-SBC Basis", fontsize=11.3, fontweight="bold", pad=12)
ax.legend(loc="lower left", frameon=False, fontsize=8.2)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_13_rule_of_50_dashboard.png", "ServiceNow SEC 10-Ks / Q3 2026 Earnings Release ('Rule of 57'), internal draft model [ASSUMPTION].")
record(13, "chart_13_rule_of_50_dashboard.png", "Financial Analysis", "IS & CF Tabs")

# =============================================================================
# CHART 14: Balance Sheet Inflection — Cash & Mkt Sec vs Gross Debt (Post-Armis)
# =============================================================================
bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
bs_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
cash_mkt = np.array(row_vals(ws_bs, 47, bs_cols)) / 1000
gross_d = np.array(row_vals(ws_bs, 46, bs_cols)) / 1000
net_d = np.array(row_vals(ws_bs, 48, bs_cols)) / 1000
xb = np.arange(len(bs_lbls))

fig, ax = plt.subplots(figsize=(8.8, 4.7))
ax.bar(xb - 0.18, cash_mkt, width=0.35, color=BLUE, label="Cash & Marketable Securities ($B)")
ax.bar(xb + 0.18, gross_d, width=0.35, color=RED, alpha=0.8, label="Total Gross Debt — CP + Senior Notes ($B)")
ax.plot(xb, net_d, color="black", marker="D", lw=2.0, markersize=5, label="Net Debt / (Net Cash) ($B)")
ax.axhline(0, color="#333333", lw=0.9)
ax.annotate("Armis ($7.6B) & Veza ($1.2B)\nCash M&A Swing to Slight Net Debt", xy=(4, net_d[4]), xytext=(1.8, 12.0),
            fontsize=8, color=RED, fontweight="bold", arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
ax.set_xticks(xb)
ax.set_xticklabels(bs_lbls, fontsize=8.5)
ax.set_ylabel("$ Billions", fontsize=10, fontweight="bold")
ax.set_title("Figure 14 - Balance Sheet Capital Structure & De-Leveraging Trajectory (FY22A–FY31E)", fontsize=11.3, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_14_balance_sheet_net_debt_shift.png", "ServiceNow FY2023–FY2025 10-Ks, Q3 2026 10-Q ($7.52B debt vs $6.96B cash/mkt sec), draft model [ASSUMPTION].")
record(14, "chart_14_balance_sheet_net_debt_shift.png", "Financial Analysis / Balance Sheet", "Balance Sheet Tab")

# =============================================================================
# CHART 15: Expanded ~$360B TAM Breakdown by Pillar [ASSUMPTION]
# =============================================================================
tam_pillars = [
    "CRM, Industry & CPQ\n(incl. Logik.ai)",
    "Technology Workflows\n(ITSM, ITOM, ITAM)",
    "Core Business Workflows\n(HRSD, EmployeeWorks)",
    "Creator, Low-Code &\nWorkflow Data Fabric",
    "Autonomous Security &\nAI Gov. (Armis + Veza)",
]
tam_vals = [115, 95, 65, 45, 40]
tam_cagr = ["~11% CAGR", "~10% CAGR", "~11% CAGR", "~14% CAGR", "~17% CAGR"]
xt = np.arange(len(tam_pillars))

fig, ax = plt.subplots(figsize=(8.6, 4.5))
bars = ax.barh(xt, tam_vals, height=0.55, color=[NAVY, BLUE, LTBLUE, GREEN, ORANGE], alpha=0.9)
for i, b in enumerate(bars):
    ax.text(b.get_width()+2.0, b.get_y()+b.get_height()/2, f"${tam_vals[i]}B  ({tam_cagr[i]})", va="center", fontsize=9, fontweight="bold")
ax.invert_yaxis()
ax.set_yticks(xt)
ax.set_yticklabels(tam_pillars, fontsize=9)
ax.set_xlabel("Estimated 2026 Addressable Market ($ Billions) [ASSUMPTION]", fontsize=9.5, fontweight="bold")
ax.set_xlim(0, 152)
ax.set_title("Figure 15 - ServiceNow Expanded ~$360B Total Addressable Market by Pillar [ASSUMPTION]", fontsize=11.3, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_15_tam_expansion_pillars.png", "Analyst TAM synthesis [ASSUMPTION] based on ServiceNow Financial Analyst Days (2023–2026) & Gartner/IDC benchmarks.")
record(15, "chart_15_tam_expansion_pillars.png", "Market Opportunity (TAM)", "Task 1 TAM Sizing [ASSUMPTION]")

# =============================================================================
# CHART 16: Bear / Base / Bull Scenario Revenue & GAAP EBIT Margin Comparison
# =============================================================================
sc_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
xsc = np.arange(len(sc_yrs))
# Compute exact Bear/Base/Bull revenue trajectories directly from Scenarios inputs so 100% synced!
sub_25 = ws_rev["E6"].value
ps_series = row_vals(ws_rev, 9, [7, 8, 9, 10, 11, 12])
rev_sc = {}
ebit_m_sc = {}
for name, r_sub, r_cogs, r_opex in [("Bear", 9, 14, 19), ("Base", 10, 15, 20), ("Bull", 11, 16, 21)]:
    gs = row_vals(ws_sc, r_sub, range(3, 9))
    cg = row_vals(ws_sc, r_cogs, range(3, 9))
    ox = row_vals(ws_sc, r_opex, range(3, 9))
    ps_c = [1.25, 1.18, 1.12, 1.08, 1.05, 1.05]
    revs, ems = [], []
    cur_sub = sub_25
    for i in range(6):
        cur_sub = cur_sub * (1 + gs[i])
        tot_r = cur_sub + ps_series[i]
        gp = tot_r - (cur_sub * cg[i] + ps_series[i] * ps_c[i])
        ebit = gp - tot_r * ox[i]
        revs.append(tot_r / 1000)
        ems.append(ebit / tot_r * 100)
    rev_sc[name] = revs
    ebit_m_sc[name] = ems

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
for nm, col, mk in [("Bull", GREEN, "^"), ("Base", NAVY, "o"), ("Bear", RED, "v")]:
    ax1.plot(xsc, rev_sc[nm], color=col, marker=mk, lw=2.2, label=f"{nm} (${rev_sc[nm][-1]:.1f}B FY31E)")
    ax2.plot(xsc, ebit_m_sc[nm], color=col, marker=mk, lw=2.2, label=f"{nm} ({ebit_m_sc[nm][-1]:.1f}% FY31E)")
ax1.set_xticks(xsc); ax1.set_xticklabels(sc_yrs, fontsize=8.5)
ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
ax1.set_title("Revenue Trajectory ($B)", fontsize=10.5, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.set_xticks(xsc); ax2.set_xticklabels(sc_yrs, fontsize=8.5)
ax2.set_ylabel("GAAP EBIT Margin (%)", fontsize=9.5, fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_title("GAAP Operating Margin (%)", fontsize=10.5, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.2)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 16 - Bear / Base / Bull Scenario Operating Projections (FY26E–FY31E) [ASSUMPTION]", fontsize=11.5, fontweight="bold", y=0.99)
finish(fig, "chart_16_scenario_revenue_ebit_comparison.png", "ServiceNow Financial Model (Scenarios tab — Cases 1, 2, and 3) [ASSUMPTION].")
record(16, "chart_16_scenario_revenue_ebit_comparison.png", "Scenario Analysis", "Scenarios Tab")

# =============================================================================
# CHART 28 (CORE PRIORITY): DCF Sensitivity 5x5 Heatmap (Float fmt='.2f')
# =============================================================================
wacc_ax = [ws_dcf.cell(r, 1).value * 100 for r in range(46, 51)]
g_ax = [ws_dcf.cell(45, c).value * 100 for c in range(2, 7)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(46, 51)], dtype=float)
df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])

fig, ax = plt.subplots(figsize=(7.6, 5.1))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=92.80,
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax)
# Highlight center cell (Base WACC 9.70%, Base g 3.00%)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#1F4E79", lw=2.8))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 17 (Chart 28) - DCF Perpetuity Sensitivity ($/sh, SBC Expensed | Center = $90.95)", fontsize=11, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish(fig, "chart_28_dcf_sensitivity_heatmap.png", "ServiceNow Financial Model (DCF tab live SUMPRODUCT sensitivity grid; color centered at $92.80 current price).")
record(17, "chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF", "DCF Tab (Live 5x5 Grid)")

# =============================================================================
# CHART 29: DCF Value Bridge Waterfall ($B & Implied Equity Value)
# =============================================================================
pv_ufcf = ws_dcf["B28"].value / 1000
pv_tv = ws_dcf["B31"].value / 1000
ev_dcf = ws_dcf["B32"].value / 1000
debt_b = ws_dcf["B35"].value / 1000  # negative
cash_b = ws_dcf["B37"].value / 1000
strat_b = ws_dcf["B38"].value / 1000
eq_dcf = ws_dcf["B39"].value / 1000

wf_lbls = ["PV of 5Y\nUFCFs", "PV of Term.\nValue (g=3%)", "Implied\nEV", "Less: Gross\nDebt", "Plus: Cash\n& Mkt Sec", "Plus: Strat.\nInvestments", "Implied\nEquity Val."]
wf_vals = [pv_ufcf, pv_tv, ev_dcf, debt_b, cash_b, strat_b, eq_dcf]
bottoms = [0, pv_ufcf, 0, ev_dcf + debt_b, ev_dcf + debt_b, ev_dcf + debt_b + cash_b, 0]
heights = [pv_ufcf, pv_tv, ev_dcf, -debt_b, cash_b, strat_b, eq_dcf]
wf_cols = [BLUE, LTBLUE, NAVY, RED, GREEN, GREEN, NAVY]
xw = np.arange(len(wf_lbls))

fig, ax = plt.subplots(figsize=(9.0, 4.8))
for i in range(len(wf_lbls)):
    ax.bar(xw[i], heights[i], bottom=bottoms[i], width=0.58, color=wf_cols[i], alpha=0.9)
    top_y = bottoms[i] + heights[i]
    sign = "-" if wf_vals[i] < 0 else ("+" if i in (1, 4, 5) else "")
    lbl_v = f"{sign}${abs(wf_vals[i]):.1f}B"
    if i == 6:
        lbl_v += f"\n(${ws_dcf['B41'].value:.2f}/sh)"
    ax.text(xw[i], top_y + 1.8, lbl_v, ha="center", va="bottom", fontsize=8.3, fontweight="bold")
ax.set_xticks(xw)
ax.set_xticklabels(wf_lbls, fontsize=8.5)
ax.set_ylabel("Valuation ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(ev_dcf, eq_dcf) * 1.22)
ax.set_title("Figure 18 (Chart 29) - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge", fontsize=11.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_29_dcf_value_bridge_waterfall.png", "ServiceNow Financial Model (DCF tab; Q3 2026 10-Q Balance Sheet bridge; 1,050.0M TSM diluted shares).")
record(18, "chart_29_dcf_value_bridge_waterfall.png", "Valuation — DCF", "DCF & Balance Sheet Tabs")

# =============================================================================
# CHART 30: Comparable Companies — LTM Growth vs EV / NTM Revenue Scatter
# =============================================================================
comp_rows = list(range(5, 13)) + [20]
tks = [ws_comp.cell(r, 2).value for r in comp_rows]
grs = [ws_comp.cell(r, 9).value * 100 for r in comp_rows]
ev_ntmr = [ws_comp.cell(r, 13).value for r in comp_rows]
mcaps = [ws_comp.cell(r, 4).value for r in comp_rows]

fig, ax = plt.subplots(figsize=(8.6, 5.0))
for i, tk in enumerate(tks):
    is_now = (tk == "NOW")
    sz = 260 if is_now else max(70, min(320, np.sqrt(mcaps[i]) * 14))
    ax.scatter(grs[i], ev_ntmr[i], s=sz, color=RED if is_now else BLUE,
               edgecolors="black" if is_now else NAVY, linewidth=1.6 if is_now else 0.9, alpha=0.88, zorder=5 if is_now else 3)
    dx, dy = (0.7, 0.35) if tk not in ("ORCL", "CRM") else (0.7, -0.55)
    ax.text(grs[i] + dx, ev_ntmr[i] + dy, f"{tk} ({ev_ntmr[i]:.1f}x)", fontsize=8.8, fontweight="bold" if is_now else "normal",
            color=RED if is_now else "#222222")
# Linear regression trendline across peers
coef = np.polyfit(grs[:-1], ev_ntmr[:-1], 1)
xline = np.linspace(min(grs)-2, max(grs)+2, 50)
ax.plot(xline, np.polyval(coef, xline), color=GREY, ls="--", lw=1.3, label="Peer Regression Trendline")
ax.set_xlabel("LTM Revenue Growth (%)", fontsize=10, fontweight="bold")
ax.set_ylabel("EV / NTM Revenue (CY2027E, x)", fontsize=10, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 19 (Chart 30) - Enterprise Software Comps: Revenue Growth vs. EV / NTM Revenue", fontsize=11.3, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance closing data (Nov 27, 2026) & ServiceNow Comparable Companies tab (bubble size ~ sqrt Market Cap).")
record(19, "chart_30_comps_growth_vs_multiple.png", "Valuation — Comps", "Comparable Companies Tab")

# =============================================================================
# CHART 31: Peer Multiples Comparison Bar (EV / NTM Revenue & NTM P/E)
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
order1 = np.argsort(ev_ntmr)
ax1.barh(np.arange(len(tks)), [ev_ntmr[i] for i in order1],
         color=[RED if tks[i] == "NOW" else BLUE for i in order1], height=0.6)
ax1.axvline(ws_comp["M16"].value, color="black", ls="--", lw=1.2, label=f"Peer Median: {ws_comp['M16'].value:.1f}x")
for pos, idx in enumerate(order1):
    ax1.text(ev_ntmr[idx]+0.2, pos, f"{ev_ntmr[idx]:.1f}x", va="center", fontsize=8.3, fontweight="bold")
ax1.set_yticks(np.arange(len(tks))); ax1.set_yticklabels([tks[i] for i in order1], fontsize=9)
ax1.set_xlim(0, 14.2); ax1.set_xlabel("EV / NTM Revenue (x)", fontsize=9.5, fontweight="bold")
ax1.set_title("EV / NTM Revenue (CY27E)", fontsize=10.5, fontweight="bold")
ax1.legend(loc="lower right", frameon=False, fontsize=8.2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

fpes = [ws_comp.cell(r, 14).value for r in comp_rows]
order2 = np.argsort(fpes)
ax2.barh(np.arange(len(tks)), [fpes[i] for i in order2],
         color=[RED if tks[i] == "NOW" else NAVY for i in order2], height=0.6)
ax2.axvline(ws_comp["N16"].value, color="black", ls="--", lw=1.2, label=f"Peer Median: {ws_comp['N16'].value:.1f}x")
for pos, idx in enumerate(order2):
    ax2.text(fpes[idx]+1.2, pos, f"{fpes[idx]:.1f}x", va="center", fontsize=8.3, fontweight="bold")
ax2.set_yticks(np.arange(len(tks))); ax2.set_yticklabels([tks[i] for i in order2], fontsize=9)
ax2.set_xlim(0, 105); ax2.set_xlabel("NTM Non-GAAP P/E (x)", fontsize=9.5, fontweight="bold")
ax2.set_title("NTM Non-GAAP P/E", fontsize=10.5, fontweight="bold")
ax2.legend(loc="lower right", frameon=False, fontsize=8.2)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 20 (Chart 31) - Enterprise Software Peer Valuation Multiples (as of Nov 27, 2026)", fontsize=11.5, fontweight="bold", y=0.99)
finish(fig, "chart_31_peer_multiples_comparison.png", "Yahoo Finance (Nov 27, 2026) & ServiceNow Comparable Companies tab (NOW highlighted in red).")
record(20, "chart_31_peer_multiples_comparison.png", "Valuation — Comps", "Comparable Companies Tab")

# =============================================================================
# CHART 32 (CORE PRIORITY): Valuation Football Field
# =============================================================================
ff_rows = [6, 7, 8, 9, 10, 11, 12]
ff_lbls = [
    "DCF: Perpetuity Growth\n(WACC ±50bp / g ±50bp, 35%)",
    "DCF: Exit EV/EBITDA\n(18x–22x FY31E, 15%)",
    "Comps: EV / NTM Rev\n(5.0x–7.0x FY27E, 25%)",
    "Comps: NTM Non-GAAP P/E\n(19x–27x FY27E, 25%)",
    "52-Week Trading Range\n(Reference Only, 0%)",
    "Precedent SaaS M&A*\n(7x–9x NTM Rev, 0%)",
    "Blended 12M Target Range\n(100% Weighted)",
]
ff_lo = [ws_val.cell(r, 2).value for r in ff_rows]
ff_ba = [ws_val.cell(r, 3).value for r in ff_rows]
ff_hi = [ws_val.cell(r, 4).value for r in ff_rows]
cur_p = ws_wacc["B18"].value
tgt_p = ws_val["B16"].value

fig, ax = plt.subplots(figsize=(9.0, 5.2))
yf_pos = np.arange(len(ff_lbls))
ff_cols = [NAVY, BLUE, GREEN, LTBLUE, LTGREY, GREY, ORANGE]
for i in range(len(ff_lbls)):
    ax.barh(yf_pos[i], ff_hi[i] - ff_lo[i], left=ff_lo[i], height=0.52, color=ff_cols[i], alpha=0.85)
    ax.plot(ff_ba[i], yf_pos[i], marker="D", color="white", markeredgecolor="black", markersize=6, zorder=5)
    ax.text(ff_lo[i] - 1.5, yf_pos[i], f"${ff_lo[i]:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
    ax.text(ff_hi[i] + 1.5, yf_pos[i], f"${ff_hi[i]:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
ax.axvline(cur_p, color=RED, ls="--", lw=1.8, label=f"Current Price: ${cur_p:.2f}")
ax.axvline(tgt_p, color="black", ls="-", lw=2.0, label=f"12M Target Price: ${tgt_p:.2f} (+14.2%, HOLD)")
ax.invert_yaxis()
ax.set_yticks(yf_pos)
ax.set_yticklabels(ff_lbls, fontsize=8.8)
ax.set_xlim(62, 192)
ax.set_xlabel("Implied Value Per Share ($, Split-Adjusted)", fontsize=10, fontweight="bold")
ax.set_title("Figure 21 (Chart 32) - ServiceNow (NOW) Multi-Methodology Valuation Football Field", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, ls="--")
finish(fig, "chart_32_valuation_football_field.png", "ServiceNow Financial Model (Valuation Summary tab); *Precedent M&A weighted 0% (cross-check only); diamonds = Base.")
record(21, "chart_32_valuation_football_field.png", "Valuation Summary", "Valuation Summary Tab")

# =============================================================================
# CHART 33: Bear / Base / Bull Implied Share Prices & Prob-Weighted Expected Value
# =============================================================================
sc_lbls = ["Bear Case\n(25% Prob.)", "Current Price\n(Nov 27, 2026)", "Base Case\n(50% Prob.)", "Prob.-Weighted\nExpected Val.", "Bull Case\n(25% Prob.)"]
sc_px = [ws_val["E24"].value, cur_p, ws_val["E25"].value, ws_val["F27"].value, ws_val["E26"].value]
sc_cols = [RED, GREY, NAVY, GOLD, GREEN]
xs3 = np.arange(len(sc_lbls))

fig, ax = plt.subplots(figsize=(8.4, 4.6))
bars = ax.bar(xs3, sc_px, width=0.52, color=sc_cols, alpha=0.9)
for i, b in enumerate(bars):
    ret = (sc_px[i] / cur_p - 1) * 100
    ret_s = "" if i == 1 else f"\n({ret:+.1f}%)"
    ax.text(b.get_x()+b.get_width()/2, b.get_height()+2.2, f"${sc_px[i]:.2f}{ret_s}", ha="center", va="bottom", fontsize=9, fontweight="bold")
ax.axhline(cur_p, color=RED, ls="--", lw=1.2)
ax.set_xticks(xs3)
ax.set_xticklabels(sc_lbls, fontsize=9)
ax.set_ylabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(sc_px)*1.24)
ax.set_title("Figure 22 (Chart 33) - Bear / Base / Bull Implied Prices & Probability-Weighted Value", fontsize=11.3, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
finish(fig, "chart_33_bear_base_bull_targets.png", "ServiceNow Financial Model (Valuation Summary & Scenarios live Case 1/2/3 runs) [ASSUMPTION].")
record(22, "chart_33_bear_base_bull_targets.png", "Valuation Summary", "Valuation Summary Tab")

# =============================================================================
# WRITE chart_index.txt & VERIFY ALL 22 PNGs WITH PILLOW
# =============================================================================
idx_lines = [
    "SERVICENOW, INC. (NYSE: NOW) — INITIATING COVERAGE CHART INDEX (2026-11-28)",
    "==========================================================================",
    f"Total Charts Generated: {len(chart_log)} (All 300 DPI PNG, verified via Pillow)",
    "Model Source: research/companies/NOW/models/NOW_Financial_Model_2026-11-28.xlsx (recalculated cached values)",
    "",
    "GENERATED CHARTS:",
]
for num, fn, sec, src in chart_log:
    p = OUT_DIR / fn
    im = Image.open(p)
    w, h = im.size
    kb = p.stat().st_size / 1024.0
    idx_lines.append(f"  Figure {num:02d} | {fn:46s} | {sec:30s} | {w}x{h}px ({kb:.0f} KB) | {src}")

idx_lines += [
    "",
    "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
    "  - Revenue by 4 Workflow Areas (Technology / CRM & Industry / Core Business / Creator): Omitted — exact dollar split not disclosed in FY2025 10-K or Q3 2026 10-Q (Chart 03 uses disclosed ASC 606 Subscription vs. Professional Services).",
    "  - Private Funding Rounds / Cap Table History: Omitted — ServiceNow has been public on NYSE since June 2012.",
    "  - Granular Customer Logo Churn / Cohort Revenue Tables: Omitted — only >$5M ACV count (680) and 98% gross renewal rate are disclosed in SEC filings (captured in Chart 06).",
    "  - Street Target Price Distribution: Omitted — paid sell-side consensus distribution feed not connected.",
]

(OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
print(f"Successfully generated and verified {len(chart_log)} charts in {OUT_DIR}")
for l in idx_lines[6:6+len(chart_log)]:
    print(l)
