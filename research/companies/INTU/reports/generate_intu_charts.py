#!/usr/bin/env python3
"""
Task 4 — Publication-Grade Chart Generator for Intuit Inc. (NASDAQ: INTU)
Generates 18 high-resolution 300 DPI PNG charts directly from the LibreOffice-recalculated
Excel model (INTU_Financial_Model_2026-11-28.xlsx) and verified market CSVs, plus chart_index.txt.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/INTU")
MODEL_PATH = BASE_DIR / "models" / "INTU_Financial_Model_2026-11-28.xlsx"
DATA_DIR = BASE_DIR / "data"
CHART_DIR = BASE_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Color Palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2B8A7E"
GOLD = "#D99B26"
CORAL = "#C55A11"
RED = "#C0392B"
GRAY = "#7F7F7F"
DARK_GRAY = "#333333"
LIGHT_GRAY = "#D9D9D9"
GREEN = "#2E7D32"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

YEARS_ALL = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
COLS_ANNUAL = [2, 3, 4, 6, 7, 8, 9, 10]  # Skip Col 5 (LTM) for annual trend charts!

def get_series(ws, row, cols=COLS_ANNUAL):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def finalize(fig, fname, source_text):
    fig.text(0.01, 0.01, f"Source: {source_text}", fontsize=7.5, style="italic", color="#595959")
    plt.tight_layout(rect=[0, 0.035, 1, 0.97])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_log = []

def log_chart(fname, fig_num, title, section, source):
    chart_log.append((fig_num, fname, title, section, source))

# =============================================================================
# CHART 01: Stock Price Performance (24M vs S&P 500 & IGV Software ETF)
# =============================================================================
intu_df = pd.read_csv(DATA_DIR / "intu_price_history.csv", index_col=0, parse_dates=True)
spx_df = pd.read_csv(DATA_DIR / "sp500_history.csv", index_col=0, parse_dates=True)
igv_df = pd.read_csv(DATA_DIR / "igv_history.csv", index_col=0, parse_dates=True)
for df in (intu_df, spx_df, igv_df):
    df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)

cutoff = intu_df.index[-1] - pd.Timedelta(days=730)
p_intu = intu_df.loc[intu_df.index >= cutoff, "Close"]
p_spx = spx_df.loc[spx_df.index >= cutoff, "Close"]
p_igv = igv_df.loc[igv_df.index >= cutoff, "Close"]
idx_df = pd.concat([p_intu.rename("INTU"), p_spx.rename("SPX"), p_igv.rename("IGV")], axis=1).dropna()
norm = idx_df / idx_df.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.0, 4.6), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
ax1.plot(norm.index, norm["INTU"], color=NAVY, lw=2.2, label=f"Intuit (INTU): ${p_intu.iloc[-1]:.2f} ({norm['INTU'].iloc[-1]-100:+.1f}%)")
ax1.plot(norm.index, norm["SPX"], color=GRAY, lw=1.5, ls="--", label=f"S&P 500: ({norm['SPX'].iloc[-1]-100:+.1f}%)")
ax1.plot(norm.index, norm["IGV"], color=TEAL, lw=1.5, ls="-.", label=f"iShares Software ETF (IGV): ({norm['IGV'].iloc[-1]-100:+.1f}%)")
ax1.axhline(100, color="#AAAAAA", lw=0.7, ls=":")
# Annotate May 2026 & Nov 2026 drops
ax1.annotate("May '26: Q3 DIY Tax\n& Restructuring (-20%)", xy=(pd.Timestamp("2026-05-21"), norm["INTU"].asof(pd.Timestamp("2026-05-21"))),
             xytext=(pd.Timestamp("2026-01-15"), 52), fontsize=7.5, color=RED, fontweight="bold",
             arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
ax1.annotate("Nov 20 '26: Credit Karma\nCut & Mailchimp Sale (-13%)", xy=(pd.Timestamp("2026-11-20"), norm["INTU"].asof(pd.Timestamp("2026-11-20"))),
             xytext=(pd.Timestamp("2026-06-15"), 32), fontsize=7.5, color=CORAL, fontweight="bold",
             arrowprops=dict(arrowstyle="->", color=CORAL, lw=0.9))
ax1.set_title("Intuit Inc. (INTU) — 24-Month Indexed Price Performance vs. Benchmarks (Base = 100)", fontsize=11.5, fontweight="bold", color=NAVY, pad=8)
ax1.set_ylabel("Indexed Price (Nov 2024 = 100)", fontsize=9)
ax1.legend(loc="upper right", fontsize=8, frameon=True, facecolor="white", framealpha=0.9)

# Actual INTU USD price panel below
ax2.fill_between(idx_df.index, idx_df["INTU"], color=LIGHT_BLUE, alpha=0.25)
ax2.plot(idx_df.index, idx_df["INTU"], color=BLUE, lw=1.4)
ax2.axhline(408, color=GREEN, lw=1.2, ls="--", label="12M Target: $408")
ax2.set_ylabel("INTU ($)", fontsize=8.5)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax2.legend(loc="upper right", fontsize=7.5, frameon=False)
finalize(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through Nov 27, 2026; internal draft 12M Target ($408).")
log_chart("chart_01_stock_price_performance.png", 1, "Intuit 24-Month Stock Price Performance vs. S&P 500 & IGV", "Page 1 Summary", "Yahoo Finance (Nov 27, 2026)")

# =============================================================================
# CHART 02: Revenue Trajectory & Core Growth (FY24A–FY31E)
# =============================================================================
rev_tot = get_series(ws_rev, 30)
rev_core = get_series(ws_rev, 26)
core_g = [None] + [(rev_core[i]/rev_core[i-1]-1)*100 for i in range(1, len(rev_core))]
tot_g = [None] + [(rev_tot[i]/rev_tot[i-1]-1)*100 for i in range(1, len(rev_tot))]

fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
x = np.arange(len(YEARS_ALL))
w = 0.36
b1 = ax1.bar(x - w/2, [v/1000 for v in rev_tot], w, color=NAVY, label="Consolidated Revenue ($B)")
b2 = ax1.bar(x + w/2, [v/1000 for v in rev_core], w, color=TEAL, label="Core Revenue Ex-Mailchimp ($B)")
ax1.axvline(2.5, color=GRAY, ls=":", lw=1.1)
ax1.text(2.6, 31.5, "Forecast [ASSUMPTION]\n(Mailchimp Exits Mid-FY27E)", fontsize=7.5, color=GRAY, style="italic")
for i in range(len(x)):
    ax1.text(x[i] - w/2, rev_tot[i]/1000 + 0.45, f"${rev_tot[i]/1000:.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 35)
ax1.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_ALL, fontsize=9)

ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x[1:], core_g[1:], color=GOLD, marker="o", lw=2.2, label="Core Ex-Mailchimp YoY Growth (%)")
ax2.plot(x[1:], tot_g[1:], color=CORAL, marker="s", lw=1.6, ls="--", label="Consolidated YoY Growth (%)")
for i in range(1, len(x)):
    ax2.text(x[i], core_g[i] + 0.8, f"{core_g[i]:.1f}%", ha="center", fontsize=7.5, color="#9C6B00", fontweight="bold")
ax2.set_ylim(0, 22)
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=CORAL)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=7.8, frameon=True, facecolor="white")
ax1.set_title("Consolidated vs. Core Ex-Mailchimp Revenue Trajectory & Growth (FY24A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY)
finalize(fig, "chart_02_revenue_trajectory_growth.png", "Intuit FY2026 Form 10-K, Nov 19, 2026 Recast 8-K, and internal draft Base Case model [ASSUMPTION].")
log_chart("chart_02_revenue_trajectory_growth.png", 2, "Consolidated vs. Core Revenue Trajectory & Growth (FY24A–FY31E)", "Financial Analysis", "FY26 10-K & Draft Model")

# =============================================================================
# CHART 03 (PRIORITY): Revenue by Product/Segment Stacked Area (FY24A–FY31E)
# =============================================================================
online_eco = [v/1000 for v in get_series(ws_rev, 10)]
desktop_eco = [v/1000 for v in get_series(ws_rev, 14)]
turbotax = [v/1000 for v in get_series(ws_rev, 18)]
ck = [v/1000 for v in get_series(ws_rev, 20)]
protax = [v/1000 for v in get_series(ws_rev, 22)]
mailchimp = [v/1000 for v in get_series(ws_rev, 28)]

fig, ax = plt.subplots(figsize=(8.0, 4.4))
ax.stackplot(
    x, online_eco, desktop_eco, turbotax, ck, protax, mailchimp,
    labels=["GBS Online Ecosystem (QBO + Services)", "GBS Desktop Ecosystem", "TurboTax (DIY + Live)", "Credit Karma", "ProTax", "Mailchimp (Divested Early CY27)"],
    colors=[NAVY, LIGHT_BLUE, TEAL, GOLD, "#8FAADC", CORAL], alpha=0.92
)
ax.axvline(2.5, color="black", ls="--", lw=1.0)
ax.text(2.58, 28.5, "Projected [ASSUMPTION]", fontsize=8, fontweight="bold", color=DARK_GRAY)
totals_b = [v/1000 for v in rev_tot]
for i in [0, 2, 3, 7]:
    ax.text(x[i], totals_b[i] + 0.5, f"${totals_b[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(x)
ax.set_xticklabels(YEARS_ALL, fontsize=9)
ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 33.5)
ax.legend(loc="upper left", fontsize=7.8, frameon=True, facecolor="white", ncol=2)
ax.set_title("Intuit Revenue Mix by Segment & Product Line (FY24A–FY31E, Recast Basis)", fontsize=11.5, fontweight="bold", color=NAVY)
finalize(fig, "chart_03_revenue_by_product_stacked_area.png", "Intuit Recast 8-K (Nov 19, 2026), Q1 FY27 10-Q, and Base Case Revenue Model [ASSUMPTION].")
log_chart("chart_03_revenue_by_product_stacked_area.png", 3, "Revenue by Product/Segment Stacked Area (FY24A–FY31E)", "Financial Analysis", "Recast 8-K & Draft Model")

# =============================================================================
# CHART 04 (PRIORITY): Revenue by Geography Stacked Bar (FY24A–FY31E)
# =============================================================================
us_rev = [v/1000 for v in get_series(ws_rev, 41)]
intl_rev = [v/1000 for v in get_series(ws_rev, 42)]
intl_share = [v*100 for v in get_series(ws_rev, 40)]

fig, ax = plt.subplots(figsize=(8.0, 4.2))
ax.bar(x, us_rev, 0.58, color=NAVY, label="United States (~91%–92%)")
ax.bar(x, intl_rev, 0.58, bottom=us_rev, color=GOLD, label="International (~8%–9%)")
ax.axvline(2.5, color=GRAY, ls=":", lw=1.0)
for i in range(len(x)):
    ax.text(x[i], us_rev[i]/2, f"${us_rev[i]:.1f}B", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
    ax.text(x[i], us_rev[i] + intl_rev[i] + 0.45, f"Intl: {intl_share[i]:.1f}%", ha="center", fontsize=7.5, color="#8A5E00", fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(YEARS_ALL, fontsize=9)
ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 34)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
ax.set_title("Intuit Revenue by Geography: U.S. vs. International (FY24A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY)
finalize(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Intuit FY2026 Form 10-K Note 14 (~8% International FY24–FY26) and Base Case Model [ASSUMPTION].")
log_chart("chart_04_revenue_by_geography_stacked_bar.png", 4, "Revenue by Geography Stacked Bar (FY24A–FY31E)", "Financial Analysis", "FY26 10-K Note 14 & Draft Model")

# =============================================================================
# CHART 05: GBS Transformation — Online Ecosystem vs. Desktop Mix
# =============================================================================
qbo = [v/1000 for v in get_series(ws_rev, 6)]
osvc = [v/1000 for v in get_series(ws_rev, 8)]
gbs_tot = [v/1000 for v in get_series(ws_rev, 15)]
online_pct = [online_eco[i]/gbs_tot[i]*100 for i in range(len(x))]

fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
ax1.bar(x, qbo, 0.55, color=NAVY, label="QBO Accounting ($B)")
ax1.bar(x, osvc, 0.55, bottom=qbo, color=TEAL, label="Online Services ex-Mailchimp ($B)")
ax1.bar(x, desktop_eco, 0.55, bottom=[qbo[i]+osvc[i] for i in range(len(x))], color=LIGHT_GRAY, edgecolor=GRAY, label="Desktop Ecosystem ($B)")
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_ALL, fontsize=9)
ax1.set_ylabel("GBS Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 22)
ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, online_pct, color=GOLD, marker="o", lw=2.2, label="Online Ecosystem % of GBS")
for i in [0, 2, 4, 7]:
    ax2.text(x[i], online_pct[i]+1.8, f"{online_pct[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color="#8A5E00")
ax2.set_ylim(50, 100)
ax2.set_ylabel("Online Ecosystem Share of GBS (%)", fontsize=9, fontweight="bold", color="#8A5E00")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1+l2, lb1+lb2, loc="upper left", fontsize=7.8, frameon=True, facecolor="white")
ax1.set_title("Global Business Solutions (Ex-Mailchimp): Cloud & Services Mix Shift (FY24A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY)
finalize(fig, "chart_05_gbs_online_vs_desktop.png", "Intuit Recast 8-K (Nov 19, 2026), Q1 FY27 10-Q, and Base Case Model [ASSUMPTION].")
log_chart("chart_05_gbs_online_vs_desktop.png", 5, "GBS Cloud Online Ecosystem vs. Desktop Mix Shift", "Company 101 / Products", "Recast 8-K & Draft Model")

# =============================================================================
# CHART 06: Consumer Segment Breakdown (TurboTax, Credit Karma, ProTax)
# =============================================================================
fig, ax = plt.subplots(figsize=(8.0, 4.2))
w = 0.25
ax.bar(x - w, turbotax, w, color=NAVY, label="TurboTax (DIY & Live)")
ax.bar(x, ck, w, color=TEAL, label="Credit Karma")
ax.bar(x + w, protax, w, color=GOLD, label="ProTax")
for i in [0, 2, 3, 7]:
    ax.text(x[i]-w, turbotax[i]+0.12, f"${turbotax[i]:.1f}B", ha="center", fontsize=7.2, color=NAVY, fontweight="bold")
    ax.text(x[i], ck[i]+0.12, f"${ck[i]:.1f}B", ha="center", fontsize=7.2, color=TEAL, fontweight="bold")
ax.axvline(2.5, color=GRAY, ls=":", lw=1.0)
ax.set_xticks(x)
ax.set_xticklabels(YEARS_ALL, fontsize=9)
ax.set_ylabel("Segment Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 7.6)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
ax.set_title("Consumer Segment Revenue by Franchise: TurboTax, Credit Karma & ProTax (FY24A–FY31E)", fontsize=11.5, fontweight="bold", color=NAVY)
finalize(fig, "chart_06_consumer_segment_breakdown.png", "Intuit FY2026 10-K, Q1 FY27 10-Q (revised FY27 Credit Karma guide), and Base Case Model [ASSUMPTION].")
log_chart("chart_06_consumer_segment_breakdown.png", 6, "Consumer Segment Breakdown: TurboTax, Credit Karma & ProTax", "Company 101 / Products", "FY26 10-K & Draft Model")

# =============================================================================
# CHART 07: Market Opportunity — Management TAM ($328B) vs. Realistic SAM ($115B)
# =============================================================================
cats = ["Core SMB FMS,\nPayments & Payroll", "Mid-Market ERP\n(IES Frontier)", "U.S. Consumer &\nPro Tax Prep", "Consumer Credit &\nMoney Marketplace"]
mgmt_tam = [96, 90, 35, 107]
sam_est = [40, 25, 25, 25]
intu_ltm = [11.85, 0.15, 5.95, 2.70]  # GBS core ~11.85 + IES 0.15 = 12.0; TurboTax+ProTax = 5.95; CK = 2.70

fig, ax = plt.subplots(figsize=(8.0, 4.2))
yc = np.arange(len(cats))
h = 0.26
ax.barh(yc + h, mgmt_tam, h, color=LIGHT_BLUE, alpha=0.6, label="Management Investor Day TAM ($328B Total)")
ax.barh(yc, sam_est, h, color=BLUE, label="Analyst Serviceable Market — SAM ($115B) [ASSUMPTION]")
ax.barh(yc - h, intu_ltm, h, color=NAVY, label="Intuit LTM Core Revenue ($20.6B Ex-Mailchimp)")
for i in range(len(cats)):
    pen = intu_ltm[i] / sam_est[i] * 100
    ax.text(mgmt_tam[i] + 1.5, yc[i] + h, f"${mgmt_tam[i]}B", va="center", fontsize=8, color=BLUE)
    ax.text(sam_est[i] + 1.5, yc[i], f"${sam_est[i]}B", va="center", fontsize=8, color=NAVY)
    ax.text(intu_ltm[i] + 1.5, yc[i] - h, f"${intu_ltm[i]:.2f}B ({pen:.1f}% of SAM)", va="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_yticks(yc)
ax.set_yticklabels(cats, fontsize=8.8)
ax.set_xlabel("Market Size / Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_xlim(0, 125)
ax.legend(loc="lower right", fontsize=7.8, frameon=True, facecolor="white")
ax.set_title("Intuit Market Opportunity: Management TAM ($328B) vs. Realistic SAM ($115B) & Penetration", fontsize=11, fontweight="bold", color=NAVY)
finalize(fig, "chart_07_tam_penetration_breakdown.png", "Intuit Investor Day (Sep 17, 2026), Constellation Research (Oct 2026, IES ~$150M ARR), and internal SAM estimates [ASSUMPTION].")
log_chart("chart_07_tam_penetration_breakdown.png", 7, "Market Opportunity: TAM vs. Realistic SAM & Penetration", "Market Opportunity (TAM)", "Investor Day Sep 2026 & Draft Model")

# =============================================================================
# CHART 08: Margin Progression (Gross, GAAP EBIT, Non-GAAP EBIT, GAAP EBITDA)
# =============================================================================
gm = [v*100 for v in get_series(ws_is, 13)]
ebit_m = [v*100 for v in get_series(ws_is, 21)]
ng_ebit_m = [v*100 for v in get_series(ws_is, 43)]
ebitda_m = [v*100 for v in get_series(ws_is, 39)]

fig, ax = plt.subplots(figsize=(8.0, 4.3))
ax.plot(x, gm, color=NAVY, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
ax.plot(x, ebitda_m, color=TEAL, marker="s", lw=2.2, label="GAAP EBITDA Margin (SBC-Inclusive, %)")
ax.plot(x, ng_ebit_m, color=GOLD, marker="^", lw=2.0, ls="--", label="Non-GAAP Operating Margin (FY27 SBC-Incl., %)")
ax.plot(x, ebit_m, color=CORAL, marker="D", lw=2.2, label="GAAP Operating Margin (EBIT, %)")
ax.axvline(2.5, color=GRAY, ls=":", lw=1.0)
for i in [0, 2, 3, 7]:
    ax.text(x[i], gm[i]+1.4, f"{gm[i]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.text(x[i], ebitda_m[i]+1.4, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
    ax.text(x[i], ebit_m[i]-3.2, f"{ebit_m[i]:.1f}%", ha="center", fontsize=7.8, color=CORAL, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(YEARS_ALL, fontsize=9)
ax.set_ylim(15, 90)
ax.set_ylabel("Margin (% of Revenue)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.legend(loc="center left", bbox_to_anchor=(0.01, 0.56), fontsize=8, frameon=True, facecolor="white")
ax.set_title("Profitability Expansion: Gross, GAAP EBIT, Non-GAAP EBIT & GAAP EBITDA Margins (FY24A–FY31E)", fontsize=10.8, fontweight="bold", color=NAVY)
finalize(fig, "chart_08_margin_progression.png", "Intuit FY2026 Form 10-K, Q1 FY27 Earnings Release (SBC-inclusive Non-GAAP basis), and Base Case Model [ASSUMPTION].")
log_chart("chart_08_margin_progression.png", 8, "Margin Progression: Gross, GAAP EBIT, Non-GAAP & EBITDA Margins", "Financial Analysis", "FY26 10-K & Draft Model")

# =============================================================================
# CHART 09: Operating Expense Leverage (% of Revenue)
# =============================================================================
rev_s = get_series(ws_is, 6)
cos_p = [get_series(ws_is, 8)[i]/rev_s[i]*100 for i in range(len(x))]
sm_p = [get_series(ws_is, 14)[i]/rev_s[i]*100 for i in range(len(x))]
rd_p = [get_series(ws_is, 15)[i]/rev_s[i]*100 for i in range(len(x))]
ga_p = [get_series(ws_is, 16)[i]/rev_s[i]*100 for i in range(len(x))]

fig, ax = plt.subplots(figsize=(8.0, 4.2))
ax.plot(x, sm_p, color=NAVY, marker="o", lw=2.2, label="Selling & Marketing (% Rev)")
ax.plot(x, cos_p, color=TEAL, marker="s", lw=2.0, label="Cost of Service Revenue (% Rev)")
ax.plot(x, rd_p, color=GOLD, marker="^", lw=2.0, label="Research & Development (% Rev)")
ax.plot(x, ga_p, color=CORAL, marker="D", lw=2.0, label="General & Administrative (% Rev)")
ax.axvline(2.5, color=GRAY, ls=":", lw=1.0)
for arr, col_c, dy in [(sm_p, NAVY, 0.8), (cos_p, TEAL, 0.8), (rd_p, "#8A5E00", 0.8), (ga_p, CORAL, -1.6)]:
    ax.text(x[0], arr[0]+dy, f"{arr[0]:.1f}%", ha="center", fontsize=7.8, color=col_c, fontweight="bold")
    ax.text(x[-1], arr[-1]+dy, f"{arr[-1]:.1f}%", ha="center", fontsize=7.8, color=col_c, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(YEARS_ALL, fontsize=9)
ax.set_ylim(4, 31)
ax.set_ylabel("% of Consolidated Revenue", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.legend(loc="upper right", fontsize=8, frameon=True, facecolor="white", ncol=2)
ax.set_title("Operating Expense Leverage Trajectory Following Q4 FY26 Cost Reset (FY24A–FY31E)", fontsize=11, fontweight="bold", color=NAVY)
finalize(fig, "chart_09_opex_leverage_profile.png", "Intuit FY2026 Form 10-K, Q1 FY27 10-Q, and Base Case Operating Model [ASSUMPTION].")
log_chart("chart_09_opex_leverage_profile.png", 9, "Operating Expense Leverage (% of Revenue, FY24A–FY31E)", "Projection Assumptions", "FY26 10-K & Draft Model")

# =============================================================================
# CHART 10: FCF, Economic FCF (ex-SBC) & SBC Discipline (% of Revenue)
# =============================================================================
fcf = [v/1000 for v in get_series(ws_cf, 27)]
fcf_ex = [v/1000 for v in get_series(ws_cf, 29)]
sbc_p = [v*100 for v in get_series(ws_is, 41)]

fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
w = 0.36
ax1.bar(x - w/2, fcf, w, color=NAVY, label="Levered Free Cash Flow ($B)")
ax1.bar(x + w/2, fcf_ex, w, color=TEAL, label="Economic FCF Less SBC ($B)")
ax1.annotate("FY26 OBBBA\n+$1.28B Cash Tax\nWindfall", xy=(2 - w/2, fcf[2]), xytext=(0.9, 9.6),
             fontsize=7.5, color=CORAL, fontweight="bold", arrowprops=dict(arrowstyle="->", color=CORAL))
for i in [0, 2, 3, 7]:
    ax1.text(x[i]-w/2, fcf[i]+0.2, f"${fcf[i]:.1f}B", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
    ax1.text(x[i]+w/2, fcf_ex[i]+0.2, f"${fcf_ex[i]:.1f}B", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_ALL, fontsize=9)
ax1.set_ylim(0, 12.5)
ax1.set_ylabel("Free Cash Flow ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, sbc_p, color=CORAL, marker="o", lw=2.2, label="SBC % of Revenue (RHS)")
for i in [0, 2, 3, 7]:
    ax2.text(x[i], sbc_p[i]+0.45, f"{sbc_p[i]:.1f}%", ha="center", fontsize=7.8, color=CORAL, fontweight="bold")
ax2.set_ylim(4, 15)
ax2.set_ylabel("SBC % of Revenue", fontsize=9.5, fontweight="bold", color=CORAL)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1+l2, lb1+lb2, loc="upper left", fontsize=7.8, frameon=True, facecolor="white")
ax1.set_title("Free Cash Flow Quality: Levered FCF, FCF ex-SBC & SBC Discipline (FY24A–FY31E)", fontsize=11, fontweight="bold", color=NAVY)
finalize(fig, "chart_10_sbc_discipline_and_fcf.png", "Intuit FY2026 Form 10-K (OBBBA R&D tax note), Q1 FY27 10-Q, and Base Case Model [ASSUMPTION].")
log_chart("chart_10_sbc_discipline_and_fcf.png", 10, "Levered FCF, FCF ex-SBC & SBC % of Revenue Discipline", "Financial Analysis", "FY26 10-K & Draft Model")

# =============================================================================
# CHART 11: Capital Allocation (Buybacks, Dividends & Diluted Share Count)
# =============================================================================
buyb = [-v/1000 for v in get_series(ws_cf, 34)]
divs = [-v/1000 for v in get_series(ws_cf, 35)]
sh_dil = get_series(ws_is, 31)

fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
ax1.bar(x, buyb, 0.52, color=NAVY, label="Share Repurchases ($B)")
ax1.bar(x, divs, 0.52, bottom=buyb, color=GOLD, label="Cash Dividends Paid ($B)")
ax1.annotate("FY27E Incl. $3.2B\nMailchimp Cash\nProceeds Buyback", xy=(3, buyb[3]+divs[3]), xytext=(3.8, 8.7),
             fontsize=7.5, color=NAVY, fontweight="bold", arrowprops=dict(arrowstyle="->", color=NAVY))
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS_ALL, fontsize=9)
ax1.set_ylim(0, 10.5)
ax1.set_ylabel("Capital Returned ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.spines["top"].set_visible(False)
ax2.plot(x, sh_dil, color=CORAL, marker="o", lw=2.2, label="Weighted-Avg Diluted Shares (M, RHS)")
for i in [0, 2, 3, 7]:
    ax2.text(x[i], sh_dil[i]+3.5, f"{sh_dil[i]:.0f}M", ha="center", fontsize=8, color=CORAL, fontweight="bold")
ax2.set_ylim(195, 305)
ax2.set_ylabel("Diluted Shares Outstanding (M)", fontsize=9.5, fontweight="bold", color=CORAL)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1+l2, lb1+lb2, loc="upper right", fontsize=7.8, frameon=True, facecolor="white")
ax1.set_title("Shareholder Capital Return & Diluted Share Count Reduction (FY24A–FY31E)", fontsize=11.2, fontweight="bold", color=NAVY)
finalize(fig, "chart_11_capital_allocation_returns.png", "Intuit FY2026 Form 10-K, Nov 19, 2026 Mailchimp Sale 8-K, and Base Case Model [ASSUMPTION].")
log_chart("chart_11_capital_allocation_returns.png", 11, "Capital Allocation: Buybacks, Dividends & Share Count", "Financial Analysis", "FY26 10-K & Draft Model")

# =============================================================================
# CHART 12: Balance Sheet Debt Maturity Schedule & Corporate Liquidity (Oct 31, 2026)
# =============================================================================
mat_labels = ["Jul 2027\n(1.35%)", "Sep 2028\n(5.13%)", "Jul 2030\n(1.65%)", "Jun 2031\n(4.95%)", "Sep 2033\n(5.20%)", "Jun 2036\n(5.50%)", "Sep 2053\n(5.50%)", "Secured\nFacilities"]
mat_vals = [500, 750, 500, 750, 1250, 1000, 1250, 970]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.0), gridspec_kw={"width_ratios": [1.8, 1]})
xm = np.arange(len(mat_labels))
cols_m = [CORAL if v == 500 and i == 0 else (GOLD if i == 7 else NAVY) for i, v in enumerate(mat_vals)]
ax1.bar(xm, mat_vals, 0.58, color=cols_m)
for i, v in enumerate(mat_vals):
    ax1.text(xm[i], v + 30, f"${v:,}M", ha="center", fontsize=7.5, fontweight="bold", color=DARK_GRAY)
ax1.set_xticks(xm)
ax1.set_xticklabels(mat_labels, fontsize=7.2)
ax1.set_ylim(0, 1500)
ax1.set_ylabel("Principal Balance ($M)", fontsize=9, fontweight="bold", color=NAVY)
ax1.set_title("Senior Notes & Facilities Maturity Wall ($6,970M)", fontsize=10, fontweight="bold", color=NAVY)

# Right subplot: Liquidity vs Gross Debt (excl. Customer Funds!)
liq_x = [0, 1]
ax2.bar(0, 4.042, 0.45, color=TEAL, label="Corp. Cash ($4.04B)")
ax2.bar(0, 1.279, 0.45, bottom=4.042, color=LIGHT_BLUE, label="Corp. ST Inv ($1.28B)")
ax2.bar(0, 3.200, 0.45, bottom=5.321, color=GOLD, alpha=0.85, label="Pending MC Cash ($3.20B)")
ax2.bar(1, 6.970, 0.45, color=NAVY, label="Gross Debt ($6.97B)")
ax2.text(0, 8.7, "$8.52B\nPro-Forma", ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax2.text(1, 7.2, "$6.97B\nGross Debt", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2.set_xticks(liq_x)
ax2.set_xticklabels(["Corporate\nLiquidity", "Total Gross\nDebt"], fontsize=8.5)
ax2.set_ylim(0, 10.5)
ax2.set_ylabel("$ Billions", fontsize=9, fontweight="bold", color=NAVY)
ax2.set_title("Liquidity vs. Gross Debt\n(Excl. $5.75B Cust. Funds)", fontsize=9.8, fontweight="bold", color=NAVY)
ax2.legend(loc="lower center", bbox_to_anchor=(0.5, -0.34), fontsize=7, ncol=2, frameon=False)
finalize(fig, "chart_12_balance_sheet_debt_maturity.png", "Intuit Q1 FY2027 Form 10-Q Note 6 (Oct 31, 2026) & Nov 19, 2026 Mailchimp Purchase Agreement.")
log_chart("chart_12_balance_sheet_debt_maturity.png", 12, "Debt Maturity Wall & Pro-Forma Corporate Liquidity", "Balance Sheet & Liquidity", "Q1 FY27 10-Q Note 6")

# =============================================================================
# CHART 13: Bear / Base / Bull Scenario Comparison (FY31E Revenue, EBIT Mgn & Target)
# =============================================================================
scen_names = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(20% Prob.)"]
scen_rev31 = [24.48, 29.94, 33.90]
scen_ebit31 = [7.43, 11.07, 14.40]
scen_dcf = [284.90, 428.41, 578.73]
scen_blend = [297.88, 408.48, 523.37]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.1))
xs = np.arange(3)
w = 0.35
ax1.bar(xs - w/2, scen_rev31, w, color=NAVY, label="FY31E Revenue ($B)")
ax1.bar(xs + w/2, scen_ebit31, w, color=TEAL, label="FY31E GAAP EBIT ($B)")
for i in range(3):
    ax1.text(xs[i]-w/2, scen_rev31[i]+0.6, f"${scen_rev31[i]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.text(xs[i]+w/2, scen_ebit31[i]+0.6, f"${scen_ebit31[i]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax1.set_xticks(xs)
ax1.set_xticklabels(scen_names, fontsize=8.5)
ax1.set_ylim(0, 40)
ax1.set_ylabel("$ Billions", fontsize=9, fontweight="bold", color=NAVY)
ax1.set_title("FY2031E Scale: Revenue & GAAP EBIT", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=7.8, frameon=True, facecolor="white")

ax2.bar(xs - w/2, scen_dcf, w, color=BLUE, label="Perpetuity DCF ($/sh)")
ax2.bar(xs + w/2, scen_blend, w, color=GOLD, label="Blended Target ($/sh)")
ax2.axhline(271.94, color=RED, ls="--", lw=1.4, label="Current Price ($271.94)")
for i in range(3):
    ax2.text(xs[i]-w/2, scen_dcf[i]+10, f"${scen_dcf[i]:.0f}", ha="center", fontsize=8, fontweight="bold", color=BLUE)
    ax2.text(xs[i]+w/2, scen_blend[i]+10, f"${scen_blend[i]:.0f}", ha="center", fontsize=8, fontweight="bold", color="#8A5E00")
ax2.set_xticks(xs)
ax2.set_xticklabels(scen_names, fontsize=8.5)
ax2.set_ylim(0, 680)
ax2.set_ylabel("Implied Value ($ / Share)", fontsize=9, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.set_title("Implied Share Price Across Scenarios", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=7.5, frameon=True, facecolor="white")
finalize(fig, "chart_13_scenario_comparison_rev_ebit.png", "Internal draft 3-statement & DCF model (Scenarios tab — Case 1 Bear, Case 2 Base, Case 3 Bull) [ASSUMPTION].")
log_chart("chart_13_scenario_comparison_rev_ebit.png", 13, "Bear / Base / Bull Scenario Output & Valuation Comparison", "Scenario Analysis", "Draft Model Scenarios Tab")

# =============================================================================
# CHART 14: Peer Benchmarking Scatter — NTM EV/EBITDA vs. LTM EBITDA Margin
# =============================================================================
p_tickers, p_ebitda_m, p_ev_eb, p_fpe, p_growth = [], [], [], [], []
for r in range(6, 14):
    p_tickers.append(ws_comp.cell(r, 2).value)
    p_growth.append(float(ws_comp.cell(r, 10).value) * 100)
    p_ebitda_m.append(float(ws_comp.cell(r, 13).value) * 100)
    p_ev_eb.append(float(ws_comp.cell(r, 16).value))
    p_fpe.append(float(ws_comp.cell(r, 17).value))

intu_gm = float(ws_comp.cell(20, 13).value) * 100
intu_eveb = float(ws_comp.cell(20, 16).value)
intu_fpe = float(ws_comp.cell(20, 17).value)

fig, ax = plt.subplots(figsize=(8.0, 4.3))
ax.scatter(p_ebitda_m, p_ev_eb, s=90, color=BLUE, alpha=0.8, edgecolors=NAVY, lw=1.2, label="Peer Group (8 Public Comps)")
ax.scatter([intu_gm], [intu_eveb], s=180, color=CORAL, marker="*", edgecolors="black", lw=1.0, zorder=5, label=f"Intuit (INTU): {intu_gm:.1f}% Mgn, {intu_eveb:.1f}x")
for i, tk in enumerate(p_tickers):
    dx, dy = (1.0, 0.8) if tk not in ("ORCL", "HRB") else (1.0, -1.5)
    ax.annotate(f"{tk} ({p_ev_eb[i]:.1f}x)", (p_ebitda_m[i], p_ev_eb[i]), xytext=(p_ebitda_m[i]+dx, p_ev_eb[i]+dy), fontsize=8, color=DARK_GRAY)
ax.annotate(f"INTU ({intu_eveb:.1f}x)\nDeep Discount to Quality", (intu_gm, intu_eveb), xytext=(intu_gm-11, intu_eveb-5.5),
            fontsize=8.2, fontweight="bold", color=CORAL, arrowprops=dict(arrowstyle="->", color=CORAL))
ax.axhline(float(ws_comp["P16"].value), color=GRAY, ls="--", lw=1.0, label=f"Peer Median EV/EBITDA ({float(ws_comp['P16'].value):.1f}x)")
ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylabel("NTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_xlim(0, 56)
ax.set_ylim(2, 41)
ax.legend(loc="upper right", fontsize=8, frameon=True, facecolor="white")
ax.set_title("Peer Valuation vs. Profitability: NTM EV/EBITDA vs. EBITDA Margin (As of Nov 27, 2026)", fontsize=11, fontweight="bold", color=NAVY)
finalize(fig, "chart_14_peer_comps_ev_ebitda_vs_growth.png", "Yahoo Finance market data (Nov 27, 2026) and Intuit Comparable Companies tab.")
log_chart("chart_14_peer_comps_ev_ebitda_vs_growth.png", 14, "Peer Comps Scatter: NTM EV/EBITDA vs. EBITDA Margin", "Valuation — Comps", "Yahoo Finance & Comps Tab")

# =============================================================================
# CHART 15: Peer Comparison Bar — Forward P/E Across Comps vs. INTU
# =============================================================================
all_tk = p_tickers + ["INTU"]
all_pe = p_fpe + [intu_fpe]
order = np.argsort(all_pe)[::-1]
stk = [all_tk[i] for i in order]
spe = [all_pe[i] for i in order]
scol = [CORAL if t == "INTU" else NAVY for t in stk]

fig, ax = plt.subplots(figsize=(8.0, 4.1))
xp = np.arange(len(stk))
ax.bar(xp, spe, 0.56, color=scol)
med_pe = float(ws_comp["Q16"].value)
ax.axhline(med_pe, color=GOLD, ls="--", lw=1.6, label=f"Peer Median Forward P/E ({med_pe:.1f}x)")
for i, v in enumerate(spe):
    ax.text(xp[i], v + 0.45, f"{v:.1f}x", ha="center", fontsize=8.5, fontweight="bold", color=CORAL if stk[i]=="INTU" else NAVY)
ax.set_xticks(xp)
ax.set_xticklabels(stk, fontsize=9, fontweight="bold")
ax.set_ylim(0, 27.5)
ax.set_ylabel("Forward P/E Multiple (x)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
ax.set_title("Forward P/E Multiple Comparison: INTU (SBC-Inclusive) vs. Public Peers", fontsize=11.2, fontweight="bold", color=NAVY)
finalize(fig, "chart_15_peer_comps_forward_pe_margins.png", "Yahoo Finance consensus forward P/E (Nov 27, 2026); INTU shown on FY27E SBC-inclusive Non-GAAP EPS ($22.12).")
log_chart("chart_15_peer_comps_forward_pe_margins.png", 15, "Forward P/E Multiple Comparison Across Public Peers", "Valuation — Comps", "Yahoo Finance & Comps Tab")

# =============================================================================
# CHART 16: DCF Enterprise-to-Equity Value Waterfall Bridge ($B)
# =============================================================================
pv_ufcf = float(ws_dcf["B46"].value) / 1000
pv_tv = float(ws_dcf["B49"].value) / 1000
ev_val = float(ws_dcf["B50"].value) / 1000
debt_v = float(ws_dcf["B52"].value) / 1000
cash_v = float(ws_dcf["B55"].value) / 1000
inv_mc = float(ws_dcf["B56"].value) / 1000
eq_val = float(ws_dcf["B57"].value) / 1000

labels_w = ["PV Explicit\nUFCFs (5Y)", "PV Terminal\nValue (g=2.5%)", "Implied\nEnterprise Val.", "Less:\nGross Debt", "Plus: Corp.\nCash & ST Inv", "Plus: LT Inv &\nMailchimp Net", "Implied\nEquity Value"]
vals_w = [pv_ufcf, pv_tv, ev_val, debt_v, cash_v, inv_mc, eq_val]
bottoms = [0, pv_ufcf, 0, ev_val + debt_v, ev_val + debt_v, ev_val + debt_v + cash_v, 0]
heights = [pv_ufcf, pv_tv, ev_val, abs(debt_v), cash_v, inv_mc, eq_val]
colors_w = [BLUE, LIGHT_BLUE, NAVY, RED, TEAL, GOLD, GREEN]

fig, ax = plt.subplots(figsize=(8.2, 4.3))
xw = np.arange(len(labels_w))
ax.bar(xw, heights, 0.56, bottom=bottoms, color=colors_w, edgecolor="white", lw=0.8)
for i in range(len(labels_w)):
    top_y = bottoms[i] + heights[i]
    sign = "-" if vals_w[i] < 0 else ("+" if i in (4, 5) else "")
    ax.text(xw[i], top_y + 2.5, f"{sign}${abs(vals_w[i]):.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=DARK_GRAY)
ax.text(6, eq_val/2, f"$428.41/sh\n(276.2M sh)", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
ax.set_xticks(xw)
ax.set_xticklabels(labels_w, fontsize=8)
ax.set_ylim(0, 140)
ax.set_ylabel("Valuation ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_title("Base Case DCF Enterprise-to-Equity Valuation Bridge (WACC 9.46%, g 2.50%)", fontsize=11.2, fontweight="bold", color=NAVY)
finalize(fig, "chart_16_dcf_ufcf_pv_bridge.png", "Intuit Base Case DCF tab (INTU_Financial_Model_2026-11-28.xlsx); excludes $5.75B pass-through customer funds.")
log_chart("chart_16_dcf_ufcf_pv_bridge.png", 16, "DCF Enterprise-to-Equity Valuation Bridge", "Valuation — DCF", "Draft DCF Model")

# =============================================================================
# CHART 28 (PRIORITY): DCF Sensitivity 2-Way Heatmap (WACC x Terminal g)
# =============================================================================
g_hdrs = [f"{float(ws_dcf.cell(66, c).value)*100:.2f}%" for c in range(2, 7)]
w_hdrs = [f"{float(ws_dcf.cell(r, 1).value)*100:.2f}%" for r in range(67, 72)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(67, 72)])
df_hm = pd.DataFrame(mat, index=w_hdrs, columns=g_hdrs)

fig, ax = plt.subplots(figsize=(7.8, 4.4))
ax.grid(False)
sns.heatmap(
    df_hm, annot=True, fmt=".2f", cmap="YlGnBu", cbar_kws={"label": "Implied Share Price ($)"},
    linewidths=1.0, linecolor="white", ax=ax, annot_kws={"size": 9.5, "weight": "bold"}
)
ax.grid(False)
# Prefix $ on all heatmap text labels and highlight center cell (2, 2)!
for txt in ax.texts:
    txt.set_text("$" + txt.get_text())
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=CORAL, lw=2.8))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
ax.set_title("DCF Implied Share Price Sensitivity: WACC vs. Terminal Growth Rate (Base = $428.41)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
finalize(fig, "chart_28_dcf_sensitivity_heatmap.png", "Intuit Base Case DCF live SUMPRODUCT sensitivity grid (INTU_Financial_Model_2026-11-28.xlsx); center cell = $428.41.")
log_chart("chart_28_dcf_sensitivity_heatmap.png", 17, "DCF 2-Way Sensitivity Heatmap (WACC vs. Terminal Growth)", "Valuation — DCF", "Draft DCF Model")

# =============================================================================
# CHART 32 (PRIORITY): Valuation Football Field Horizontal Bar Chart
# =============================================================================
ff_labels = [
    "DCF — Perpetuity Growth\n(40% Weight | ±50bps)",
    "DCF — Exit EV/EBITDA\n(20% Weight | 12x–14x)",
    "Trading Comps — NTM EV/EBITDA\n(20% Weight | 11.5x–15.5x)",
    "Trading Comps — Forward P/E\n(20% Weight | 12.5x–18.0x)",
    "Trading Comps — NTM EV/Rev\n(0% Memo | 3.5x–5.5x)",
    "52-Week Trading Range\n(Market Reference)",
]
ff_rows = [6, 7, 8, 9, 10, 11]
ff_lo = [float(ws_val.cell(r, 2).value) for r in ff_rows]
ff_mid = [float(ws_val.cell(r, 3).value) for r in ff_rows]
ff_hi = [float(ws_val.cell(r, 4).value) for r in ff_rows]
curr_px = float(ws_dcf["C8"].value)
tgt_px = float(ws_val["C16"].value)

fig, ax = plt.subplots(figsize=(8.2, 4.6))
yff = np.arange(len(ff_labels))[::-1]
bar_cols = [NAVY, BLUE, TEAL, GOLD, "#8FAADC", LIGHT_GRAY]
for idx, (y_pos, lo, mid, hi, col_b) in enumerate(zip(yff, ff_lo, ff_mid, ff_hi, bar_cols)):
    ax.barh(y_pos, hi - lo, left=lo, height=0.48, color=col_b, alpha=0.88, edgecolor=DARK_GRAY, lw=0.7)
    ax.plot(mid, y_pos, "o", color="white", markeredgecolor="black", ms=6.5, zorder=4)
    ax.text(lo - 8, y_pos, f"${lo:.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color=DARK_GRAY)
    ax.text(hi + 8, y_pos, f"${hi:.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color=DARK_GRAY)
    if idx < 5:
        ax.text(mid, y_pos + 0.31, f"Mid: ${mid:.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)

ax.axvline(curr_px, color=RED, ls="--", lw=1.8, label=f"Current Price: ${curr_px:.2f} (Nov 27, 2026)")
ax.axvline(tgt_px, color=GREEN, ls="-", lw=2.0, label=f"12M Blended Target Price: ${tgt_px:.0f} (+50.0% / BUY)")
ax.set_yticks(yff)
ax.set_yticklabels(ff_labels, fontsize=8.3)
ax.set_xlim(185, 745)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Share Price ($ USD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, fontsize=8.2, frameon=True, facecolor="white", framealpha=0.95)
ax.set_title("Intuit Inc. (INTU) — Valuation Football Field Summary ($ / Share)", fontsize=11.5, fontweight="bold", color=NAVY, pad=28)
finalize(fig, "chart_32_valuation_football_field.png", "Intuit Valuation Summary tab (INTU_Financial_Model_2026-11-28.xlsx) & Yahoo Finance 52-week range.")
log_chart("chart_32_valuation_football_field.png", 18, "Valuation Football Field Summary", "Valuation Summary", "Draft Valuation Model")

# Write chart_index.txt
idx_lines = [
    "INTUIT INC. (NASDAQ: INTU) — CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 95,
    f"Total Charts Generated: {len(chart_log)}",
    "",
]
for fnum, fname, title, sec, src in chart_log:
    idx_lines.append(f"Figure {fnum:02d} | {fname} | {title} | Section: {sec} | Source: {src}")

idx_lines += [
    "",
    "DISCLOSURE-DRIVEN OMISSIONS (No-Fabrication Compliance):",
    "- Customer cohort / Net Dollar Retention (NDR) chart omitted: Intuit does not disclose consolidated cohort retention or NDR in SEC filings.",
    "- Private funding rounds chart omitted: Intuit has been publicly listed on NASDAQ since March 1993.",
    "- Country-level geographic sub-chart omitted: FY2026 Form 10-K Note 14 discloses only United States (~92%) vs. International (~8%) revenue split.",
]
(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
print(f"Generated {len(chart_log)} charts in {CHART_DIR} and wrote chart_index.txt")
