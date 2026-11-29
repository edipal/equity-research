#!/usr/bin/env python3
"""
Veeva Systems Inc. (NYSE: VEEV) — Task 4 Publication-Grade Chart Generator (18 Charts @ 300 DPI)
Reads cached values directly from recalculated VEEV_Financial_Model_2026-11-28.xlsx and verified market CSVs.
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

BASE_DIR   = Path("/home/antigravity/edipal/equity-research/research/companies/VEEV")
MODEL_PATH = BASE_DIR / "models" / "VEEV_Financial_Model_2026-11-28.xlsx"
DATA_DIR   = BASE_DIR / "data"
CHART_DIR  = BASE_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.rcParams.update({
    "text.parse_math": False,
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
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
    "savefig.pad_inches": 0.15,
})

NAVY   = "#1F4E79"
BLUE   = "#2E75B6"
LBLUE  = "#7BAFD4"
TEAL   = "#1F8A70"
AMBER  = "#D97706"
RED    = "#C0392B"
SLATE  = "#5C6F84"
GREY   = "#A6A6A6"
PALE   = "#EDF2F8"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

# Full fiscal years (exclude LTM stub Col 6 for clean annual time series: B,C,D,E = FY23A-26A; G,H,I,J,K = FY27E-31E)
ANN_COLS = [2, 3, 4, 5, 7, 8, 9, 10, 11]
ANN_LBLS = ["FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def get_row(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def finish_chart(fig, fname, title, subtitle, source):
    fig.suptitle(title, fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left", y=0.99)
    if subtitle:
        fig.text(0.02, 0.935, subtitle, fontsize=9.0, color="#4A4A4A", ha="left")
    fig.text(0.02, -0.02, f"Source: {source}", fontsize=7.5, style="italic", color="#666666", ha="left")
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight")
    plt.close(fig)
    print(f"Generated {fname}")
    return out

index_entries = []

# ==============================================================================
# CHART 01: Stock Price Performance (24M vs S&P 500 & IGV)
# ==============================================================================
df_v = pd.read_csv(DATA_DIR / "yf_veev_hist.csv", index_col=0)
df_s = pd.read_csv(DATA_DIR / "yf_GSPC_hist.csv", index_col=0)
df_i = pd.read_csv(DATA_DIR / "yf_IGV_hist.csv", index_col=0)
for d in (df_v, df_s, df_i):
    d.index = pd.to_datetime(d.index, utc=True).tz_convert(None)

cutoff = df_v.index[-1] - pd.Timedelta(days=730)
df_v2 = df_v.loc[df_v.index >= cutoff, "Close"]
df_s2 = df_s.loc[df_s.index >= cutoff, "Close"].reindex(df_v2.index).ffill()
df_i2 = df_i.loc[df_i.index >= cutoff, "Close"].reindex(df_v2.index).ffill()

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.2), gridspec_kw={"height_ratios": [1.5, 1]}, sharex=True)
fig.subplots_adjust(top=0.86, hspace=0.14)

ax1.plot(df_v2.index, df_v2.values, color=NAVY, lw=2.0, label=f"VEEV Close (${df_v2.iloc[-1]:.2f})")
ax1.axhline(249.00, color=AMBER, ls="--", lw=1.4, label="12M Target Price ($249.00 | HOLD)")
ax1.fill_between(df_v2.index, df_v2.values, df_v2.min()*0.95, color=LBLUE, alpha=0.16)
ax1.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
ax1.set_ylim(130, 355)
# Annotate 52W High/Low
last1y = df_v2.loc[df_v2.index >= df_v2.index[-1] - pd.Timedelta(days=365)]
hi_dt, hi_val = last1y.idxmax(), last1y.max()
lo_dt, lo_val = last1y.idxmin(), last1y.min()
ax1.annotate(f"52W High: ${hi_val:.2f}", xy=(hi_dt, hi_val), xytext=(hi_dt - pd.Timedelta(days=150), hi_val + 14),
             fontsize=8, fontweight="bold", color=TEAL, arrowprops=dict(arrowstyle="->", color=TEAL, lw=1))
ax1.annotate(f"52W Low: ${lo_val:.2f}", xy=(lo_dt, lo_val), xytext=(lo_dt + pd.Timedelta(days=35), lo_val - 12),
             fontsize=8, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1))

# Bottom panel: Indexed relative performance (Base = 100)
ax2.plot(df_v2.index, df_v2 / df_v2.iloc[0] * 100, color=NAVY, lw=1.8, label=f"VEEV ({(df_v2.iloc[-1]/df_v2.iloc[0]-1)*100:+.1f}%)")
ax2.plot(df_s2.index, df_s2 / df_s2.iloc[0] * 100, color=TEAL, lw=1.5, ls="--", label=f"S&P 500 ({(df_s2.iloc[-1]/df_s2.iloc[0]-1)*100:+.1f}%)")
ax2.plot(df_i2.index, df_i2 / df_i2.iloc[0] * 100, color=SLATE, lw=1.4, ls=":", label=f"IGV Software ETF ({(df_i2.iloc[-1]/df_i2.iloc[0]-1)*100:+.1f}%)")
ax2.axhline(100, color="#999999", lw=0.7)
ax2.set_ylabel("Indexed (24M = 100)", fontsize=9, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=8, ncol=3, frameon=True, facecolor="white")
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))

finish_chart(fig, "chart_01_stock_price_performance.png",
             "Veeva Systems (VEEV) — 24-Month Stock Price & Relative Performance",
             "NYSE Closing Price vs. $249.00 Target Price (Top) and Indexed Relative Performance vs. S&P 500 & IGV (Bottom)",
             "Yahoo Finance / NYSE market data through Nov 27, 2026; internal draft valuation model.")
index_entries.append(("chart_01_stock_price_performance.png", "Figure 1", "VEEV 24-Month Stock Price & Relative Performance vs. S&P 500 and IGV", "Page 1 Summary"))

# ==============================================================================
# CHART 02: Total Revenue & YoY Growth (FY23A-FY31E)
# ==============================================================================
revs = get_row(ws_is, 7)
rev_g = [None] + [(revs[i]/revs[i-1]-1)*100 for i in range(1, len(revs))]

fig, ax1 = plt.subplots(figsize=(8.0, 4.4))
fig.subplots_adjust(top=0.85)
x = np.arange(len(ANN_LBLS))
colors = [NAVY]*4 + [BLUE]*5
bars = ax1.bar(x, revs, width=0.58, color=colors, edgecolor="white", zorder=3)
ax1.axvspan(3.5, 8.6, color=PALE, alpha=0.65, zorder=0)
ax1.axhline(6000, color=TEAL, ls="--", lw=1.2, label="Mgmt 2030 Run-Rate Goal ($6.0B)")
for i, b in enumerate(bars):
    ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 90, f"${revs[i]:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY if i<4 else BLUE)

ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x[1:], rev_g[1:], color=AMBER, marker="o", lw=2.2, markersize=5.5, label="YoY Revenue Growth (%)")
for i in range(1, len(x)):
    ax2.text(x[i], rev_g[i] + 0.9, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=AMBER)

ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax1.set_ylabel("Total Revenue ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_ylim(0, 7200); ax2.set_ylim(0, 24)
ax1.text(6.0, 6650, "Base Case Forecast [ASSUMPTION]\n5Y CAGR (FY26A–FY31E): 13.3%", ha="center", fontsize=8.5, fontweight="bold", color=BLUE, bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=LBLUE))
l1, lab1 = ax1.get_legend_handles_labels()
l2, lab2 = ax2.get_legend_handles_labels()
ax1.legend(l1+l2, lab1+lab2, loc="upper left", fontsize=8.2, frameon=True)

finish_chart(fig, "chart_02_revenue_and_growth.png",
             "Veeva Systems — Total Revenue & YoY Growth Trajectory (FY23A–FY31E)",
             "Reaccelerating to 16.0% in FY27E before compounding to ~$6.0B by FY31E (Calendar 2030 Goal)",
             "Veeva FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q; Base Case projections [ASSUMPTION].")
index_entries.append(("chart_02_revenue_and_growth.png", "Figure 2", "Total Revenue & YoY Growth Trajectory (FY23A–FY31E)", "Financial Performance"))

# ==============================================================================
# CHART 03 (PRIORITY): Revenue by Product Area (Stacked Area)
# ==============================================================================
sub_c = get_row(ws_rev, 6)
sub_r = get_row(ws_rev, 8)
ps_c  = get_row(ws_rev, 13)
ps_r  = get_row(ws_rev, 15)

fig, ax = plt.subplots(figsize=(8.0, 4.4))
fig.subplots_adjust(top=0.85)
ax.stackplot(x, sub_r, sub_c, ps_r, ps_c,
             labels=["Subscription — R&D & Quality", "Subscription — Commercial", "Prof. Services — R&D & Quality", "Prof. Services — Commercial"],
             colors=[NAVY, BLUE, TEAL, LBLUE], alpha=0.90)
ax.axvline(3.0, color="#333333", ls="--", lw=1.1)
ax.text(3.08, 5600, "Forecast →\n[ASSUMPTION]", fontsize=8.2, fontweight="bold", color="#333333", va="top")
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax.set_ylabel("Revenue ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, 6600)
ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
# End-point label
ax.annotate(f"FY31E Total: ${revs[-1]:,.0f}M\nR&D+Qual Sub: {sub_r[-1]/revs[-1]*100:.1f}%",
            xy=(8, revs[-1]), xytext=(6.2, 5850), fontsize=8.2, fontweight="bold", color=NAVY,
            arrowprops=dict(arrowstyle="->", color=NAVY))

finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
             "Revenue by Product Area & Delivery Model (FY23A–FY31E)",
             "R&D & Quality Subscriptions expand from 36.5% of total revenue (FY23A) to 52.7% (FY31E)",
             "Veeva FY24 & FY26 Form 10-K (Note 15), Q2 FY27 Form 10-Q; Base Case projections [ASSUMPTION].")
index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3", "Revenue by Product Area & Delivery Model (Stacked Area, FY23A–FY31E)", "Core Priority / Revenue Model"))

# ==============================================================================
# CHART 04 (PRIORITY): Revenue by Geography (Stacked Bar)
# ==============================================================================
g_na = get_row(ws_rev, 26)
g_eu = get_row(ws_rev, 27)
g_ap = get_row(ws_rev, 28)
g_ot = get_row(ws_rev, 29)

fig, ax = plt.subplots(figsize=(8.0, 4.4))
fig.subplots_adjust(top=0.85)
b1 = ax.bar(x, g_na, width=0.58, color=NAVY, label="North America")
b2 = ax.bar(x, g_eu, width=0.58, bottom=g_na, color=BLUE, label="Europe")
b3 = ax.bar(x, g_ap, width=0.58, bottom=np.array(g_na)+np.array(g_eu), color=TEAL, label="Asia Pacific")
b4 = ax.bar(x, g_ot, width=0.58, bottom=np.array(g_na)+np.array(g_eu)+np.array(g_ap), color=LBLUE, label="Other International")
ax.axvspan(3.5, 8.6, color=PALE, alpha=0.5, zorder=0)
for i in range(len(x)):
    ax.text(x[i], revs[i] + 85, f"${revs[i]:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(x[i], g_na[i]/2, f"{g_na[i]/revs[i]*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.text(x[i], g_na[i]+g_eu[i]/2, f"{g_eu[i]/revs[i]*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")

ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax.set_ylabel("Revenue ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, 6800)
ax.legend(loc="upper left", ncol=2, fontsize=8.2, frameon=True, facecolor="white")

finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png",
             "Revenue by Geographic Region (FY23A–FY31E)",
             "North America (~59%) and Europe (~30%, +22% YoY in H1 FY27) anchor global biopharma footprint",
             "Veeva FY24 & FY26 Form 10-K (Note 15), Q2 FY27 Form 10-Q (Note 14); Base Case [ASSUMPTION].")
index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4", "Revenue by Geographic Region (Stacked Bar, FY23A–FY31E)", "Core Priority / Revenue Model"))

# ==============================================================================
# CHART 05: R&D & Quality vs Commercial Subscription Crossover
# ==============================================================================
fig, ax = plt.subplots(figsize=(7.8, 4.2))
fig.subplots_adjust(top=0.85)
ax.plot(x, sub_r, color=NAVY, marker="o", lw=2.4, label="R&D & Quality Subscription ($M)")
ax.plot(x, sub_c, color=TEAL, marker="s", lw=2.4, label="Commercial Subscription ($M)")
ax.axvspan(3.5, 8.6, color=PALE, alpha=0.6, zorder=0)
ax.annotate("FY25 Crossover:\nR&D > Commercial", xy=(2, sub_r[2]), xytext=(0.4, 1750),
            fontsize=8.2, fontweight="bold", color=NAVY, arrowprops=dict(arrowstyle="->", color=NAVY))
for i in [0, 3, 4, 8]:
    ax.text(x[i], sub_r[i] + 95, f"${sub_r[i]:,.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(x[i], sub_c[i] - 180, f"${sub_c[i]:,.0f}", ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax.set_ylabel("Subscription Revenue ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, 3600)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)

finish_chart(fig, "chart_05_subscription_crossover.png",
             "Strategic Growth Mix Shift: R&D & Quality vs. Commercial Subscriptions",
             "R&D & Quality surpassed Commercial in FY25A and widens its lead through FY31E (+16.5% 5Y CAGR vs. +10.2%)",
             "Veeva FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q; Base Case projections [ASSUMPTION].")
index_entries.append(("chart_05_subscription_crossover.png", "Figure 5", "R&D & Quality vs. Commercial Subscription Crossover (FY23A–FY31E)", "Company 101 / Growth Drivers"))

# ==============================================================================
# CHART 06: Expanded $30B TAM & Penetration Bridge (Nov 2026 Investor Day)
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.0), gridspec_kw={"width_ratios": [1.15, 1]})
fig.subplots_adjust(top=0.84, wspace=0.28)

tam_cats = ["R&D & Quality\nCloud", "Commercial &\nData Cloud", "Vault AI & Falcon\n(Agentic Labor)"]
tam_vals = [14.0, 10.0, 6.0] # $30B total per Nov 2026 Investor Day; segment split [ASSUMPTION]
b = ax1.barh(tam_cats[::-1], tam_vals[::-1], color=[AMBER, BLUE, NAVY], height=0.55)
for rect, v in zip(b, tam_vals[::-1]):
    ax1.text(v + 0.35, rect.get_y() + rect.get_height()/2, f"${v:.1f}B ({v/30*100:.0f}%)", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.set_xlim(0, 19.5); ax1.set_xlabel("Estimated TAM ($B) [ASSUMPTION Split]", fontsize=8.5, fontweight="bold")
ax1.set_title("$30B+ Total Addressable Market", fontsize=10, fontweight="bold", color=NAVY)

pen_lbls = ["FY23A\n($2.16B)", "FY26A\n($3.20B)", "LTM Q2'27\n($3.46B)", "FY31E Base\n($5.97B)"]
pen_vals = [2.155/30*100, 3.195/30*100, 3.458/30*100, 5.973/30*100]
b2 = ax2.bar(pen_lbls, pen_vals, color=[SLATE, BLUE, TEAL, NAVY], width=0.55)
for rect, v in zip(b2, pen_vals):
    ax2.text(rect.get_x()+rect.get_width()/2, v + 0.6, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.set_ylim(0, 26); ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("Implied Share of $30B TAM (%)", fontsize=8.5, fontweight="bold")
ax2.set_title("Penetration Runway to 2030 Goal", fontsize=10, fontweight="bold", color=NAVY)

finish_chart(fig, "chart_06_tam_and_penetration.png",
             "Veeva Expanded $30B+ TAM & Implied Market Penetration Runway",
             "Reaching management's $6.0B 2030 goal implies only ~20% penetration of the expanded $30B TAM",
             "Veeva 2026 Investor Day (Nov 5, 2026) $30B TAM disclosure; sub-segment split & FY31E [ASSUMPTION].")
index_entries.append(("chart_06_tam_and_penetration.png", "Figure 6", "Expanded $30B+ TAM & Implied Penetration Runway", "Market Opportunity"))

# ==============================================================================
# CHART 07: Top-20 Biopharma CRM Scorecard (Vault CRM vs Salesforce)
# ==============================================================================
fig, ax = plt.subplots(figsize=(7.6, 3.8))
fig.subplots_adjust(top=0.83)
cats = ["Veeva Vault CRM\n(Committed Global)", "Salesforce Agentforce\nLife Sciences (Est.)", "Undecided / Other\n(Est.)"]
vals = [14, 5, 1] # Verified 14 of Top 20 committed to Vault CRM (Sept 23, 2026 release); Salesforce ~5-6 [ASSUMPTION]
cols = [NAVY, RED, GREY]
bars = ax.barh(cats[::-1], vals[::-1], color=cols[::-1], height=0.52)
for rect, v in zip(bars, vals[::-1]):
    ax.text(v + 0.25, rect.get_y()+rect.get_height()/2, f"{v} of Top 20 ({v/20*100:.0f}%)", va="center", fontsize=9, fontweight="bold", color="#222222")
ax.set_xlim(0, 18.5)
ax.set_xlabel("Number of Top 20 Global Biopharmaceutical Enterprises", fontsize=9, fontweight="bold", color=NAVY)
ax.text(9.8, 0.08, "Named Vault CRM Wins: Eli Lilly, Amgen,\nBiogen, Regeneron, UCB (+190 live total)\nNamed SFDC Logos: Takeda, Pfizer,\nNovartis, AstraZeneca, AbbVie",
        fontsize=7.8, bbox=dict(boxstyle="round,pad=0.4", fc=PALE, ec=LBLUE))

finish_chart(fig, "chart_07_vault_crm_vs_salesforce.png",
             "Top-20 Global Biopharma CRM Competitive Scorecard (As of Nov 2026)",
             "Veeva retains commanding ~70% top-20 share (14/20 committed) while legacy monopoly evolves into active duopoly",
             "Veeva Press Releases (Sept 23 & Nov 4, 2026); Salesforce Newsroom (May 19, 2026); competitor split [ASSUMPTION].")
index_entries.append(("chart_07_vault_crm_vs_salesforce.png", "Figure 7", "Top-20 Global Biopharma CRM Competitive Scorecard (Vault CRM vs. Salesforce)", "Competitive Landscape"))

# ==============================================================================
# CHART 10: Gross Margin Expansion (Consolidated, Subscription, Prof Services)
# ==============================================================================
gm_tot = [v*100 for v in get_row(ws_is, 13)]
gm_sub = [v*100 for v in get_row(ws_is, 14)]
gm_ps  = [v*100 for v in get_row(ws_is, 15)]

fig, ax = plt.subplots(figsize=(7.8, 4.2))
fig.subplots_adjust(top=0.85)
ax.plot(x, gm_sub, color=NAVY, marker="o", lw=2.2, label="Subscription GAAP GM (%)")
ax.plot(x, gm_tot, color=BLUE, marker="s", lw=2.4, label="Consolidated GAAP GM (%)")
ax.plot(x, gm_ps,  color=TEAL, marker="^", lw=2.0, label="Professional Services GAAP GM (%)")
ax.axvspan(3.5, 8.6, color=PALE, alpha=0.6, zorder=0)
for i in [0, 3, 4, 8]:
    ax.text(x[i], gm_sub[i]+1.8, f"{gm_sub[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(x[i], gm_tot[i]-4.5, f"{gm_tot[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=BLUE)
    ax.text(x[i], gm_ps[i]+2.2,  f"{gm_ps[i]:.1f}%",  ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax.set_ylabel("GAAP Gross Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(0, 100)
ax.legend(loc="center left", fontsize=8.3, frameon=True)

finish_chart(fig, "chart_10_gross_margin_expansion.png",
             "GAAP Gross Margin Expansion Across Revenue Streams (FY23A–FY31E)",
             "+380 bps consolidated expansion (75.5% to 79.3%) driven by Vault CRM shedding Salesforce platform fees",
             "Veeva FY24 & FY26 Form 10-K; Base Case model projections [ASSUMPTION].")
index_entries.append(("chart_10_gross_margin_expansion.png", "Figure 8", "GAAP Gross Margin Expansion Across Revenue Streams (FY23A–FY31E)", "Financial Performance"))

# ==============================================================================
# CHART 11: Operating Expense Leverage & SBC Intensity (% of Revenue)
# ==============================================================================
rd_p  = [v*100 for v in get_row(ws_is, 20)]
sm_p  = [v*100 for v in get_row(ws_is, 21)]
ga_p  = [v*100 for v in get_row(ws_is, 22)]
sbc_p = [v*100 for v in get_row(ws_is, 41)]

fig, ax = plt.subplots(figsize=(7.8, 4.2))
fig.subplots_adjust(top=0.85)
ax.plot(x, rd_p,  color=NAVY, marker="o", lw=2.2, label="R&D % of Revenue (GAAP)")
ax.plot(x, sbc_p, color=RED,  marker="d", lw=1.8, ls="--", label="Memo: Total SBC % of Revenue")
ax.plot(x, sm_p,  color=TEAL, marker="s", lw=2.2, label="S&M % of Revenue (GAAP)")
ax.plot(x, ga_p,  color=AMBER,marker="^", lw=2.0, label="G&A % of Revenue (GAAP)")
ax.axvspan(3.5, 8.6, color=PALE, alpha=0.6, zorder=0)
for i in [0, 3, 8]:
    ax.text(x[i], rd_p[i]+0.7, f"{rd_p[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(x[i], sm_p[i]-1.6, f"{sm_p[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax.text(x[i], ga_p[i]-1.5, f"{ga_p[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=AMBER)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax.set_ylabel("% of Total Revenue", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(5, 31)
ax.legend(loc="upper right", ncol=2, fontsize=8, frameon=True)

finish_chart(fig, "chart_11_opex_and_operating_leverage.png",
             "Operating Expense Ratio & Stock-Based Compensation Discipline (FY23A–FY31E)",
             "Reference-selling moat keeps S&M near ~12%–13% while IQVIA legal wind-down & scale drive G&A leverage",
             "Veeva FY24 & FY26 Form 10-K; Base Case projections [ASSUMPTION].")
index_entries.append(("chart_11_opex_and_operating_leverage.png", "Figure 9", "Operating Expense Ratio & SBC Discipline (FY23A–FY31E)", "Financial Performance"))

# ==============================================================================
# CHART 12: GAAP vs Non-GAAP Operating Margin Reconciliation
# ==============================================================================
gaap_ebit_m = [v*100 for v in get_row(ws_is, 24)]
ng_ebit_m   = [v*100 for v in get_row(ws_is, 44)]
gaap_ebda_m = [v*100 for v in get_row(ws_is, 39)]

fig, ax = plt.subplots(figsize=(7.8, 4.2))
fig.subplots_adjust(top=0.85)
w = 0.36
ax.bar(x - w/2, gaap_ebit_m, width=w, color=NAVY, label="GAAP Operating Margin (SBC Expensed)")
ax.bar(x + w/2, ng_ebit_m,   width=w, color=LBLUE, edgecolor=BLUE, label="Non-GAAP Operating Margin (Excl. SBC/Amort/Lit.)")
ax.plot(x, gaap_ebda_m, color=AMBER, marker="o", lw=1.8, label="GAAP EBITDA Margin (%)")
ax.axvspan(3.5, 8.6, color=PALE, alpha=0.5, zorder=0)
for i in [0, 3, 4, 8]:
    ax.text(x[i]-w/2, gaap_ebit_m[i]+0.8, f"{gaap_ebit_m[i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.text(x[i]+w/2, ng_ebit_m[i]+0.8,   f"{ng_ebit_m[i]:.1f}%",   ha="center", fontsize=7.5, fontweight="bold", color=BLUE)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax.set_ylabel("Operating / EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(0, 58)
ax.legend(loc="upper left", fontsize=8.0, frameon=True)

finish_chart(fig, "chart_12_gaap_vs_nongaap_margins.png",
             "GAAP vs. Non-GAAP Operating Margin Bridge (FY23A–FY31E)",
             "Explicit separation of SBC (~12%–15% of rev); DCF strictly models GAAP EBIT/UFCF with SBC expensed",
             "Veeva FY24 & FY26 Form 10-K Non-GAAP Reconciliations; Base Case projections [ASSUMPTION].")
index_entries.append(("chart_12_gaap_vs_nongaap_margins.png", "Figure 10", "GAAP vs. Non-GAAP Operating Margin Bridge (FY23A–FY31E)", "Financial Performance"))

# ==============================================================================
# CHART 13: Levered FCF, FCF Margin & Rule of 40
# ==============================================================================
fcf   = get_row(ws_cf, 30)
fcf_m = [v*100 for v in get_row(ws_cf, 31)]
r40   = [None] + [rev_g[i] + fcf_m[i] for i in range(1, len(fcf))]

fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
fig.subplots_adjust(top=0.85)
bars = ax1.bar(x, fcf, width=0.56, color=[TEAL]*4 + [BLUE]*5, alpha=0.9, label="Levered FCF ($M)")
ax1.axvspan(3.5, 8.6, color=PALE, alpha=0.55, zorder=0)
for i, b in enumerate(bars):
    ax1.text(b.get_x()+b.get_width()/2, b.get_height()+45, f"${fcf[i]:,.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, fcf_m, color=NAVY, marker="s", lw=2.0, label="Levered FCF Margin (%)")
ax2.plot(x[1:], r40[1:], color=AMBER, marker="o", lw=2.2, label="Rule of 40 (Rev Gr + FCF Margin)")
ax2.axhline(40, color=RED, ls=":", lw=1.2, label="Rule of 40 Benchmark (40%)")
for i in [1, 3, 4, 8]:
    ax2.text(x[i], r40[i]+1.8, f"{r40[i]:.0f}%", ha="center", fontsize=8, fontweight="bold", color=AMBER)

ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax1.set_ylabel("Levered Free Cash Flow ($M)", fontsize=9.5, fontweight="bold", color=TEAL)
ax2.set_ylabel("Margin / Rule of 40 Score (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_ylim(0, 3600); ax2.set_ylim(25, 75)
l1, lab1 = ax1.get_legend_handles_labels()
l2, lab2 = ax2.get_legend_handles_labels()
ax1.legend(l1+l2, lab1+lab2, loc="upper left", ncol=2, fontsize=7.8, frameon=True)

finish_chart(fig, "chart_13_fcf_and_rule_of_40.png",
             "Levered Free Cash Flow & Elite 'Rule of 60' Profile (FY23A–FY31E)",
             "Asset-light CapEx (<1% of rev) & upfront billing sustain ~45%–49% FCF margins and ~60% Rule of 40",
             "Veeva FY24 & FY26 Form 10-K; Base Case Cash Flow Statement projections [ASSUMPTION].")
index_entries.append(("chart_13_fcf_and_rule_of_40.png", "Figure 11", "Levered Free Cash Flow & Rule of 40 Profile (FY23A–FY31E)", "Cash Flow Analysis"))

# ==============================================================================
# CHART 14: Fortress Balance Sheet — Cash Hoard vs Share Repurchases
# ==============================================================================
cash_st = get_row(ws_bs, 7)
buyb    = [-v for v in get_row(ws_cf, 22)]

fig, ax1 = plt.subplots(figsize=(7.8, 4.2))
fig.subplots_adjust(top=0.85)
b1 = ax1.bar(x, [v/1000 for v in cash_st], width=0.56, color=[NAVY]*4 + [BLUE]*5, label="Total Cash & ST Investments ($B)")
ax1.axvspan(3.5, 8.6, color=PALE, alpha=0.55, zorder=0)
for i, rect in enumerate(b1):
    ax1.text(rect.get_x()+rect.get_width()/2, rect.get_height()+0.25, f"${cash_st[i]/1000:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, buyb, color=AMBER, marker="o", lw=2.3, label="Annual Share Repurchases ($M)")
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax1.set_ylabel("Cash & Short-Term Investments ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Annual Share Repurchases ($M)", fontsize=9.5, fontweight="bold", color=AMBER)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax1.set_ylim(0, 16.5); ax2.set_ylim(0, 1200)
l1, lab1 = ax1.get_legend_handles_labels()
l2, lab2 = ax2.get_legend_handles_labels()
ax1.legend(l1+l2, lab1+lab2, loc="upper left", fontsize=8.3, frameon=True)

finish_chart(fig, "chart_14_cash_hoard_and_buybacks.png",
             "Fortress Balance Sheet: Cash & Short-Term Investments vs. Buybacks",
             "Zero financial debt; cash hoard reaches $14.1B by FY31E even after $3.4B cumulative repurchases",
             "Veeva FY24 & FY26 Form 10-K, Q2 FY27 Form 10-Q ($7.24B Q2 cash); Base Case [ASSUMPTION].")
index_entries.append(("chart_14_cash_hoard_and_buybacks.png", "Figure 12", "Cash & Short-Term Investments vs. Share Repurchases (FY23A–FY31E)", "Balance Sheet & Capital Allocation"))

# ==============================================================================
# CHART 15: GAAP vs Non-GAAP Diluted EPS Trajectory
# ==============================================================================
eps_g  = get_row(ws_is, 34)
eps_ng = get_row(ws_is, 46)

fig, ax = plt.subplots(figsize=(7.8, 4.1))
fig.subplots_adjust(top=0.85)
w = 0.36
ax.bar(x - w/2, eps_g,  width=w, color=NAVY, label="GAAP Diluted EPS ($)")
ax.bar(x + w/2, eps_ng, width=w, color=TEAL, label="Non-GAAP Diluted EPS ($)")
ax.axvspan(3.5, 8.6, color=PALE, alpha=0.55, zorder=0)
for i in range(len(x)):
    ax.text(x[i]-w/2, eps_g[i]+0.25,  f"${eps_g[i]:.2f}",  ha="center", fontsize=7.3, fontweight="bold", color=NAVY)
    ax.text(x[i]+w/2, eps_ng[i]+0.25, f"${eps_ng[i]:.2f}", ha="center", fontsize=7.3, fontweight="bold", color=TEAL)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, fontsize=9, fontweight="bold")
ax.set_ylabel("Diluted EPS (USD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, 19.5)
ax.legend(loc="upper left", fontsize=8.5, frameon=True)

finish_chart(fig, "chart_15_eps_trajectory.png",
             "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY23A–FY31E)",
             "GAAP EPS compounds at 18.1% CAGR (FY26A–FY31E) via margin expansion, interest income & buybacks",
             "Veeva FY24 & FY26 Form 10-K; Base Case Income Statement projections [ASSUMPTION].")
index_entries.append(("chart_15_eps_trajectory.png", "Figure 13", "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY23A–FY31E)", "Financial Performance"))

# ==============================================================================
# CHART 16: Bear / Base / Bull Scenario Comparison
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 4.0))
fig.subplots_adjust(top=0.83, wspace=0.28)
sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(25% Prob.)"]
sc_rev31 = [float(ws_val["E25"].value), float(ws_val["E26"].value), float(ws_val["E27"].value)]
sc_px    = [float(ws_val["F25"].value), float(ws_val["F26"].value), float(ws_val["F27"].value)]
sc_cols  = [RED, NAVY, TEAL]

b1 = ax1.bar(sc_names, sc_rev31, color=sc_cols, width=0.52)
for rect, v in zip(b1, sc_rev31):
    ax1.text(rect.get_x()+rect.get_width()/2, v+130, f"${v:,.0f}M", ha="center", fontsize=8.8, fontweight="bold", color="#222")
ax1.axhline(6000, color=AMBER, ls="--", lw=1.2, label="$6.0B 2030 Goal")
ax1.set_ylim(0, 8200); ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("FY2031E Revenue ($M)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=8)

b2 = ax2.bar(sc_names, sc_px, color=sc_cols, width=0.52)
for rect, v in zip(b2, sc_px):
    ret = (v / 271.60 - 1) * 100
    ax2.text(rect.get_x()+rect.get_width()/2, v+7, f"${v:.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.3, fontweight="bold", color="#222")
ax2.axhline(271.60, color="#333333", ls="--", lw=1.3, label="Current ($271.60)")
ax2.set_ylim(0, 375); ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.set_title("Blended Implied Share Price ($)", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=8)

finish_chart(fig, "chart_16_scenario_comparison.png",
             "Bear / Base / Bull Scenario Analysis — FY31E Scale & Implied Valuation",
             "Probability-weighted expected value ($252.10, -7.2%) aligns tightly with $249.00 Base Target (HOLD)",
             "Internal draft financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
index_entries.append(("chart_16_scenario_comparison.png", "Figure 14", "Bear / Base / Bull Scenario Analysis (FY31E Revenue & Implied Price)", "Scenario Analysis"))

# ==============================================================================
# CHART 20: Peer Comps Scatter — NTM EV/EBITDA vs Revenue Growth
# ==============================================================================
p_tks, p_gr, p_eve, p_ebm, p_cat = [], [], [], [], []
for r in range(5, 13):
    p_tks.append(ws_comp.cell(r, 1).value)
    p_gr.append(float(ws_comp.cell(r, 11).value)*100)
    p_eve.append(float(ws_comp.cell(r, 15).value))
    p_ebm.append(float(ws_comp.cell(r, 13).value)*100)
    p_cat.append(ws_comp.cell(r, 3).value)

v_gr  = float(ws_comp["K21"].value)*100
v_eve = float(ws_comp["O21"].value)
v_ebm = float(ws_comp["M21"].value)*100

fig, ax = plt.subplots(figsize=(7.8, 4.4))
fig.subplots_adjust(top=0.85)
for tk, gr, eve, ebm, cat in zip(p_tks, p_gr, p_eve, p_ebm, p_cat):
    c = BLUE if cat == "Vertical SaaS" else SLATE
    ax.scatter(gr, eve, s=max(ebm*8, 60), color=c, alpha=0.8, edgecolors="white", lw=1.2, zorder=3)
    ax.text(gr + 0.35, eve + 0.8, f"{tk} ({eve:.1f}x)", fontsize=8.2, fontweight="bold", color="#333")

ax.scatter(v_gr, v_eve, s=v_ebm*10, color=AMBER, edgecolors=NAVY, lw=2.0, zorder=5, label="VEEV (Subject — 29.5x NTM EV/EBITDA)")
ax.text(v_gr - 0.4, v_eve + 2.4, f"VEEV ({v_eve:.1f}x)", fontsize=9.2, fontweight="bold", color=NAVY, ha="right")
# Trend line
all_x = np.array(p_gr + [v_gr]); all_y = np.array(p_eve + [v_eve])
m_sl, b_int = np.polyfit(all_x, all_y, 1)
xs = np.linspace(3, 18.5, 50)
ax.plot(xs, m_sl*xs + b_int, color=GREY, ls="--", lw=1.2, label="Peer Regression Line")
ax.set_xlabel("Revenue Growth Rate (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylabel("NTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
ax.set_xlim(3, 19); ax.set_ylim(5, 58)
ax.legend(loc="upper left", fontsize=8.3, frameon=True)

finish_chart(fig, "chart_20_peer_ev_ebitda_vs_growth.png",
             "Relative Valuation Positioning: NTM EV/EBITDA vs. Revenue Growth",
             "Bubble size reflects EBITDA margin; VEEV trades fairly on growth-adjusted vertical SaaS curve",
             "Yahoo Finance / NYSE market data as of Nov 27, 2026; internal draft model (Comparable Companies tab).")
index_entries.append(("chart_20_peer_ev_ebitda_vs_growth.png", "Figure 15", "Peer Positioning Scatter: NTM EV/EBITDA vs. Revenue Growth", "Comparable Companies"))

# ==============================================================================
# CHART 21: Peer Multiples Comparison Bar Chart (NTM EV/EBITDA & Fwd P/E)
# ==============================================================================
p_fpe = [float(ws_comp.cell(r, 16).value) for r in range(5, 13)]
v_fpe = float(ws_comp["P21"].value)
med_eve = float(ws_comp["O16"].value)
med_fpe = float(ws_comp["P16"].value)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.3))
fig.subplots_adjust(top=0.83, wspace=0.25)

df_c1 = pd.DataFrame({"tk": p_tks + ["VEEV"], "val": p_eve + [v_eve]}).sort_values("val")
cols1 = [AMBER if t=="VEEV" else NAVY for t in df_c1["tk"]]
ax1.barh(df_c1["tk"], df_c1["val"], color=cols1, height=0.6)
ax1.axvline(med_eve, color=RED, ls="--", lw=1.3, label=f"8-Peer Median ({med_eve:.1f}x)")
for i, v in enumerate(df_c1["val"]):
    ax1.text(v + 0.8, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
ax1.set_xlim(0, 60); ax1.set_title("NTM EV / EBITDA (x)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="lower right", fontsize=7.8)

df_c2 = pd.DataFrame({"tk": p_tks + ["VEEV"], "val": p_fpe + [v_fpe]}).sort_values("val")
cols2 = [AMBER if t=="VEEV" else BLUE for t in df_c2["tk"]]
ax2.barh(df_c2["tk"], df_c2["val"], color=cols2, height=0.6)
ax2.axvline(med_fpe, color=RED, ls="--", lw=1.3, label=f"8-Peer Median ({med_fpe:.1f}x)")
for i, v in enumerate(df_c2["val"]):
    ax2.text(v + 0.6, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
ax2.set_xlim(0, 48); ax2.set_title("Forward Non-GAAP P/E (x)", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="lower right", fontsize=7.8)

finish_chart(fig, "chart_21_peer_multiples_comparison.png",
             "Trading Multiples Benchmark: VEEV vs. Vertical SaaS & Life Sciences Peers",
             "VEEV trades at a modest premium on EV/EBITDA (29.5x vs. 22.7x median) and inline on Forward P/E (26.7x vs. 27.4x)",
             "Yahoo Finance / NYSE market data as of Nov 27, 2026; internal draft model (Comparable Companies tab).")
index_entries.append(("chart_21_peer_multiples_comparison.png", "Figure 16", "Trading Multiples Benchmark (NTM EV/EBITDA & Forward P/E)", "Comparable Companies"))

# ==============================================================================
# CHART 28 (PRIORITY): DCF Sensitivity 2-Way Heatmap (STRICT FLOAT FORMAT)
# ==============================================================================
wacc_lbls = [f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%" for r in range(67, 72)]
tg_lbls   = [f"{float(ws_dcf.cell(66, c).value)*100:.2f}%" for c in range(3, 8)]
mult_lbls = [f"{float(ws_dcf.cell(75, c).value):.1f}x" for c in range(3, 8)]

mat_perp = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(67, 72)])
mat_mult = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(76, 81)])

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.1))
fig.subplots_adjust(top=0.82, wspace=0.28)

sns.heatmap(mat_perp, annot=True, fmt=".2f", cmap="YlGnBu", cbar=False,
            xticklabels=tg_lbls, yticklabels=wacc_lbls, linewidths=0.8, linecolor="white",
            annot_kws={"size": 8.2, "weight": "bold"}, ax=ax1)
ax1.set_title("Perpetuity DCF ($/sh): WACC vs. g\n(Base Center: $190.16)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=8.8, fontweight="bold")
ax1.set_ylabel("WACC (%)", fontsize=8.8, fontweight="bold")
# Highlight center cell (2, 2)
ax1.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.5))

sns.heatmap(mat_mult, annot=True, fmt=".2f", cmap="YlGnBu", cbar=False,
            xticklabels=mult_lbls, yticklabels=wacc_lbls, linewidths=0.8, linecolor="white",
            annot_kws={"size": 8.2, "weight": "bold"}, ax=ax2)
ax2.set_title("Exit Multiple DCF ($/sh): WACC vs. Mult\n(Base Center: $290.09)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_xlabel("FY31E Exit GAAP EV/EBITDA", fontsize=8.8, fontweight="bold")
ax2.set_ylabel("WACC (%)", fontsize=8.8, fontweight="bold")
ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=RED, lw=2.5))

finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
             "DCF Valuation Sensitivity Matrices — Implied Share Price ($)",
             "Red boxes highlight Base Case centers ($190.16 Perpetuity / $290.09 Exit Multiple) vs. $271.60 current price",
             "Internal draft financial model (DCF tab live SUMPRODUCT sensitivity matrices) [ASSUMPTION].")
index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 17", "DCF Sensitivity 2-Way Heatmaps (Perpetuity Growth & Exit Multiple)", "Core Priority / Valuation"))

# ==============================================================================
# CHART 32 (PRIORITY): Valuation Football Field
# ==============================================================================
ff_labels = [
    "DCF — Perpetuity Growth\n(30% Weight | 9.35% WACC, 3.0% g)",
    "DCF — Exit Multiple\n(30% Weight | 25.0x FY31E EBITDA)",
    "Trading Comps — NTM EV/EBITDA\n(25% Weight | 22.7x–31.9x)",
    "Trading Comps — Fwd Non-GAAP P/E\n(15% Weight | 17.7x–28.1x)",
    "Trading Comps — NTM EV/Revenue\n(0% Cross-Check | 6.2x–8.8x)",
    "52-Week Trading Range\n(0% Market Ref. | Nov '25–Nov '26)",
]
ff_lows  = [float(ws_val.cell(r, 2).value) for r in range(6, 12)]
ff_bases = [float(ws_val.cell(r, 3).value) for r in range(6, 12)]
ff_highs = [float(ws_val.cell(r, 4).value) for r in range(6, 12)]
ff_cols  = [NAVY, BLUE, TEAL, "#2A7B88", SLATE, GREY]

fig, ax = plt.subplots(figsize=(8.4, 4.6))
fig.subplots_adjust(top=0.84, left=0.33)
y_pos = np.arange(len(ff_labels))[::-1]

for yp, lo, bs, hi, col in zip(y_pos, ff_lows, ff_bases, ff_highs, ff_cols):
    ax.barh(yp, hi - lo, left=lo, height=0.52, color=col, alpha=0.86, edgecolor="white")
    ax.plot(bs, yp, marker="D", color="white", markeredgecolor="#111", markersize=6.5, zorder=5)
    ax.text(lo - 4, yp, f"${lo:.0f}", va="center", ha="right", fontsize=8.2, fontweight="bold", color="#333")
    ax.text(hi + 4, yp, f"${hi:.0f}", va="center", ha="left", fontsize=8.2, fontweight="bold", color="#333")

ax.axvline(271.60, color=RED, ls="--", lw=1.8, label="Current Price: $271.60 (Nov 27, 2026)", zorder=6)
ax.axvline(249.00, color=AMBER, ls="-", lw=2.2, label="12M Target Price: $249.00 (HOLD, -8.3%)", zorder=6)
ax.set_yticks(y_pos); ax.set_yticklabels(ff_labels, fontsize=8.2, fontweight="bold")
ax.set_xlim(115, 360)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Equity Value per Fully Diluted Share (USD)", fontsize=9.2, fontweight="bold", color=NAVY)
ax.legend(loc="lower right", fontsize=8.2, frameon=True, facecolor="white")

finish_chart(fig, "chart_32_valuation_football_field.png",
             "Veeva Systems (VEEV) — Valuation Football Field Summary",
             "White diamonds denote Base Case midpoints; blended intrinsic & comps valuation centers at $249.00 (HOLD)",
             "Internal draft financial model (Valuation Summary tab); NYSE closing price as of Nov 27, 2026.")
index_entries.append(("chart_32_valuation_football_field.png", "Figure 18", "Valuation Football Field Summary ($249.00 Target vs. $271.60 Current)", "Core Priority / Valuation"))

# ==============================================================================
# WRITE chart_index.txt
# ==============================================================================
idx_lines = [
    "VEEVA SYSTEMS INC. (NYSE: VEEV) — INITIATING COVERAGE CHART INDEX",
    "Generated: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    f"Total Charts Generated: {len(index_entries)}",
    "=" * 100,
    "",
]
for fn, fig_no, desc, sec in index_entries:
    idx_lines.append(f"{fig_no:10s} | {fn:46s} | {sec:30s} | {desc}")

idx_lines += [
    "",
    "=" * 100,
    "DOCUMENTED DISCLOSURE-DRIVEN OMISSIONS (Per No-Fabrication Rule):",
    "- Customer Cohort Retention Waterfall / Vintage NDR: Omitted — Veeva ceased disclosing annual subscription",
    "  revenue retention rate in recent Form 10-K filings (historical 121%-124% FY19-FY21 cited in prose).",
    "- Private Funding Rounds / Cap Table History: Omitted — Public company since October 2013 NYSE IPO.",
    "- Precedent M&A Transaction Chart: Omitted — Near-term M&A unlikely given $44B+ market cap, PBC charter,",
    "  and 9.4% founder-CEO ownership; qualitative Medidata cross-check retained in valuation narrative.",
]
(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
print(f"Wrote chart_index.txt with {len(index_entries)} charts.")
