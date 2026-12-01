#!/usr/bin/env python3
"""
Verizon Communications Inc. (NYSE: VZ) — Task 4 Institutional Chart Generator
Generates 22 high-resolution (300 DPI) PNG charts + chart_index.txt from verified Excel & market data.
"""

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/VZ/data"
XLSX_PATH = REPO_ROOT / "research/companies/VZ/models/VZ_Financial_Model_2026-11-30.xlsx"
CHART_DIR = REPO_ROOT / "research/companies/VZ/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())
MKT = json.loads((DATA_DIR / "market_data_2026-11-30.json").read_text())
BASE = SNAP["base"]
BEAR = SNAP["bear"]
BULL = SNAP["bull"]

wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_comps = wb["Comparable Companies"]

# Institutional Styling
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
RED = "#C00000"
GREEN = "#2E7D32"
ORANGE = "#D97706"
GRAY = "#595959"
LGRAY = "#D9D9D9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Calibri", "Arial"],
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
    "savefig.pad_inches": 0.18,
})

PERIODS = ["FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
ANN_IDX = [0, 1, 2, 3, 5, 6, 7, 8, 9]  # Pure annual series (FY22A-FY25A, FY26E-FY30E) for clean trend charts!
ANN_LBL = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

def pick_ann(arr):
    return [arr[i] for i in ANN_IDX]

def add_footer(fig, source):
    fig.text(0.01, -0.02, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color=GRAY, style="italic")

def save_fig(fig, fname):
    p = CHART_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight")
    plt.close(fig)
    return fname

index_rows = []
def log_chart(fname, title, section, source):
    index_rows.append((fname, title, section, source))

# ── CHART 01: 5-Year Stock Price Performance vs. S&P 500 (Page 1 Figure 1) ───
vz_df = pd.read_csv(DATA_DIR / "vz_price_history.csv", index_col=0, parse_dates=True)
sp_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True)
vz_df.index = pd.to_datetime(vz_df.index, utc=True).tz_localize(None)
sp_df.index = pd.to_datetime(sp_df.index, utc=True).tz_localize(None)
df_m = pd.DataFrame({"VZ": vz_df["Close"], "SP": sp_df["Close"]}).dropna()
df_m["SP_Rebased"] = df_m["SP"] / df_m["SP"].iloc[0] * df_m["VZ"].iloc[0]

fig, ax = plt.subplots(figsize=(8.2, 4.0))
ax.plot(df_m.index, df_m["VZ"], color=NAVY, lw=2.0, label="Verizon (NYSE: VZ) — Close ($)")
ax.plot(df_m.index, df_m["SP_Rebased"], color=LTBLUE, lw=1.3, ls="--", alpha=0.85, label="S&P 500 (Rebased to VZ Start)")
ax.axhline(65.00, color=GREEN, lw=1.4, ls=":", label="12M Price Target: $65.00 (+37.6%)")
ax.axhline(47.25, color=GRAY, lw=0.9, ls="-.", alpha=0.7)
ax.scatter([df_m.index[-1]], [47.25], color=RED, s=45, zorder=5)
ax.annotate("Spot: $47.25\n(2026-11-30)", xy=(df_m.index[-1], 47.25),
            xytext=(-52, -34), textcoords="offset points", fontsize=8.3, fontweight="bold",
            color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
# Key milestone markers
for dt_s, lbl, dx, dy in [
    ("2024-09-05", "Frontier Deal\nAnnounced", -5, 18),
    ("2025-10-06", "Dan Schulman\nCEO", -18, -32),
    ("2026-01-20", "Frontier\nClosed", -12, 26),
]:
    dt = pd.Timestamp(dt_s)
    idx_near = df_m.index.get_indexer([dt], method="nearest")[0]
    px_near = df_m["VZ"].iloc[idx_near]
    ax.annotate(lbl, xy=(df_m.index[idx_near], px_near), xytext=(dx, dy),
                textcoords="offset points", ha="center", fontsize=7.4, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.8))
ax.set_title("Verizon (NYSE: VZ) 5-Year Share Price Performance vs. S&P 500 & $65.00 Target", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", fontsize=8, frameon=True)
add_footer(fig, "Yahoo Finance (2021-11-26 to 2026-11-30), SEC Form 8-K Filings, Equity Research Estimates")
save_fig(fig, "chart_01_stock_price_performance.png")
log_chart("chart_01_stock_price_performance.png", "Verizon 5-Year Stock Price Performance vs. S&P 500", "Page 1 / Executive Summary", "Yahoo Finance (2026-11-30)")

# ── CHART 02: Consolidated Revenue & YoY Growth ──────────────────────────────
revs = [x / 1000.0 for x in pick_ann(BASE["rev"])]
yoy = [None] + [(revs[i] / revs[i-1] - 1) * 100 for i in range(1, len(revs))]
fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
colors = [NAVY]*4 + [BLUE]*5
bars = ax1.bar(ANN_LBL, revs, color=colors, width=0.58, label="Total Operating Revenue ($B)")
for b, v in zip(bars, revs):
    ax1.text(b.get_x() + b.get_width()/2, v + 1.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 175)
ax1.set_ylabel("Operating Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(ANN_LBL[1:], yoy[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Revenue Growth (%)")
for x, v in zip(ANN_LBL[1:], yoy[1:]):
    ax2.annotate(f"{v:+.1f}%", (x, v), xytext=(0, 8), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax2.set_ylim(-5, 6)
ax2.axhline(0, color=GRAY, lw=0.7, ls="--")
ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Consolidated Operating Revenue & YoY Growth Trajectory (FY22A–FY30E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.5)
add_footer(fig, "Verizon Form 10-K/10-Q Filings (FY22A-FY25A), Equity Research Estimates [ASSUMPTION] (FY26E-FY30E)")
save_fig(fig, "chart_02_revenue_and_growth.png")
log_chart("chart_02_revenue_and_growth.png", "Consolidated Operating Revenue & YoY Growth", "Financial Analysis", "VZ Filings & Model")

# ── CHART 03 (PRIORITY): Revenue by Segment (Stacked Area) ───────────────────
vcg_r = [x / 1000.0 for x in pick_ann(BASE["vcg_rev"])]
vbg_r = [x / 1000.0 for x in pick_ann(BASE["vbg_rev"])]
crp_r = [x / 1000.0 for x in pick_ann(BASE["corp_rev"])]
fig, ax = plt.subplots(figsize=(8.0, 4.2))
ax.stackplot(ANN_LBL, vcg_r, vbg_r, crp_r,
             labels=["Verizon Consumer Group (VCG)", "Verizon Business Group (VBG)", "Corporate & Other / Elims"],
             colors=[NAVY, LTBLUE, LGRAY], alpha=0.92)
ax.axvline(3.5, color=RED, ls="--", lw=1.2)
ax.text(3.6, 155, "Forecast →\n(Post-Frontier)", color=RED, fontsize=8, fontweight="bold")
for i in [0, 3, 4, 8]:
    tot = vcg_r[i] + vbg_r[i] + crp_r[i]
    ax.text(i, tot + 2.5, f"${tot:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 175)
ax.set_ylabel("Operating Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_title("Revenue by Reportable Segment — VCG vs. VBG vs. Corporate (FY22A–FY30E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.5, frameon=True)
add_footer(fig, "Verizon ASC 280 Segment Disclosures (FY22A-FY25A), Model Projections [ASSUMPTION] (FY26E-FY30E)")
save_fig(fig, "chart_03_revenue_by_segment_stacked_area.png")
log_chart("chart_03_revenue_by_segment_stacked_area.png", "Revenue by Reportable Segment (Stacked Area)", "Company 101 / Revenue Model", "VZ Filings & Model")

# ── CHART 05: Service vs. Wireless Equipment Revenue Mix ─────────────────────
srv_r = [x / 1000.0 for x in pick_ann(BASE["rev_srv"])]
eqp_r = [x / 1000.0 for x in pick_ann(BASE["rev_eqp"])]
srv_pct = [s / (s + e) * 100 for s, e in zip(srv_r, eqp_r)]
fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
ax1.bar(ANN_LBL, srv_r, color=NAVY, width=0.58, label="Service Revenues & Other ($B)")
ax1.bar(ANN_LBL, eqp_r, bottom=srv_r, color=LTBLUE, width=0.58, label="Wireless Equipment Revenues ($B)")
ax1.set_ylim(0, 175)
ax1.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold")
ax2 = ax1.twinx()
ax2.plot(ANN_LBL, srv_pct, color=ORANGE, marker="s", lw=2.0, label="High-Margin Service Share (%)")
for i, v in enumerate(srv_pct):
    ax2.annotate(f"{v:.1f}%", (i, v), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color=ORANGE)
ax2.set_ylim(75, 92)
ax2.set_ylabel("Service Revenue Mix (%)", fontsize=9.5, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Structural Mix Shift: Recurring Service Revenue vs. Low-Margin Equipment (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="lower right", fontsize=8)
add_footer(fig, "Verizon Form 10-K/10-Q Filings, Model Projections [ASSUMPTION] — Lower upgrade rates shift mix to 85%+ service")
save_fig(fig, "chart_05_service_vs_equipment_mix.png")
log_chart("chart_05_service_vs_equipment_mix.png", "Service Revenue vs. Wireless Equipment Mix", "Financial Analysis", "VZ Filings & Model")

# ── CHART 06: Segment EBITDA Margins (VCG vs. VBG) ───────────────────────────
vcg_eb = [x / 1000.0 for x in pick_ann(BASE["vcg_ebitda"])]
vbg_eb = [x / 1000.0 for x in pick_ann(BASE["vbg_ebitda"])]
vcg_m = [e / r * 100 for e, r in zip(vcg_eb, vcg_r)]
vbg_m = [e / r * 100 for e, r in zip(vbg_eb, vbg_r)]
fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
x = np.arange(len(ANN_LBL))
w = 0.36
ax1.bar(x - w/2, vcg_eb, w, color=NAVY, label="VCG Segment EBITDA ($B)")
ax1.bar(x + w/2, vbg_eb, w, color=LTBLUE, label="VBG Segment EBITDA ($B)")
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LBL)
ax1.set_ylim(0, 62)
ax1.set_ylabel("Segment EBITDA ($ Billions)", fontsize=9.5, fontweight="bold")
ax2 = ax1.twinx()
ax2.plot(x, vcg_m, color=GREEN, marker="o", lw=2.0, label="VCG EBITDA Margin (%)")
ax2.plot(x, vbg_m, color=ORANGE, marker="^", lw=2.0, label="VBG EBITDA Margin (%)")
for i in [0, 3, 4, 8]:
    ax2.annotate(f"{vcg_m[i]:.1f}%", (i, vcg_m[i]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax2.annotate(f"{vbg_m[i]:.1f}%", (i, vbg_m[i]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax2.set_ylim(15, 55)
ax2.set_ylabel("Segment EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.set_title("Segment Profitability: VCG (45%+ Cash Cow) & VBG Margin Turnaround (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", ncol=2, fontsize=8)
add_footer(fig, "Verizon Segment Disclosures (FY22A-FY25A), Model Projections [ASSUMPTION] (FY26E-FY30E)")
save_fig(fig, "chart_06_segment_ebitda_margins.png")
log_chart("chart_06_segment_ebitda_margins.png", "Segment EBITDA & Margins (VCG vs. VBG)", "Financial Analysis", "VZ Filings & Model")

# ── CHART 07: Broadband Convergence Subs (Fiber + FWA) ───────────────────────
fiber_s = [ws_rev.cell(42, 2 + i).value for i in ANN_IDX]
fwa_s   = [ws_rev.cell(43, 2 + i).value for i in ANN_IDX]
tot_bb  = [f + w_ for f, w_ in zip(fiber_s, fwa_s)]
fig, ax = plt.subplots(figsize=(8.0, 4.2))
ax.bar(ANN_LBL, fiber_s, color=NAVY, width=0.58, label="Fiber Broadband — Fios + Frontier (M)")
ax.bar(ANN_LBL, fwa_s, bottom=fiber_s, color=LTBLUE, width=0.58, label="5G Fixed Wireless Access — FWA (M)")
for i, tot in enumerate(tot_bb):
    ax.text(i, tot + 0.45, f"{tot:.1f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.annotate("Frontier Close\n(Jan 20, 2026)", xy=(4, 17.8), xytext=(2.6, 21.5),
            fontsize=8.2, fontweight="bold", color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.2))
ax.set_ylim(0, 27)
ax.set_ylabel("Broadband Connections (Millions)", fontsize=9.5, fontweight="bold")
ax.set_title("Verizon Broadband Engine: Fiber (Fios + Frontier) & 5G FWA Scaling to 23.5M (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5)
add_footer(fig, "Verizon Q3 2026 8-K (17.44M as of 9/30/26), Model Projections [ASSUMPTION] (FY26E-FY30E)")
save_fig(fig, "chart_07_broadband_convergence_subs.png")
log_chart("chart_07_broadband_convergence_subs.png", "Broadband Subscriber Expansion (Fiber + FWA)", "Company 101 / Products", "VZ Q3 2026 8-K & Model")

# ── CHART 08: Owned Fiber Passings Trajectory ────────────────────────────────
passings = [ws_rev.cell(45, 2 + i).value for i in ANN_IDX]
fig, ax = plt.subplots(figsize=(8.0, 4.0))
cols_p = [GRAY]*4 + [NAVY]*5
bars = ax.bar(ANN_LBL, passings, color=cols_p, width=0.58)
for b, v in zip(bars, passings):
    ax.text(b.get_x() + b.get_width()/2, v + 0.8, f"{v:.1f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.axhspan(40, 50, color=PALE, alpha=0.35, label="Management Medium-Term Target (40M–50M Passings)")
ax.set_ylim(0, 54)
ax.set_ylabel("Owned Fiber Passings (Millions)", fontsize=9.5, fontweight="bold")
ax.set_title("Frontier Deal Doubles Owned Fiber Footprint Toward 40M–50M Target (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5)
add_footer(fig, "Verizon Q3 2026 Form 8-K (>32M YE26 target, 40-50M medium-term), Model Projections [ASSUMPTION]")
save_fig(fig, "chart_08_fiber_passings_trajectory.png")
log_chart("chart_08_fiber_passings_trajectory.png", "Owned Fiber Passings Expansion Trajectory", "Company 101 / Market Opportunity", "VZ Q3 2026 8-K & Model")

# ── CHART 09: Postpaid Phone Connections & Churn ─────────────────────────────
phones = [ws_rev.cell(41, 2 + i).value for i in ANN_IDX]
churn  = [ws_rev.cell(46, 2 + i).value * 100 for i in ANN_IDX]
fig, ax1 = plt.subplots(figsize=(8.0, 4.0))
ax1.bar(ANN_LBL, phones, color=BLUE, width=0.55, alpha=0.88, label="Wireless Retail Postpaid Phones (M)")
for i, v in enumerate(phones):
    ax1.text(i, v + 0.4, f"{v:.1f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylim(85, 102)
ax1.set_ylabel("Postpaid Phone Connections (M)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(ANN_LBL, churn, color=RED, marker="o", lw=2.2, label="Retail Postpaid Phone Churn (%)")
for i, v in enumerate(churn):
    ax2.annotate(f"{v:.2f}%", (i, v), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=RED)
ax2.set_ylim(0.70, 1.08)
ax2.set_ylabel("Monthly Postpaid Phone Churn (%)", fontsize=9.5, fontweight="bold", color=RED)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
ax2.grid(False)
ax1.set_title("Wireless Postpaid Phone Base & Convergence-Driven Churn Compression (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.2)
add_footer(fig, "Verizon Q3 2026 8-K (94.52M phones, 0.94% churn), Model Projections [ASSUMPTION] — Converged bundles cut churn 40-50%")
save_fig(fig, "chart_09_wireless_postpaid_churn_and_phones.png")
log_chart("chart_09_wireless_postpaid_churn_and_phones.png", "Wireless Postpaid Phone Connections & Churn Rate", "Company 101 / KPIs", "VZ Q3 2026 8-K & Model")

# ── CHART 10: EBIT, GAAP EBITDA & Adjusted EBITDA Margins ────────────────────
ebit_m = [ws_is.cell(16, 2 + i).value * 100 for i in ANN_IDX]
geb_m  = [ws_is.cell(18, 2 + i).value * 100 for i in ANN_IDX]
aeb_m  = [ws_is.cell(21, 2 + i).value * 100 for i in ANN_IDX]
fig, ax = plt.subplots(figsize=(8.0, 4.2))
ax.plot(ANN_LBL, aeb_m, color=NAVY, marker="o", lw=2.3, label="Consolidated Adjusted EBITDA Margin (%)")
ax.plot(ANN_LBL, geb_m, color=LTBLUE, marker="s", lw=2.0, ls="--", label="GAAP Operating EBITDA Margin (%)")
ax.plot(ANN_LBL, ebit_m, color=GREEN, marker="^", lw=2.0, label="GAAP Operating (EBIT) Margin (%)")
for i in [0, 1, 3, 4, 8]:
    ax.annotate(f"{aeb_m[i]:.1f}%", (i, aeb_m[i]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.annotate(f"{ebit_m[i]:.1f}%", (i, ebit_m[i]), xytext=(0, -13), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax.annotate("FY23 VBG Goodwill\nImpairment ($5.8B)", xy=(1, ebit_m[1]), xytext=(1.4, 15.0),
            fontsize=7.8, color=RED, arrowprops=dict(arrowstyle="->", color=RED))
ax.set_ylim(12, 44)
ax.set_ylabel("Margin (% of Total Revenue)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Profitability Inflection: GAAP EBIT vs. GAAP & Adjusted EBITDA Margins (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.2)
add_footer(fig, "Verizon Form 10-K/10-Q Filings, Model Projections [ASSUMPTION] — SBC strictly expensed in GAAP EBIT & EBITDA")
save_fig(fig, "chart_10_ebit_and_ebitda_margins.png")
log_chart("chart_10_ebit_and_ebitda_margins.png", "GAAP EBIT, GAAP EBITDA & Adjusted EBITDA Margins", "Financial Analysis", "VZ Filings & Model")

# ── CHART 11: Operating Cost Structure Evolution (% of Revenue) ──────────────
cos_p  = [ws_is.cell(9, 2 + i).value / ws_is.cell(7, 2 + i).value * 100 for i in ANN_IDX]
coeq_p = [ws_is.cell(10, 2 + i).value / ws_is.cell(7, 2 + i).value * 100 for i in ANN_IDX]
sga_p  = [ws_is.cell(11, 2 + i).value / ws_is.cell(7, 2 + i).value * 100 for i in ANN_IDX]
da_p   = [ws_is.cell(12, 2 + i).value / ws_is.cell(7, 2 + i).value * 100 for i in ANN_IDX]
fig, ax = plt.subplots(figsize=(8.0, 4.2))
b1 = np.array(cos_p)
b2 = b1 + np.array(coeq_p)
b3 = b2 + np.array(sga_p)
ax.bar(ANN_LBL, cos_p, color=NAVY, width=0.58, label="Cost of Services (% Rev)")
ax.bar(ANN_LBL, coeq_p, bottom=b1, color=LTBLUE, width=0.58, label="Cost of Wireless Equipment (% Rev)")
ax.bar(ANN_LBL, sga_p, bottom=b2, color=ORANGE, width=0.58, label="SG&A Expense incl. SBC (% Rev)")
ax.bar(ANN_LBL, da_p, bottom=b3, color=GRAY, width=0.58, label="Depreciation & Amortization (% Rev)")
for i in [0, 3, 4, 8]:
    tot = b3[i] + da_p[i]
    ax.text(i, tot + 1.0, f"{tot:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
ax.set_ylim(0, 92)
ax.set_ylabel("% of Consolidated Revenue", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Operating Cost Structure Discipline: Equipment & SG&A Compression (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper right", ncol=2, fontsize=7.8)
add_footer(fig, "Verizon Form 10-K/10-Q Filings, Model Projections [ASSUMPTION] — Excludes FY23 one-time $5.8B goodwill impairment")
save_fig(fig, "chart_11_opex_structure_bridge.png")
log_chart("chart_11_opex_structure_bridge.png", "Operating Expense Structure (% of Revenue)", "Financial Analysis", "VZ Filings & Model")

# ── CHART 12: GAAP EPS vs. Non-GAAP Adjusted EPS & DPS ───────────────────────
geps = pick_ann(BASE["gaap_eps"])
aeps = pick_ann(BASE["adj_eps"])
dps  = pick_ann(BASE["dps"])
fig, ax = plt.subplots(figsize=(8.0, 4.2))
x = np.arange(len(ANN_LBL))
w = 0.36
ax.bar(x - w/2, geps, w, color=NAVY, label="GAAP Diluted EPS ($)")
ax.bar(x + w/2, aeps, w, color=LTBLUE, label="Non-GAAP Adjusted Diluted EPS ($)")
ax.plot(x, dps, color=GREEN, marker="o", lw=2.2, label="Dividends Declared Per Share ($)")
for i in [0, 3, 4, 5, 8]:
    ax.text(i + w/2, aeps[i] + 0.12, f"${aeps[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=BLUE)
    ax.annotate(f"${dps[i]:.2f}", (i, dps[i]), xytext=(0, -13), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color=GREEN)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LBL)
ax.set_ylim(0, 7.2)
ax.set_ylabel("Per Share ($ USD)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
ax.set_title("Earnings Inflection & 20-Year Dividend Growth Streak: GAAP EPS, Adj. EPS & DPS (FY22A–FY30E)", fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2)
add_footer(fig, "Verizon Form 10-K/10-Q Filings, Model Projections [ASSUMPTION] — Buybacks ($26B FY26-30E) accelerate EPS compounding")
save_fig(fig, "chart_12_eps_trajectory_gaap_vs_adj.png")
log_chart("chart_12_eps_trajectory_gaap_vs_adj.png", "GAAP EPS vs. Non-GAAP Adjusted EPS & DPS", "Financial Analysis", "VZ Filings & Model")

# ── CHART 13: CFO, CapEx, Spectrum & Free Cash Flow ──────────────────────────
cfo_a  = [x / 1000.0 for x in pick_ann(BASE["cfo"])]
cap_a  = [-x / 1000.0 for x in pick_ann(BASE["capex"])]
spec_a = [-x / 1000.0 for x in pick_ann(BASE["spectrum"])]
fcf_a  = [x / 1000.0 for x in pick_ann(BASE["mgmt_fcf"])]
fig, ax = plt.subplots(figsize=(8.0, 4.2))
x = np.arange(len(ANN_LBL))
w = 0.28
ax.bar(x - w, cfo_a, w, color=NAVY, label="Operating Cash Flow — CFO ($B)")
ax.bar(x, cap_a, w, color=ORANGE, label="Network & Fiber CapEx ($B)")
ax.bar(x + w, fcf_a, w, color=GREEN, label="Management FCF (CFO - CapEx) ($B)")
ax.plot(x, spec_a, color=RED, marker="D", lw=1.8, ls="--", label="Wireless Spectrum Outlays ($B)")
for i in [0, 3, 4, 8]:
    ax.text(i + w, fcf_a[i] + 0.8, f"${fcf_a[i]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LBL)
ax.set_ylim(0, 52)
ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
ax.set_title("Cash Flow Harvest: CFO, Normalized CapEx, Spectrum & $22B–$27B FCF (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", ncol=2, fontsize=8)
add_footer(fig, "Verizon Form 10-K/10-Q & Q3 2026 Guidance ($22.44-$22.54B FY26E FCF), Model Projections [ASSUMPTION]")
save_fig(fig, "chart_13_cfo_capex_fcf_bridge.png")
log_chart("chart_13_cfo_capex_fcf_bridge.png", "CFO, CapEx, Spectrum & Free Cash Flow Trajectory", "Financial Analysis / Cash Flows", "VZ Filings & Model")

# ── CHART 14: Capital Allocation — Dividends, Buybacks & FCF Coverage ────────
div_p = [-x / 1000.0 for x in pick_ann(BASE["div_paid"])]
buy_p = [-x / 1000.0 for x in pick_ann(BASE["buybacks"])]
cov_r = [f / d for f, d in zip(fcf_a, div_p)]
fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
ax1.bar(ANN_LBL, div_p, color=NAVY, width=0.55, label="Cash Dividends Paid ($B)")
ax1.bar(ANN_LBL, buy_p, bottom=div_p, color=LTBLUE, width=0.55, label="Share Repurchases ($25B Auth) ($B)")
for i, (d, b) in enumerate(zip(div_p, buy_p)):
    ax1.text(i, d + b + 0.4, f"${d+b:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 22)
ax1.set_ylabel("Cash Returned to Shareholders ($B)", fontsize=9.5, fontweight="bold")
ax2 = ax1.twinx()
ax2.plot(ANN_LBL, cov_r, color=GREEN, marker="o", lw=2.2, label="Dividend Coverage Ratio (FCF / Div)")
for i in [0, 3, 4, 8]:
    ax2.annotate(f"{cov_r[i]:.2f}x", (i, cov_r[i]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax2.set_ylim(1.0, 2.8)
ax2.set_ylabel("Dividend Coverage Ratio (x)", fontsize=9.5, fontweight="bold", color=GREEN)
ax2.grid(False)
ax1.set_title("Shareholder Capital Returns: Growing Dividend, Resumed Buybacks & >1.9x Coverage (FY22A–FY30E)", fontsize=10.0, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8)
add_footer(fig, "Verizon Q3 2026 8-K ($4.0B 9M26 ASRs; $25B auth through 2028), Model Projections [ASSUMPTION]")
save_fig(fig, "chart_14_capital_allocation_returns.png")
log_chart("chart_14_capital_allocation_returns.png", "Shareholder Returns (Dividends + Buybacks) & Coverage", "Financial Analysis / Capital Allocation", "VZ Filings & Model")

# ── CHART 15: Q3 2026 Debt Stack & ASC 842 Lease Composition ─────────────────
cats = [
    "Unsecured Senior\n& Other Debt",
    "Junior Subordinated\nNotes (50% Eq Cr)",
    "Asset-Backed\nSecuritized (ABS)",
    "Total Gross Debt\n(DCF / EV Basis)",
    "ASC 842 Operating\nLeases (Memo Only)",
    "Mgmt Net\nUnsecured Debt",
]
vals = [120.34, 15.76, 30.14, 166.23, 22.74, 123.72]
cols = [NAVY, BLUE, LTBLUE, RED, GRAY, GREEN]
fig, ax = plt.subplots(figsize=(8.2, 4.1))
bars = ax.bar(cats, vals, color=cols, width=0.56)
for b, v in zip(bars, vals):
    ax.text(b.get_x() + b.get_width()/2, v + 2.5, f"${v:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 190)
ax.set_ylabel("USD Billions ($B) as of Sept 30, 2026", fontsize=9.5, fontweight="bold")
ax.set_title("Q3 2026 Debt & Lease Stack Bridge: Total Gross Debt ($166.2B) vs. Net Unsecured ($123.7B)", fontsize=10.3, fontweight="bold", color=NAVY, pad=10)
ax.tick_params(axis="x", labelsize=8.2)
add_footer(fig, "Verizon Q3 2026 Form 10-Q & Form 8-K (2026-10-26) — ASC 842 Op Leases excluded from DCF EV bridge to avoid rent double-count")
save_fig(fig, "chart_15_debt_stack_composition.png")
log_chart("chart_15_debt_stack_composition.png", "Q3 2026 Debt Stack & ASC 842 Lease Bridge", "Balance Sheet & Credit", "VZ Q3 2026 10-Q/8-K")

# ── CHART 16: Deleveraging Trajectory ────────────────────────────────────────
gd_a  = [x / 1000.0 for x in pick_ann(BASE["gross_debt"])]
nud_a = [x / 1000.0 for x in pick_ann(BASE["net_unsec_debt"])]
lev_a = pick_ann(BASE["net_unsec_lev"])
fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
x = np.arange(len(ANN_LBL))
w = 0.36
ax1.bar(x - w/2, gd_a, w, color=NAVY, label="Total Carrying Gross Debt ($B)")
ax1.bar(x + w/2, nud_a, w, color=LTBLUE, label="Management Net Unsecured Debt ($B)")
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LBL)
ax1.set_ylim(0, 200)
ax1.set_ylabel("Debt Balance ($ Billions)", fontsize=9.5, fontweight="bold")
ax2 = ax1.twinx()
ax2.plot(x, lev_a, color=RED, marker="o", lw=2.2, label="Net Unsecured Debt / Adj. EBITDA (x)")
ax2.axhspan(2.0, 2.25, color=PALE, alpha=0.35, label="Management Target Range (2.0x–2.25x)")
for i, v in enumerate(lev_a):
    ax2.annotate(f"{v:.2f}x", (i, v), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=RED)
ax2.set_ylim(1.2, 3.0)
ax2.set_ylabel("Net Unsecured Leverage (x)", fontsize=9.5, fontweight="bold", color=RED)
ax2.grid(False)
ax1.set_title("Post-Frontier Deleveraging Path Toward <2.0x Net Unsecured Leverage (FY22A–FY30E)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=7.8)
add_footer(fig, "Verizon Form 10-K/10-Q (Q3 2026: 2.34x), Model Projections [ASSUMPTION] — Incorporates Frontier debt & $26B buybacks")
save_fig(fig, "chart_16_deleveraging_trajectory.png")
log_chart("chart_16_deleveraging_trajectory.png", "Balance Sheet Deleveraging Trajectory", "Balance Sheet & Credit", "VZ Filings & Model")

# ── CHART 17: Bear / Base / Bull Adjusted EBITDA Comparison ──────────────────
f_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
fig, ax = plt.subplots(figsize=(8.0, 4.0))
ax.plot(f_yrs, [x/1000 for x in BULL["adj_ebitda"][5:]], color=GREEN, marker="^", lw=2.3, label="Bull Case ($67.3B FY30E)")
ax.plot(f_yrs, [x/1000 for x in BASE["adj_ebitda"][5:]], color=NAVY, marker="o", lw=2.5, label="Base Case ($60.2B FY30E)")
ax.plot(f_yrs, [x/1000 for x in BEAR["adj_ebitda"][5:]], color=RED, marker="v", lw=2.2, ls="--", label="Bear Case ($51.2B FY30E)")
ax.fill_between(f_yrs, [x/1000 for x in BEAR["adj_ebitda"][5:]], [x/1000 for x in BULL["adj_ebitda"][5:]], color=PALE, alpha=0.30)
for idx_y in [0, 4]:
    for arr, col, dy in [(BULL["adj_ebitda"][5:], GREEN, 7), (BASE["adj_ebitda"][5:], NAVY, 7), (BEAR["adj_ebitda"][5:], RED, -14)]:
        ax.annotate(f"${arr[idx_y]/1000:.1f}B", (idx_y, arr[idx_y]/1000), xytext=(0, dy),
                    textcoords="offset points", ha="center", fontsize=8.2, fontweight="bold", color=col)
ax.set_ylim(46, 72)
ax.set_ylabel("Consolidated Adjusted EBITDA ($B)", fontsize=9.5, fontweight="bold")
ax.set_title("Scenario Analysis: Consolidated Adjusted EBITDA Trajectory (FY26E–FY30E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.5)
add_footer(fig, "Verizon Financial Model Scenarios Tab [ASSUMPTION] — Toggled via Case Selector (1=Bear, 2=Base, 3=Bull)")
save_fig(fig, "chart_17_scenario_revenue_ebitda.png")
log_chart("chart_17_scenario_revenue_ebitda.png", "Bear / Base / Bull Adjusted EBITDA Scenarios", "Scenario Analysis", "VZ Financial Model")

# ── CHART 18: Bear / Base / Bull Management FCF Comparison ───────────────────
fig, ax = plt.subplots(figsize=(8.0, 4.0))
x = np.arange(len(f_yrs))
w = 0.25
ax.bar(x - w, [x_/1000 for x_ in BEAR["mgmt_fcf"][5:]], w, color=RED, alpha=0.85, label="Bear Case ($19.0B FY30E)")
ax.bar(x,     [x_/1000 for x_ in BASE["mgmt_fcf"][5:]], w, color=NAVY, label="Base Case ($26.6B FY30E)")
ax.bar(x + w, [x_/1000 for x_ in BULL["mgmt_fcf"][5:]], w, color=GREEN, alpha=0.85, label="Bull Case ($33.2B FY30E)")
ax.axhline(11.75, color=ORANGE, ls="--", lw=1.4, label="Annual Dividend Requirement (~$11.8B)")
for i in range(5):
    ax.text(i, BASE["mgmt_fcf"][5+i]/1000 + 0.5, f"${BASE['mgmt_fcf'][5+i]/1000:.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(x)
ax.set_xticklabels(f_yrs)
ax.set_ylim(0, 38)
ax.set_ylabel("Management Free Cash Flow ($B)", fontsize=9.5, fontweight="bold")
ax.set_title("Scenario Analysis: Management FCF vs. Dividend Floor (FY26E–FY30E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", ncol=2, fontsize=8)
add_footer(fig, "Verizon Financial Model Scenarios Tab [ASSUMPTION] — Even Bear Case FCF covers dividend >1.6x")
save_fig(fig, "chart_18_scenario_fcf_comparison.png")
log_chart("chart_18_scenario_fcf_comparison.png", "Bear / Base / Bull Management FCF Scenarios", "Scenario Analysis", "VZ Financial Model")

# ── CHART 19: WACC Composition Chart ─────────────────────────────────────────
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.2, 3.8), gridspec_kw={"width_ratios": [1.1, 1.3]})
ax1.pie([54.11, 45.89], labels=["Equity (Market Cap)\n$196.0B (54.1%)", "Total Gross Debt\n$166.2B (45.9%)"],
        colors=[NAVY, LTBLUE], startangle=90, wedgeprops={"edgecolor": "white", "linewidth": 2},
        textprops={"fontsize": 8.5, "fontweight": "bold"})
ax1.set_title("Gross-Cap Weights\n(Total Cap: $362.3B)", fontsize=10, fontweight="bold", color=NAVY)

w_labels = ["Risk-Free\n(10Y UST)", "Equity Risk\n(βL×ERP)", "Cost of\nEquity (Ke)", "After-Tax\nDebt (Kd)", "Blended\nWACC"]
w_vals = [4.92, 4.84, 9.76, 4.64, 7.41]
w_cols = [GRAY, LTBLUE, BLUE, ORANGE, NAVY]
bars = ax2.bar(w_labels, w_vals, color=w_cols, width=0.55)
for b, v in zip(bars, w_vals):
    ax2.text(b.get_x() + b.get_width()/2, v + 0.25, f"{v:.2f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.set_ylim(0, 11.5)
ax2.set_ylabel("Rate (%)", fontsize=9, fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_title("WACC Component Build (7.41%)", fontsize=10, fontweight="bold", color=NAVY)
ax2.tick_params(axis="x", labelsize=8)
fig.suptitle("Gross-Capitalization WACC Build (E + D + P; Hamada Re-Levered βL = 0.880)", fontsize=11, fontweight="bold", color=NAVY, y=1.02)
add_footer(fig, "Yahoo Finance (^TNX 4.92% on 2026-11-30), Verizon Q3 2026 10-Q, Equity Research WACC Tab [ASSUMPTION]")
save_fig(fig, "chart_19_wacc_composition.png")
log_chart("chart_19_wacc_composition.png", "Gross-Capitalization WACC Composition Build", "Valuation Analysis / WACC", "VZ Model WACC Tab")

# ── CHART 20: DCF Enterprise Value to Equity Value Bridge Waterfall ──────────
steps = ["PV of 5Y\nUFCFs", "PV of Term.\nValue (77.2%)", "Implied\nEV", "Less:\nGross Debt", "Less:\nNCI", "Plus: Cash\n& Eq Inv", "Implied\nEquity Val"]
deltas = [104.12, 353.31, 457.43, -166.23, -1.31, 5.29, 295.18]
bottoms = [0, 104.12, 0, 291.20, 289.89, 289.89, 0]
heights = [104.12, 353.31, 457.43, 166.23, 1.31, 5.29, 295.18]
wcols   = [BLUE, LTBLUE, NAVY, RED, RED, GREEN, GREEN]
fig, ax = plt.subplots(figsize=(8.2, 4.2))
bars = ax.bar(steps, heights, bottom=bottoms, color=wcols, width=0.56, edgecolor="white")
for i, (h, b, d) in enumerate(zip(heights, bottoms, deltas)):
    y_pos = b + h + 8
    lbl = f"${d:,.1f}B" if d >= 0 else f"-${abs(d):,.1f}B"
    if i == 6:
        lbl = f"$295.2B\n($71.15/sh)"
    ax.text(i, y_pos, lbl, ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY if d >= 0 else RED)
ax.set_ylim(0, 525)
ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
ax.set_title("Base Case DCF Valuation Bridge: Enterprise Value ($457.4B) to Equity Value ($71.15/sh)", fontsize=10.5, fontweight="bold", color=NAVY, pad=10)
ax.tick_params(axis="x", labelsize=8.2)
add_footer(fig, "Verizon Financial Model DCF Tab (Base Case: 7.41% WACC, 1.50% g, 4,148.6M TSM Diluted Shares) [ASSUMPTION]")
save_fig(fig, "chart_20_dcf_ev_to_equity_bridge.png")
log_chart("chart_20_dcf_ev_to_equity_bridge.png", "DCF Enterprise Value to Implied Equity Value Bridge", "Valuation Analysis / DCF", "VZ Model DCF Tab")

# ── CHART 28 (PRIORITY): DCF 5x5 Sensitivity Heatmap (Formatted Floats!) ─────
grid = np.array(BASE["sens1_grid"])
w_lbls = [f"{w*100:.2f}%" for w in BASE["sens1_wacc"]]
g_lbls = [f"{g*100:.2f}%" for g in BASE["sens1_g"]]
fig, ax = plt.subplots(figsize=(7.6, 4.4))
sns.heatmap(grid, annot=True, fmt=".2f", cmap="RdYlGn", center=47.25,
            xticklabels=g_lbls, yticklabels=w_lbls, linewidths=1.2, linecolor="white",
            annot_kws={"size": 9.5, "weight": "bold"}, cbar_kws={"label": "Implied Share Price ($ USD)"}, ax=ax)
# Prepend $ to every annotation cleanly
for txt in ax.texts:
    txt.set_text(f"${txt.get_text()}")
# Highlight Base Case center cell (row 2, col 2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=9.5, fontweight="bold", labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=9.5, fontweight="bold", labelpad=8)
ax.set_title("DCF Valuation Sensitivity: WACC vs. Terminal Growth Rate (Base Center: $71.15 | Spot: $47.25)", fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
add_footer(fig, "Verizon Financial Model DCF Tab Live SUMPRODUCT Grid — All 25 cells exceed $47.25 spot price")
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
log_chart("chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth)", "Valuation Analysis / DCF", "VZ Model DCF Tab")

# ── CHART 29: Comparable Companies Multiples & Dividend Yield ────────────────
p_names = []
p_ev_eb = []
p_eb_m  = []
p_fpe   = []
p_divy  = []
for r in range(6, 16):
    p_names.append(ws_comps.cell(r, 2).value)
    p_ev_eb.append(ws_comps.cell(r, 12).value)
    p_eb_m.append(ws_comps.cell(r, 10).value * 100)
    v_pe = ws_comps.cell(r, 13).value
    p_fpe.append(v_pe if isinstance(v_pe, (int, float)) else None)
    p_divy.append(ws_comps.cell(r, 14).value * 100)
# Add VZ
p_names.append("VZ")
p_ev_eb.append(ws_comps.cell(23, 12).value)
p_eb_m.append(ws_comps.cell(23, 10).value * 100)
p_fpe.append(ws_comps.cell(23, 13).value)
p_divy.append(ws_comps.cell(23, 14).value * 100)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
# Left: EV/LTM EBITDA horizontal bar sorted
order = np.argsort(p_ev_eb)
s_names = [p_names[i] for i in order]
s_vals  = [p_ev_eb[i] for i in order]
s_cols  = [RED if n == "VZ" else (BLUE if n in ("T", "TMUS") else LTBLUE) for n in s_names]
ax1.barh(s_names, s_vals, color=s_cols, height=0.62)
med_eb = ws_comps.cell(19, 12).value
ax1.axvline(med_eb, color=NAVY, ls="--", lw=1.4, label=f"Peer Median: {med_eb:.2f}x")
for i, v in enumerate(s_vals):
    ax1.text(v + 0.12, i, f"{v:.1f}x", va="center", fontsize=7.8, fontweight="bold", color=RED if s_names[i]=="VZ" else NAVY)
ax1.set_xlim(0, 10.6)
ax1.set_xlabel("EV / LTM EBITDA (x)", fontsize=9, fontweight="bold")
ax1.set_title("EV / LTM EBITDA vs. Global Peers", fontsize=9.8, fontweight="bold", color=NAVY)
ax1.legend(loc="lower right", fontsize=7.8)

# Right: Forward P/E vs Dividend Yield scatter
for n, pe, dy in zip(p_names, p_fpe, p_divy):
    if pe is None: continue
    col = RED if n == "VZ" else (NAVY if n in ("T", "TMUS") else LTBLUE)
    sz = 110 if n == "VZ" else 60
    ax2.scatter(pe, dy, color=col, s=sz, zorder=5 if n=="VZ" else 3, edgecolors="white")
    ax2.annotate(n, (pe, dy), xytext=(5, 3), textcoords="offset points", fontsize=7.8, fontweight="bold" if n=="VZ" else "normal", color=col)
ax2.axvline(ws_comps.cell(19, 13).value, color=GRAY, ls=":", lw=1.1, label=f"Peer Med P/E: {ws_comps.cell(19, 13).value:.1f}x")
ax2.set_xlabel("Forward P/E (x)", fontsize=9, fontweight="bold")
ax2.set_ylabel("Dividend Yield (%)", fontsize=9, fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax2.set_title("Forward P/E vs. Cash Dividend Yield", fontsize=9.8, fontweight="bold", color=NAVY)
ax2.legend(loc="upper right", fontsize=7.8)
fig.suptitle("Comparable Company Benchmarking: Verizon Trades at a Discount Despite Top-Tier 5.99% Yield", fontsize=10.2, fontweight="bold", color=NAVY, y=1.02)
add_footer(fig, "Yahoo Finance Live Market Data (2026-11-30), Verizon Model Comps Tab (VZ EV/EBITDA on GAAP basis; 6.8x Adjusted)")
save_fig(fig, "chart_29_comps_ev_ebitda_vs_margin.png")
log_chart("chart_29_comps_ev_ebitda_vs_margin.png", "Peer Valuation Benchmarking (EV/EBITDA & P/E vs. Yield)", "Valuation Analysis / Comps", "Yahoo Finance & VZ Comps Tab")

# ── CHART 32 (PRIORITY): Valuation Football Field ────────────────────────────
ff_labels = [
    "52-Week Trading Range",
    "Dividend Yield Cross-Check\n(6.25% – 4.75% Yield)",
    "Trading Comps: Forward P/E\n(25th – 75th: 10.5x – 11.5x)",
    "Trading Comps: EV/EBITDA\n(25th – 75th: 6.4x – 8.2x)",
    "DCF Exit Multiple Cross-Check\n(7.0x – 8.0x / ±50bps WACC)",
    "DCF Perpetuity Growth (Primary)\n(1.25% – 1.75% g / ±50bps WACC)",
    "Bear / Base / Bull Blended\n(Scenario Valuation Range)",
]
ff_lows  = [38.68, 46.20, 53.81, 44.92, 55.11, 59.52, 43.70]
ff_mids  = [47.25, 55.00, 54.58, 61.78, 62.10, 71.15, 64.67]
ff_highs = [51.68, 60.79, 59.37, 69.67, 69.39, 86.15, 85.54]
ff_cols  = [LGRAY, LTBLUE, BLUE, BLUE, LTBLUE, NAVY, GREEN]

fig, ax = plt.subplots(figsize=(8.4, 4.6))
y_pos = np.arange(len(ff_labels))
for i in range(len(ff_labels)):
    ax.barh(y_pos[i], ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], alpha=0.88, edgecolor=NAVY, lw=0.8)
    ax.plot(ff_mids[i], y_pos[i], marker="D", color="white", markeredgecolor=NAVY, markersize=6, zorder=5)
    ax.text(ff_lows[i] - 0.8, y_pos[i], f"${ff_lows[i]:.2f}", va="center", ha="right", fontsize=8, fontweight="bold", color=GRAY)
    ax.text(ff_highs[i] + 0.8, y_pos[i], f"${ff_highs[i]:.2f}", va="center", ha="left", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(47.25, color=RED, ls="--", lw=1.8, label="Current Spot Price: $47.25 (2026-11-30)")
ax.axvline(65.00, color=GREEN, ls="-", lw=2.0, label="12-Month Target Price: $65.00 (+37.6%)")
ax.set_yticks(y_pos)
ax.set_yticklabels(ff_labels, fontsize=8.3, fontweight="bold")
ax.set_xlim(30, 96)
ax.set_xlabel("Implied Equity Value Per Share ($ USD)", fontsize=9.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Verizon (NYSE: VZ) Valuation Football Field — Converging on $65.00 Target (+37.6% / +43.6% Total)", fontsize=10.3, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.2, frameon=True)
add_footer(fig, "Verizon Financial Model Valuation Summary Tab (50% DCF / 25% EV/EBITDA / 25% Forward P/E) [ASSUMPTION]")
save_fig(fig, "chart_32_valuation_football_field.png")
log_chart("chart_32_valuation_football_field.png", "Valuation Football Field Summary", "Valuation Analysis / Reconciliation", "VZ Model Valuation Summary Tab")

# ── WRITE chart_index.txt ────────────────────────────────────────────────────
lines = [
    "VERIZON COMMUNICATIONS INC. (NYSE: VZ) — INSTITUTIONAL CHART INDEX",
    "Date: 2026-11-30 | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    f"Total Generated Charts: {len(index_rows)} (All 300 DPI PNGs sourced strictly from SEC filings, yfinance & VZ_Financial_Model_2026-11-30.xlsx)",
    "=" * 100,
    "",
]
for idx, (fn, title, sec, src) in enumerate(index_rows, 1):
    lines.append(f"Figure {idx:02d} | {fn}")
    lines.append(f"          Title:   {title}")
    lines.append(f"          Section: {sec}")
    lines.append(f"          Source:  {src}")
    lines.append("")

lines.extend([
    "=" * 100,
    "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION RULE COMPLIANCE):",
    "- chart_04_revenue_by_geography_stacked_bar.png: OMITTED because Verizon does not disaggregate domestic vs.",
    "  international revenue in its ASC 280 footnote (>95% U.S.-based; 89% U.S. FTEs; international wireline",
    "  unit classified held-for-sale into BT Group JV in Q2 2026).",
    "- SaaS/Cohort charts: OMITTED as non-applicable to telecom carrier primary disclosures.",
])
(CHART_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"Generated {len(index_rows)} institutional 300 DPI PNG charts + chart_index.txt in {CHART_DIR}")
