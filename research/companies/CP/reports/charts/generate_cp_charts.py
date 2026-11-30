#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Suite Generator for CPKC (NYSE: CP / TSX: CP.TO)
Reads live cached values from CP_Financial_Model_2026-11-28.xlsx and verified market JSONs.
"""

import json
from pathlib import Path
import numpy as np
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
from datetime import datetime
import seaborn as sns

# Styling — Institutional Navy/Steel Palette
plt.rcParams.update({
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
})

NAVY = "#1F4E79"
STEEL = "#2E75B6"
LTBLUE = "#6BAED6"
PALE = "#BDD7EE"
SLATE = "#595959"
GREEN = "#2E7D32"
RED = "#C00000"
AMBER = "#D97706"
TEAL = "#0D9488"
PURPLE = "#6D28D9"

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/CP")
MODEL_PATH = ROOT / "models/CP_Financial_Model_2026-11-28.xlsx"
CHART_DIR = ROOT / "reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

price_hist = json.loads((ROOT / "data/price_history_2y.json").read_text())

# Helper to pull annual series (exclude LTM Col 6 for clean annual charts: cols 3,4,5,7,8,9,10,11,12)
ANN_COLS = [3, 4, 5, 7, 8, 9, 10, 11, 12]
ANN_LABELS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def row_series(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value) if isinstance(ws.cell(row, c).value, (int, float)) else np.nan for c in cols]

def save_fig(fig, fname, src_note):
    fig.text(0.01, 0.008, f"Source: {src_note}", fontsize=7.5, color="#595959", style="italic")
    fig.tight_layout(rect=[0, 0.03, 1, 0.96])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, facecolor="white")
    plt.close(fig)
    return out

index_entries = []
def log_chart(num, fname, title, src):
    index_entries.append((num, fname, title, src))
    print(f"Generated {fname}")

# =============================================================================
# CHART 01: Stock Price Performance (24M Rebased vs S&P 500, CNI, UNP) — Page 1
# =============================================================================
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 4.6), gridspec_kw={"height_ratios": [3.3, 1]}, sharex=True)
cp_dates = sorted(price_hist["CP"].keys())
dates_dt = [datetime.strptime(d, "%Y-%m-%d") for d in cp_dates]

def rebased(tkr, dates):
    dmap = price_hist[tkr]
    vals = []
    last = None
    for d in dates:
        if d in dmap:
            last = dmap[d]["close"]
        vals.append(last)
    base = next(v for v in vals if v is not None)
    return [100.0 * (v / base) if v is not None else np.nan for v in vals]

ax1.plot(dates_dt, rebased("CP", cp_dates), color=NAVY, lw=2.2, label="CPKC (NYSE: CP)")
ax1.plot(dates_dt, rebased("^GSPC", cp_dates), color=SLATE, lw=1.4, ls="--", label="S&P 500")
ax1.plot(dates_dt, rebased("CNI", cp_dates), color=AMBER, lw=1.3, alpha=0.9, label="CN Rail (CNI)")
ax1.plot(dates_dt, rebased("UNP", cp_dates), color=TEAL, lw=1.3, alpha=0.9, label="Union Pacific (UNP)")
ax1.axhline(100, color="#999999", lw=0.7, ls=":")
ax1.set_title("CPKC (NYSE: CP) 24-Month Indexed Stock Performance vs. S&P 500 & Rail Peers (Base = 100)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax1.set_ylabel("Indexed Price (Nov 2024 = 100)", fontsize=9)
ax1.legend(loc="upper left", frameon=True, fontsize=8, ncol=2)
# Annotate latest price
last_cp_reb = rebased("CP", cp_dates)[-1]
ax1.annotate(f"CP: $93.94\n({last_cp_reb-100:+.1f}%)", xy=(dates_dt[-1], last_cp_reb),
             xytext=(-78, -22), textcoords="offset points", fontsize=8, fontweight="bold", color=NAVY,
             bbox=dict(boxstyle="round,pad=0.25", fc=PALE, ec=NAVY, lw=0.8),
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))

vols = [price_hist["CP"][d]["volume"] / 1e6 for d in cp_dates]
ax2.bar(dates_dt, vols, width=2.0, color=LTBLUE, alpha=0.85)
ax2.set_ylabel("Vol (M)", fontsize=8)
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
plt.setp(ax2.get_xticklabels(), fontsize=8)
save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily adjusted closes through November 27, 2026 (NYSE: CP = US$93.94; TSX: CP.TO = C$133.89).")
log_chart(1, "chart_01_stock_price_performance.png", "CPKC 24-Month Stock Price Performance vs. S&P 500 & Class I Rail Peers", "Yahoo Finance (Nov 27, 2026)")

# =============================================================================
# CHART 02: Total Revenue Trajectory & YoY Growth (FY23A–FY31E)
# =============================================================================
rev_tot = [v / 1000.0 for v in row_series(ws_is, 8)]
rev_g = [np.nan] + [v * 100.0 for v in row_series(ws_is, 9)[1:]]
fig, ax1 = plt.subplots(figsize=(8.0, 4.4))
colors = [NAVY]*3 + [STEEL]*6
bars = ax1.bar(ANN_LABELS, rev_tot, color=colors, width=0.58, edgecolor="white")
for b, v in zip(bars, rev_tot):
    ax1.text(b.get_x() + b.get_width()/2, v + 0.35, f"C${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Total Revenues (CAD Billions)", fontsize=9.5, color=NAVY, fontweight="bold")
ax1.set_ylim(0, 25.5)
ax1.axvline(2.5, color="#888888", ls="--", lw=1.0)
ax1.text(2.6, 23.8, "Forecast [ASSUMPTION] →", fontsize=8, color=SLATE, style="italic")

ax2 = ax1.twinx()
ax2.plot(ANN_LABELS[1:], rev_g[1:], color=AMBER, marker="o", lw=2.0, markersize=5.5, label="YoY Growth (%)")
for x, g in zip(ANN_LABELS[1:], rev_g[1:]):
    ax2.text(x, g + 1.0, f"{g:.1f}%", ha="center", va="bottom", fontsize=7.8, color=AMBER, fontweight="bold")
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, color=AMBER, fontweight="bold")
ax2.set_ylim(0, 22)
ax2.grid(False)
ax1.set_title("CPKC Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E, CAD Billions)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_02_revenue_trajectory.png", "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION] (Base Case).")
log_chart(2, "chart_02_revenue_trajectory.png", "Consolidated Revenue Trajectory & YoY Growth (FY23A–FY31E)", "FY2025 10-K, Q3 2026 10-Q, Draft Model")

# =============================================================================
# CHART 03 (PRIORITY): Revenue by Commodity Group (Stacked Area, FY23A–FY31E)
# =============================================================================
bulk = [(ws_rev.cell(6,c).value + ws_rev.cell(7,c).value + ws_rev.cell(8,c).value + ws_rev.cell(9,c).value)/1e3 for c in ANN_COLS]
merch = [(ws_rev.cell(10,c).value + ws_rev.cell(11,c).value + ws_rev.cell(12,c).value + ws_rev.cell(13,c).value)/1e3 for c in ANN_COLS]
interm = [ws_rev.cell(14,c).value/1e3 for c in ANN_COLS]
nonfr = [ws_rev.cell(16,c).value/1e3 for c in ANN_COLS]

fig, ax = plt.subplots(figsize=(8.0, 4.5))
x = np.arange(len(ANN_LABELS))
ax.stackplot(x, bulk, merch, interm, nonfr,
             labels=["Bulk (Grain, Coal, Potash, Fert.)", "Merchandise (ECP, MMCP, Auto, Forest)", "Intermodal (MMX, SMX, Ports)", "Non-Freight"],
             colors=[NAVY, STEEL, TEAL, PALE], alpha=0.92)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=8.5)
ax.set_ylabel("Revenues (CAD Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 24.5)
ax.axvline(2.5, color="white", ls="--", lw=1.3)
ax.text(2.6, 22.8, "Forecast [ASSUMPTION] →", fontsize=8, color=SLATE, style="italic")
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
ax.set_title("CPKC Revenue by Freight Category — Stacked Area (FY2023A–FY2031E, CAD Billions)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "CPKC FY2025 Form 10-K (Note 4), Q3 2026 Form 10-Q (Note 3), internal draft model [ASSUMPTION].")
log_chart(3, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Freight Category — Stacked Area (FY23A–FY31E)", "FY2025 10-K Note 4, Draft Model")

# =============================================================================
# CHART 04 (PRIORITY): Revenue by Geography (Stacked Bar, Canada/US/Mexico)
# =============================================================================
can = [v/1e3 for v in row_series(ws_rev, 35)]
us  = [v/1e3 for v in row_series(ws_rev, 36)]
mex = [v/1e3 for v in row_series(ws_rev, 37)]

fig, ax = plt.subplots(figsize=(8.0, 4.5))
ax.bar(ANN_LABELS, can, label="Canada", color=NAVY, width=0.58)
ax.bar(ANN_LABELS, us, bottom=can, label="United States", color=STEEL, width=0.58)
ax.bar(ANN_LABELS, mex, bottom=np.array(can)+np.array(us), label="Mexico", color=TEAL, width=0.58)
for i in range(len(ANN_LABELS)):
    tot = can[i] + us[i] + mex[i]
    ax.text(i, tot + 0.35, f"C${tot:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i, can[i]/2, f"{can[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.text(i, can[i]+us[i]/2, f"{us[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
    ax.text(i, can[i]+us[i]+mex[i]/2, f"{mex[i]/tot*100:.0f}%", ha="center", va="center", fontsize=7.2, color="white", fontweight="bold")
ax.axvline(2.5, color="#888888", ls="--", lw=1.0)
ax.set_ylabel("Revenues (CAD Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 24.8)
ax.legend(loc="upper left", ncol=3, fontsize=8.5, frameon=True)
ax.set_title("CPKC Tri-National Revenue by Geography: Canada, U.S. & Mexico (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "CPKC FY2025 Form 10-K (Note 28: Geographic Information), internal draft model [ASSUMPTION].")
log_chart(4, "chart_04_revenue_by_geography_stacked_bar.png", "Tri-National Revenue by Geography: Canada, U.S. & Mexico", "FY2025 10-K Note 28, Draft Model")

# =============================================================================
# CHART 05: LTM Q3 2026 Commodity Revenue Mix & 9M 2026 YoY Growth
# =============================================================================
comm_names = [ws_rev.cell(r, 1).value for r in range(6, 15)]
comm_ltm = [ws_rev.cell(r, 6).value for r in range(6, 15)]
# 9M 2026 YoY % verified from Q3 2026 10-Q Note 3
comm_9m_yoy = [20.9, -10.3, 5.1, 4.1, -2.5, 3.2, 10.7, 8.5, 10.0]
order = np.argsort(comm_ltm)
names_s = [comm_names[i] for i in order]
vals_s = [comm_ltm[i] for i in order]
yoy_s = [comm_9m_yoy[i] for i in order]

fig, ax = plt.subplots(figsize=(8.2, 4.6))
bcolors = [NAVY if v > 2500 else (STEEL if v > 1200 else LTBLUE) for v in vals_s]
bars = ax.barh(names_s, vals_s, color=bcolors, height=0.62)
for b, v, g in zip(bars, vals_s, yoy_s):
    g_col = GREEN if g >= 0 else RED
    ax.text(v + 45, b.get_y() + b.get_height()/2, f"C${v:,.0f}M  ({g:+.1f}% 9M26)", va="center", fontsize=8.2, fontweight="bold", color=g_col)
ax.set_xlim(0, 4750)
ax.set_xlabel("LTM Q3 2026 Freight Revenues (CAD Millions)", fontsize=9.5, fontweight="bold")
ax.set_title("CPKC Freight Revenue by Commodity (LTM Q3 2026A) & 9M 2026 YoY Growth", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_05_commodity_mix_ltm.png", "CPKC FY2025 Form 10-K (Note 4) & Q3 2026 Form 10-Q (Note 3, filed Oct 29, 2026).")
log_chart(5, "chart_05_commodity_mix_ltm.png", "Freight Revenue by Commodity (LTM Q3 2026) & 9M 2026 Growth", "Q3 2026 10-Q Note 3")

# =============================================================================
# CHART 06: CPKC Corporate Milestones Timeline (1881–2027)
# =============================================================================
milestones = [
    (1881, "CP Incorporated\n(Last Spike 1885)"),
    (1997, "KCS Acquires\nMexico Concession"),
    (2012, "PSR Turnaround\n(Harrison / Creel)"),
    (2017, "Keith Creel\nNamed CEO"),
    (2023, "US$31B KCS\nControl Date (Apr)"),
    (2024, "2nd Laredo Bridge\nSpan Opens (Dec)"),
    (2025, "PCRC Sale (C$493M)\n& TCRC 4-Yr Deal"),
    (2026, "S&P Upgrade A-\n& EVR 5-Yr Coal"),
]
fig, ax = plt.subplots(figsize=(8.4, 3.6))
xs = np.arange(len(milestones))
ax.hlines(0, -0.4, len(milestones)-0.6, color=NAVY, lw=2.5)
for i, (yr, desc) in enumerate(milestones):
    y_off = 0.55 if i % 2 == 0 else -0.55
    va = "bottom" if y_off > 0 else "top"
    ax.plot(i, 0, "o", markersize=10, color=TEAL if yr >= 2023 else NAVY, markeredgecolor="white", markeredgewidth=1.5, zorder=5)
    ax.vlines(i, 0, y_off * 0.72, color=STEEL, lw=1.1, ls="--")
    ax.text(i, y_off * 0.80, f"{yr}\n{desc}", ha="center", va=va, fontsize=8, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.3", fc=PALE if yr >= 2023 else "#F4F7FA", ec=STEEL, lw=0.7))
ax.set_ylim(-1.35, 1.35)
ax.set_xlim(-0.7, len(milestones)-0.3)
ax.axis("off")
ax.set_title("CPKC Strategic Evolution & Post-Merger Execution Milestones (1881–2026)", fontsize=11, fontweight="bold", color=NAVY, pad=6)
save_fig(fig, "chart_06_company_milestones_timeline.png", "CPKC Form 10-K filings, press releases, and S&P Global Ratings (Nov 24, 2026).")
log_chart(6, "chart_06_company_milestones_timeline.png", "CPKC Strategic Evolution & Merger Milestones (1881–2026)", "SEC Filings & Company IR")

# =============================================================================
# CHART 07: RTMs & Freight Revenue per RTM Yield (FY24A–FY31E)
# =============================================================================
rtm_cols = [4, 5, 7, 8, 9, 10, 11, 12]
rtm_lbls = ["FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
rtms = [ws_rev.cell(47, c).value / 1e3 for c in rtm_cols]  # Billions of RTMs
ylds = [ws_rev.cell(48, c).value for c in rtm_cols]        # CAD cents / RTM

fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
bars = ax1.bar(rtm_lbls, rtms, color=[NAVY]*2 + [STEEL]*6, width=0.55)
for b, v in zip(bars, rtms):
    ax1.text(b.get_x()+b.get_width()/2, v + 3, f"{v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Revenue Ton-Miles (Billions)", fontsize=9.5, color=NAVY, fontweight="bold")
ax1.set_ylim(0, 310)
ax1.axvline(1.5, color="#888888", ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.plot(rtm_lbls, ylds, color=GREEN, marker="s", lw=2.2, markersize=5.5, label="Freight Rev / RTM (CAD¢)")
for i, y in enumerate(ylds):
    ax2.text(i, y + 0.14, f"{y:.2f}¢", ha="center", va="bottom", fontsize=7.8, color=GREEN, fontweight="bold")
ax2.set_ylabel("Freight Revenue per RTM (CAD Cents)", fontsize=9.5, color=GREEN, fontweight="bold")
ax2.set_ylim(5.5, 8.8)
ax2.grid(False)
ax1.set_title("CPKC Volume Growth (RTMs) & Core Pricing Yield Trajectory (FY2024A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_07_rtm_yield_trends.png", "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
log_chart(7, "chart_07_rtm_yield_trends.png", "Volume Growth (RTMs) & Freight Revenue per RTM Yield (FY24A–FY31E)", "FY2025 10-K & Draft Model")

# =============================================================================
# CHART 08: PSR Operational Execution Dashboard (Q3 2025 vs. Q3 2026)
# =============================================================================
fig, axes = plt.subplots(1, 5, figsize=(8.4, 3.6))
kpi_specs = [
    ("Train Speed\n(mph)", [19.0, 20.5], "+8%", GREEN),
    ("Terminal Dwell\n(hours)", [10.1, 9.4], "-7%", GREEN),
    ("Loco. Prod.\n(GTMs/HP)", [163, 169], "+4%", GREEN),
    ("Fuel Efficiency\n(gal/1k GTM)", [1.021, 0.990], "-3%", GREEN),
    ("FRA Train Acc.\n(/M train-mi)", [1.15, 0.46], "-60%", GREEN),
]
for ax, (title, vals, badge, bcol) in zip(axes, kpi_specs):
    bs = ax.bar(["Q3 25", "Q3 26"], vals, color=[LTBLUE, NAVY], width=0.55)
    for b, v in zip(bs, vals):
        fmt = f"{v:.3f}" if v < 1.1 and "Fuel" in title else (f"{v:.2f}" if v < 5 else f"{v:.1f}" if v < 50 else f"{v:.0f}")
        ax.text(b.get_x()+b.get_width()/2, v*1.03, fmt, ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(vals)*1.32)
    ax.set_title(title, fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(0.5, 0.90, badge, transform=ax.transAxes, ha="center", fontsize=8.5, fontweight="bold", color=bcol,
            bbox=dict(boxstyle="round,pad=0.2", fc="#E8F5E9", ec=bcol, lw=0.7))
    ax.tick_params(axis="y", labelsize=7.5)
    ax.tick_params(axis="x", labelsize=8)
fig.suptitle("CPKC Precision Scheduled Railroading (PSR) Operational Momentum (Q3 2025 vs. Q3 2026)", fontsize=10.5, fontweight="bold", color=NAVY, y=0.98)
save_fig(fig, "chart_08_psr_operating_kpis.png", "CPKC Q3 2026 Earnings Release Exhibit 99.1 — Summary of Rail Data (Oct 28, 2026). Note: FRA personal injuries rose +20% to 1.12.")
log_chart(8, "chart_08_psr_operating_kpis.png", "PSR Operational Execution Dashboard (Q3 2025 vs. Q3 2026)", "Q3 2026 Earnings Release Ex 99.1")

# =============================================================================
# CHART 09: GAAP Operating Ratio vs. Core Adjusted Operating Ratio (FY23A–FY31E)
# =============================================================================
gaap_or = [v * 100 for v in row_series(ws_is, 19)]
core_or = [v * 100 for v in row_series(ws_is, 41)]

fig, ax = plt.subplots(figsize=(8.0, 4.4))
ax.plot(ANN_LABELS, gaap_or, color=NAVY, marker="o", lw=2.3, markersize=6, label="GAAP Operating Ratio (Reported)")
ax.plot(ANN_LABELS, core_or, color=TEAL, marker="s", lw=2.3, ls="--", markersize=6, label="Core Adjusted OR (Non-GAAP, ex-KCS PA)")
for i, (g, c) in enumerate(zip(gaap_or, core_or)):
    ax.text(i, g + 0.55, f"{g:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i, c - 1.05, f"{c:.1f}%", ha="center", va="top", fontsize=7.8, fontweight="bold", color=TEAL)
ax.axhline(60.0, color=AMBER, lw=1.0, ls=":", label="60.0% Best-in-Class Benchmark")
ax.axvline(2.5, color="#888888", ls="--", lw=1.0)
ax.set_ylim(51, 69)
ax.set_ylabel("Operating Ratio (% — Lower is Better)", fontsize=9.5, fontweight="bold")
ax.legend(loc="upper right", fontsize=8.2, frameon=True)
ax.set_title("CPKC GAAP vs. Core Adjusted Operating Ratio Trajectory (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_09_operating_ratio_trajectory.png", "CPKC FY2025 10-K, Q3 2026 Ex 99.1, internal draft model [ASSUMPTION]. GAAP & Non-GAAP explicitly separated.")
log_chart(9, "chart_09_operating_ratio_trajectory.png", "GAAP vs. Core Adjusted Operating Ratio Trajectory (FY23A–FY31E)", "FY2025 10-K, Q3 2026 Ex 99.1, Model")

# =============================================================================
# CHART 10: Operating Expense Structure (% of Revenue, FY24A–FY31E)
# =============================================================================
opex_cols = [4, 5, 7, 8, 9, 10, 11, 12]
opex_lbls = ["FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
comp_p = [ws_is.cell(11,c).value/ws_is.cell(8,c).value*100 for c in opex_cols]
fuel_p = [ws_is.cell(12,c).value/ws_is.cell(8,c).value*100 for c in opex_cols]
da_p   = [ws_is.cell(15,c).value/ws_is.cell(8,c).value*100 for c in opex_cols]
ps_p   = [ws_is.cell(16,c).value/ws_is.cell(8,c).value*100 for c in opex_cols]
oth_p  = [(ws_is.cell(13,c).value+ws_is.cell(14,c).value)/ws_is.cell(8,c).value*100 for c in opex_cols]

fig, ax = plt.subplots(figsize=(8.0, 4.4))
b1 = np.array(comp_p)
b2 = b1 + np.array(fuel_p)
b3 = b2 + np.array(ps_p)
b4 = b3 + np.array(da_p)
ax.bar(opex_lbls, comp_p, label="Comp & Benefits", color=NAVY, width=0.56)
ax.bar(opex_lbls, fuel_p, bottom=b1, label="Fuel", color=AMBER, width=0.56)
ax.bar(opex_lbls, ps_p, bottom=b2, label="Purchased Services", color=STEEL, width=0.56)
ax.bar(opex_lbls, da_p, bottom=b3, label="D&A (GAAP)", color=LTBLUE, width=0.56)
ax.bar(opex_lbls, oth_p, bottom=b4, label="Materials & Rents", color=PALE, width=0.56)
for i in range(len(opex_lbls)):
    tot = b4[i] + oth_p[i]
    ax.text(i, tot + 0.8, f"{tot:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.set_ylim(0, 76)
ax.set_ylabel("% of Total Revenues", fontsize=9.5, fontweight="bold")
ax.legend(loc="upper right", ncol=3, fontsize=7.8, frameon=True)
ax.set_title("CPKC Operating Cost Structure Decomposition (% of Revenue, FY2024A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_10_opex_structure_bridge.png", "CPKC FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
log_chart(10, "chart_10_opex_structure_bridge.png", "Operating Expense Structure (% of Revenue, FY24A–FY31E)", "FY2025 10-K & Draft Model")

# =============================================================================
# CHART 11: GAAP EBITDA & EBITDA Margin Trajectory (FY23A–FY31E)
# =============================================================================
ebitda = [v/1e3 for v in row_series(ws_is, 21)]
ebitda_m = [v*100 for v in row_series(ws_is, 22)]

fig, ax1 = plt.subplots(figsize=(8.0, 4.4))
bars = ax1.bar(ANN_LABELS, ebitda, color=[NAVY]*3 + [STEEL]*6, width=0.56)
for b, v in zip(bars, ebitda):
    ax1.text(b.get_x()+b.get_width()/2, v+0.2, f"C${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.set_ylabel("GAAP EBITDA (CAD Billions)", fontsize=9.5, color=NAVY, fontweight="bold")
ax1.set_ylim(0, 14.0)
ax1.axvline(2.5, color="#888888", ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.plot(ANN_LABELS, ebitda_m, color=GREEN, marker="o", lw=2.2, markersize=5.5)
for i, m in enumerate(ebitda_m):
    ax2.text(i, m+0.6, f"{m:.1f}%", ha="center", va="bottom", fontsize=7.8, color=GREEN, fontweight="bold")
ax2.set_ylabel("GAAP EBITDA Margin (%)", fontsize=9.5, color=GREEN, fontweight="bold")
ax2.set_ylim(42, 60)
ax2.grid(False)
ax1.set_title("CPKC GAAP EBITDA & Margin Expansion Trajectory (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_11_ebitda_margin_growth.png", "CPKC FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
log_chart(11, "chart_11_ebitda_margin_growth.png", "GAAP EBITDA & Margin Expansion (FY23A–FY31E)", "FY2025 10-K & Draft Model")

# =============================================================================
# CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow (FY23A–FY31E)
# =============================================================================
cfo = [v/1e3 for v in row_series(ws_cf, 15)]
capex = [-v/1e3 for v in row_series(ws_cf, 18)]
fcf = [v/1e3 for v in row_series(ws_cf, 21)]

fig, ax = plt.subplots(figsize=(8.0, 4.4))
x = np.arange(len(ANN_LABELS))
w = 0.27
ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
ax.bar(x, capex, width=w, color=AMBER, label="Capital Expenditures")
ax.bar(x + w, fcf, width=w, color=GREEN, label="Levered Free Cash Flow (FCF)")
for i, v in enumerate(fcf):
    ax.text(i + w, v + 0.16, f"C${v:.1f}B", ha="center", va="bottom", fontsize=7.3, fontweight="bold", color=GREEN)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS, fontsize=8.5)
ax.axvline(2.5, color="#888888", ls="--", lw=1.0)
ax.set_ylabel("CAD Billions", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 10.5)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
ax.set_title("CPKC Cash Flow Inflection: CFO, CapEx Normalization & Levered FCF (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_12_fcf_capex_conversion.png", "CPKC FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION]. CapEx stabilizes at C$2.65B–C$2.87B.")
log_chart(12, "chart_12_fcf_capex_conversion.png", "CFO, CapEx & Levered Free Cash Flow Trajectory (FY23A–FY31E)", "FY2025 10-K & Draft Model")

# =============================================================================
# CHART 13: Core Adjusted vs. GAAP Diluted EPS & Share Count (FY23A–FY31E)
# =============================================================================
gaap_eps = row_series(ws_is, 36)
core_eps = row_series(ws_is, 43)
shares = row_series(ws_is, 35)

fig, ax1 = plt.subplots(figsize=(8.0, 4.4))
x = np.arange(len(ANN_LABELS))
w = 0.35
ax1.bar(x - w/2, gaap_eps, width=w, color=LTBLUE, label="GAAP Diluted EPS (CAD)")
ax1.bar(x + w/2, core_eps, width=w, color=NAVY, label="Core Adjusted Diluted EPS (CAD)")
for i, v in enumerate(core_eps):
    ax1.text(i + w/2, v + 0.18, f"C${v:.2f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, fontsize=8.5)
ax1.set_ylabel("Diluted EPS (CAD / Share)", fontsize=9.5, color=NAVY, fontweight="bold")
ax1.set_ylim(0, 10.6)
ax1.axvline(2.5, color="#888888", ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.plot(x, shares, color=RED, marker="d", lw=2.0, markersize=5.5, label="WA Diluted Shares (M)")
for i, s in enumerate(shares):
    if i in (0, 2, 3, 5, 8):
        ax2.text(i, s + 9, f"{s:.0f}M", ha="center", va="bottom", fontsize=7.5, color=RED, fontweight="bold")
ax2.set_ylabel("Weighted-Average Diluted Shares (Millions)", fontsize=9.5, color=RED, fontweight="bold")
ax2.set_ylim(720, 990)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8, frameon=True)
ax1.set_title("CPKC GAAP vs. Core Adjusted Diluted EPS & NCIB Share Shrinkage (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_13_eps_and_share_count.png", "CPKC FY2025 10-K, Q3 2026 Ex 99.1, internal draft model [ASSUMPTION].")
log_chart(13, "chart_13_eps_and_share_count.png", "GAAP vs. Core Adjusted Diluted EPS & NCIB Share Count (FY23A–FY31E)", "FY2025 10-K & Draft Model")

# =============================================================================
# CHART 14: Bear / Base / Bull Scenario Comparison (Verified Case 1/2/3 Outputs)
# =============================================================================
fig, (ax1, ax2, ax3) = plt.subplots(1, 3, figsize=(8.4, 3.8))
scens = ["Bear\n(Case 1)", "Base\n(Case 2)", "Bull\n(Case 3)"]
sc_cols = [RED, NAVY, GREEN]

s_rev31 = [18.92, 21.40, 23.57]
s_eps31 = [6.80, 8.65, 10.38]
s_tgt   = [97.29, 123.17, 148.91]

for ax, vals, title, fmt, ylim in [
    (ax1, s_rev31, "FY2031E Revenue\n(CAD Billions)", "C${:.1f}B", 28),
    (ax2, s_eps31, "FY2031E Core Adj. EPS\n(CAD / Share)", "C${:.2f}", 12.5),
    (ax3, s_tgt,   "Blended Target Price\n(TSX: CP.TO, CAD)", "C${:.0f}", 175),
]:
    bs = ax.bar(scens, vals, color=sc_cols, width=0.55)
    for b, v in zip(bs, vals):
        ax.text(b.get_x()+b.get_width()/2, v + ylim*0.025, fmt.format(v), ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, ylim)
    ax.set_title(title, fontsize=9.2, fontweight="bold", color=NAVY)
    if "Target" in title:
        ax.axhline(133.89, color=AMBER, ls="--", lw=1.4, label="Current C$133.89")
        ax.legend(loc="upper left", fontsize=7.5)
fig.suptitle("CPKC Bear / Base / Bull Scenario Comparison (Dynamic Scenarios!Case 1 / 2 / 3)", fontsize=10.8, fontweight="bold", color=NAVY, y=0.98)
save_fig(fig, "chart_14_scenario_comparison.png", "CPKC Integrated Financial Model (Scenarios tab toggle Case=1, 2, 3) [ASSUMPTION]. Current CP.TO = C$133.89.")
log_chart(14, "chart_14_scenario_comparison.png", "Bear / Base / Bull Scenario Comparison (FY31E Metrics & Targets)", "Draft Financial Model")

# =============================================================================
# CHART 15: Balance Sheet Deleveraging (Gross Debt, Net Debt & Net Debt/EBITDA)
# =============================================================================
gdebt = [v/1e3 for v in row_series(ws_bs, 41)]
ndebt = [v/1e3 for v in row_series(ws_bs, 42)]
lev   = row_series(ws_bs, 43)

fig, ax1 = plt.subplots(figsize=(8.0, 4.4))
x = np.arange(len(ANN_LABELS))
w = 0.36
ax1.bar(x - w/2, gdebt, width=w, color=LTBLUE, label="Total Gross Debt (CAD B)")
ax1.bar(x + w/2, ndebt, width=w, color=NAVY, label="Net Debt (CAD B)")
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS, fontsize=8.5)
ax1.set_ylabel("Debt Balances (CAD Billions)", fontsize=9.5, color=NAVY, fontweight="bold")
ax1.set_ylim(0, 31)
ax1.axvline(2.5, color="#888888", ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.plot(x, lev, color=RED, marker="o", lw=2.2, markersize=6, label="Net Debt / GAAP EBITDA (x)")
for i, l in enumerate(lev):
    ax2.text(i, l + 0.14, f"{l:.2f}x", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=RED)
ax2.axhline(2.5, color=GREEN, ls=":", lw=1.2, label="2.5x Target Leverage")
ax2.set_ylabel("Net Debt / GAAP EBITDA (x)", fontsize=9.5, color=RED, fontweight="bold")
ax2.set_ylim(1.0, 4.4)
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=7.8, frameon=True)
ax1.set_title("CPKC Balance Sheet Deleveraging Trajectory (FY2023A–FY2031E; S&P Rated A-)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_15_balance_sheet_deleveraging.png", "CPKC FY2025 10-K, Q3 2026 10-Q (S&P A- upgrade Nov 24, 2026), internal draft model [ASSUMPTION].")
log_chart(15, "chart_15_balance_sheet_deleveraging.png", "Balance Sheet Deleveraging & Net Debt/EBITDA (FY23A–FY31E)", "FY2025 10-K, Q3 2026 10-Q, Model")

# =============================================================================
# CHART 16: Capital Allocation Breakdown (FY24A–FY31E, CAD Billions)
# =============================================================================
cap_cols = [4, 5, 7, 8, 9, 10, 11, 12]
cap_lbls = ["FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
a_capex = [-ws_cf.cell(18, c).value/1e3 for c in cap_cols]
a_div   = [-ws_cf.cell(25, c).value/1e3 for c in cap_cols]
a_buy   = [-ws_cf.cell(26, c).value/1e3 for c in cap_cols]
a_dpay  = [max(0.0, -ws_cf.cell(28, c).value/1e3) for c in cap_cols]

fig, ax = plt.subplots(figsize=(8.0, 4.4))
b1 = np.array(a_capex)
b2 = b1 + np.array(a_div)
b3 = b2 + np.array(a_buy)
ax.bar(cap_lbls, a_capex, label="Capital Expenditures", color=NAVY, width=0.56)
ax.bar(cap_lbls, a_div, bottom=b1, label="Dividends Paid", color=TEAL, width=0.56)
ax.bar(cap_lbls, a_buy, bottom=b2, label="NCIB Share Buybacks", color=STEEL, width=0.56)
ax.bar(cap_lbls, a_dpay, bottom=b3, label="Net Debt Paydown", color=AMBER, width=0.56)
for i in range(len(cap_lbls)):
    tot = b3[i] + a_dpay[i]
    ax.text(i, tot + 0.18, f"C${tot:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax.set_ylabel("Capital Deployed (CAD Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 9.6)
ax.legend(loc="upper left", ncol=2, fontsize=8.2, frameon=True)
ax.set_title("CPKC Capital Allocation: Reinvestment, Buybacks, Dividends & Deleveraging (FY24A–FY31E)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_16_capital_allocation_mix.png", "CPKC FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
log_chart(16, "chart_16_capital_allocation_mix.png", "Capital Allocation Mix: CapEx, Buybacks, Dividends & Debt Paydown", "FY2025 10-K & Draft Model")

# =============================================================================
# CHART 20: Peer Comparison — LTM EV/EBITDA vs. Class I Median
# =============================================================================
peer_rows = list(range(6, 14))
p_tkrs = [ws_comp.cell(r, 2).value for r in peer_rows]
p_eveb = [float(ws_comp.cell(r, 12).value) for r in peer_rows]
c1_med = float(ws_comp.cell(21, 12).value)
ord_p = np.argsort(p_eveb)
p_tkrs_s = [p_tkrs[i] for i in ord_p]
p_eveb_s = [p_eveb[i] for i in ord_p]

fig, ax = plt.subplots(figsize=(8.0, 4.3))
cols_p = [RED if t == "CP" else (NAVY if t in ("CNI","UNP","CSX","NSC") else LTBLUE) for t in p_tkrs_s]
bars = ax.barh(p_tkrs_s, p_eveb_s, color=cols_p, height=0.60)
for b, v in zip(bars, p_eveb_s):
    ax.text(v + 0.25, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.axvline(c1_med, color=AMBER, ls="--", lw=1.6, label=f"Pure Class I Rail Median ({c1_med:.1f}x)")
ax.set_xlim(0, 23.0)
ax.set_xlabel("LTM EV / EBITDA (x, FX-Normalized USD Basis)", fontsize=9.5, fontweight="bold")
ax.legend(loc="lower right", fontsize=8.5, frameon=True)
ax.set_title("North American Rail & Freight Peers: LTM EV/EBITDA Valuation Benchmarking", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_20_peer_ev_ebitda_comparison.png", "Yahoo Finance (Nov 27, 2026) & CPKC Draft Model (CAD financials normalized at 1.4248 USD/CAD).")
log_chart(17, "chart_20_peer_ev_ebitda_comparison.png", "Peer Benchmarking: LTM EV/EBITDA vs. Pure Class I Rail Median", "Yahoo Finance (Nov 27, 2026) & Model")

# =============================================================================
# CHART 21: Peer Valuation vs. Profitability Scatter (Op. Margin vs. EV/EBITDA)
# =============================================================================
p_opm = [float(ws_comp.cell(r, 10).value)*100 for r in peer_rows]
p_mcap = [float(ws_comp.cell(r, 4).value)/1e3 for r in peer_rows]

fig, ax = plt.subplots(figsize=(8.0, 4.4))
for t, om, evm, mc in zip(p_tkrs, p_opm, p_eveb, p_mcap):
    c = RED if t == "CP" else (NAVY if t in ("CNI","UNP","CSX","NSC") else TEAL)
    sz = max(70, mc * 2.2)
    ax.scatter(om, evm, s=sz, color=c, alpha=0.85, edgecolors="white", linewidth=1.2, zorder=5)
    dx, dy = (1.1, 0.35) if t != "UNP" else (-3.8, 0.55)
    ax.annotate(f"{t}\n({evm:.1f}x)", (om, evm), xytext=(om+dx, evm+dy), fontsize=8.2, fontweight="bold", color=c)
ax.set_xlabel("LTM Operating Margin (%)", fontsize=9.5, fontweight="bold")
ax.set_ylabel("LTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
ax.set_xlim(2, 47)
ax.set_ylim(12, 22.5)
ax.set_title("Peer Valuation vs. Operating Profitability (Bubble Size = Market Cap, USD)", fontsize=11, fontweight="bold", color=NAVY)
save_fig(fig, "chart_21_peer_margin_vs_multiple.png", "Yahoo Finance (Nov 27, 2026) & CPKC Draft Model (CPKC reflects LTM GAAP Operating Margin 36.4%; Core Adj. 39.4%).")
log_chart(18, "chart_21_peer_margin_vs_multiple.png", "Peer Valuation vs. Operating Margin Scatter", "Yahoo Finance (Nov 27, 2026) & Model")

# =============================================================================
# CHART 28 (PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC vs Terminal g, Float Format!)
# =============================================================================
wacc_vals = [float(ws_dcf.cell(r, 2).value)*100 for r in range(49, 54)]
g_vals = [float(ws_dcf.cell(48, c).value)*100 for c in range(3, 8)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(49, 54)])

fig, ax = plt.subplots(figsize=(7.6, 4.6))
hm = sns.heatmap(
    mat, annot=True, fmt=".1f", cmap="RdYlGn", center=133.89,
    xticklabels=[f"{g:.2f}%" for g in g_vals],
    yticklabels=[f"{w:.2f}%" for w in wacc_vals],
    cbar_kws={"label": "Implied Share Price (CAD — TSX: CP.TO)"},
    linewidths=1.0, linecolor="white", annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
)
# Highlight Base center cell (2,2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylabel("Weighted Average Cost of Capital (WACC — CAD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_title("CPKC Perpetuity DCF Sensitivity Heatmap — Implied TSX CP.TO Share Price (CAD)\n(Center Box = Base Case C$106.59 / US$74.81; Color Centered at Current C$133.89)", fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "CPKC Draft Financial Model (DCF tab live SUMPRODUCT sensitivity grid, WACC 7.96% / g 3.00% Base).")
log_chart(19, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth g)", "CPKC Draft Model (DCF Tab)")

# =============================================================================
# CHART 32 (PRIORITY): Valuation Football Field (Dual CAD & USD Ranges!)
# =============================================================================
ff_rows = [
    ("DCF — Perpetuity Growth\n(35% Weight; WACC ±50bp / g ±50bp)", ws_val.cell(6,3).value, ws_val.cell(6,4).value, ws_val.cell(6,5).value, NAVY),
    ("DCF — Exit EV/EBITDA Multiple\n(25% Weight; 14.0x–16.0x FY31E)", ws_val.cell(7,3).value, ws_val.cell(7,4).value, ws_val.cell(7,5).value, STEEL),
    ("Trading Comps — NTM EV/EBITDA\n(20% Weight; 14.4x–16.9x FY27E)", ws_val.cell(8,3).value, ws_val.cell(8,4).value, ws_val.cell(8,5).value, TEAL),
    ("Trading Comps — NTM Core P/E\n(20% Weight; 20.3x–23.8x FY27E)", ws_val.cell(9,3).value, ws_val.cell(9,4).value, ws_val.cell(9,5).value, "#3B82F6"),
    ("Full Scenarios (Bear–Base–Bull)\n(Scenarios!Case = 1 / 2 / 3)", 97.29, 123.17, 148.91, PURPLE),
    ("52-Week Trading Range\n(Reference Only, 0% Weight)", 97.00, 133.89, 136.04, SLATE),
]
ff_rows = ff_rows[::-1]  # Top-down display

fig, ax = plt.subplots(figsize=(8.4, 4.8))
y_pos = np.arange(len(ff_rows))
for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor=NAVY, linewidth=0.8)
    ax.plot(mid, i, "D", color="white", markeredgecolor=NAVY, markersize=6.5, zorder=6)
    ax.text(lo - 1.5, i, f"C${lo:.0f}", ha="right", va="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(hi + 1.5, i, f"C${hi:.0f}", ha="left", va="center", fontsize=8, fontweight="bold", color=NAVY)

cur_cad = 133.89
tgt_cad = float(ws_val.cell(16, 4).value)  # C$123.00
ax.axvline(cur_cad, color=RED, ls="--", lw=1.8, label=f"Current TSX Price: C${cur_cad:.2f} (US$93.94)")
ax.axvline(tgt_cad, color=GREEN, ls="-", lw=2.0, label=f"12M Blended Target: C${tgt_cad:.0f} (US$86)")

ax.set_yticks(y_pos)
ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.2)
ax.set_xlim(68, 168)
ax.set_xlabel("Implied Share Price — TSX: CP.TO (CAD)", fontsize=9.5, fontweight="bold", color=NAVY)

# Secondary top x-axis in USD (NYSE: CP @ 1.4248 FX)!
ax_top = ax.twiny()
ax_top.set_xlim(68 / 1.4248, 168 / 1.4248)
ax_top.set_xlabel("Implied Share Price — NYSE: CP (USD @ 1.4248 FX)", fontsize=9.2, fontweight="bold", color=SLATE)
ax_top.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
ax_top.grid(False)

ax.legend(loc="lower right", fontsize=8.2, frameon=True)
ax.set_title("CPKC Valuation Football Field — Dual Currency (TSX: CP.TO in CAD & NYSE: CP in USD)", fontsize=10.8, fontweight="bold", color=NAVY, pad=26)
save_fig(fig, "chart_32_valuation_football_field.png", "CPKC Draft Financial Model (Valuation Summary tab) & Yahoo Finance (Nov 27-28, 2026; FX = 1.4248).")
log_chart(20, "chart_32_valuation_football_field.png", "Valuation Football Field — Dual Currency (CAD & USD)", "CPKC Draft Model (Valuation Summary)")

# Write chart_index.txt
lines = [
    "CANADIAN PACIFIC KANSAS CITY LIMITED (NYSE: CP / TSX: CP.TO) — CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 90,
    f"Total Charts Generated: {len(index_entries)}",
    "",
]
for num, fname, title, src in index_entries:
    lines.append(f"Figure {num:02d} | {fname} | {title} | Source: {src}")
lines.extend([
    "",
    "DISCLOSURE-DRIVEN OMISSIONS (No-Fabrication Rule):",
    "- Customer cohort / LTV-CAC / SaaS NDR charts: Omitted (not applicable to Class I freight railroad).",
    "- Private VC funding / sub-regional Mexican state revenue splits: Omitted (not disclosed in Form 10-K).",
    "- Precedent M&A weighted valuation bar: Omitted from target blend (0% weight; CPKC is not an M&A target).",
])
(CHART_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"\nSUCCESS: Generated {len(index_entries)} 300 DPI PNG charts + chart_index.txt in {CHART_DIR}")
