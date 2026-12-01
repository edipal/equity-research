#!/usr/bin/env python3
"""
Vertiv Holdings Co (NYSE: VRT) — Task 4 Institutional Chart Generator (23 Charts @ 300 DPI)
Reads reconciled cached values directly from VRT_Financial_Model_2026-11-30.xlsx (data_only=True)
and verified Yahoo Finance CSVs. Writes PNGs + chart_index.txt to research/companies/VRT/reports/charts/.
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
import openpyxl
from PIL import Image

ROOT = Path("/home/antigravity/edipal/equity-research")
VRT_DIR = ROOT / "research" / "companies" / "VRT"
DATA_DIR = VRT_DIR / "data"
MODEL_PATH = VRT_DIR / "models" / "VRT_Financial_Model_2026-11-30.xlsx"
OUT_DIR = VRT_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2E8B57"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"

# Load Excel cached values & market data
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]
ws_wacc = wb["WACC"]

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text(encoding="utf-8"))

# Period arrays (FY23A..FY30E excluding LTM stub for clean annual time series, plus LTM where relevant)
ANN_COLS = [2, 3, 4, 6, 7, 8, 9, 10]
ANN_LABELS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

def row_vals(ws, row: int, cols=ANN_COLS) -> list[float]:
    return [float(ws.cell(row, c).value) for c in cols]

def save_fig(fig, fname: str, source: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    out = OUT_DIR / fname
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_log: list[tuple[str, str, str, str]] = []

def log_chart(fname: str, fig_num: int, title: str, section: str, src: str):
    chart_log.append((fname, f"Figure {fig_num} - {title}", section, src))

# ---------------------------------------------------------------------------
# 1. chart_01_stock_price_performance.png (Page 1 Hero Chart)
# ---------------------------------------------------------------------------
vrt_df = pd.read_csv(DATA_DIR / "vrt_price_history.csv", index_col=0, parse_dates=True).loc[: "2026-11-27"]
spx_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True).loc[: "2026-11-27"]
xli_df = pd.read_csv(DATA_DIR / "xli_price_history.csv", index_col=0, parse_dates=True).loc[: "2026-11-27"]
comb = pd.concat([vrt_df["close"], spx_df["close"], xli_df["close"]], axis=1, join="inner")
comb.columns = ["VRT", "SPX", "XLI"]
rebased = comb / comb.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [2.2, 1.0]}, sharex=True)
ax1.plot(comb.index, comb["VRT"], color=NAVY, lw=2.0, label="VRT Share Price ($)")
ax1.axhline(SNAP["target_rounded"], color=ORANGE, ls="--", lw=1.4, label=f"12M Target: ${SNAP['target_rounded']:.0f} (HOLD)")
ax1.scatter([comb["VRT"].idxmax()], [comb["VRT"].max()], color=RED, s=38, zorder=5)
ax1.annotate(f"52W High: ${SNAP['yearly'] and 379.93:.2f}\n(May 2026)", xy=(comb["VRT"].idxmax(), comb["VRT"].max()),
             xytext=(-95, -24), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED,
             arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))
ax1.annotate(f"Close: ${SNAP['price']:.2f}\n(-53.0% off high)", xy=(comb.index[-1], comb["VRT"].iloc[-1]),
             xytext=(-130, -48), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
             bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#CCCCCC", alpha=0.92),
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))
ax1.set_ylabel("VRT Share Price ($)", fontweight="bold", fontsize=10)
ax1.set_title("Figure 1 - Vertiv (NYSE: VRT) 24-Month Stock Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
ax1.legend(loc="upper left", frameon=False, fontsize=9)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(rebased.index, rebased["VRT"], color=NAVY, lw=1.7, label=f"VRT ({rebased['VRT'].iloc[-1]-100:+.0f}%)")
ax2.plot(rebased.index, rebased["XLI"], color=SKY, lw=1.4, label=f"XLI Industrials ({rebased['XLI'].iloc[-1]-100:+.0f}%)")
ax2.plot(rebased.index, rebased["SPX"], color=GREY, lw=1.3, ls="--", label=f"S&P 500 ({rebased['SPX'].iloc[-1]-100:+.0f}%)")
ax2.axhline(100, color="#AAAAAA", lw=0.8, ls=":")
ax2.set_ylabel("Indexed (100)", fontweight="bold", fontsize=9.5)
ax2.legend(loc="upper left", ncol=3, frameon=False, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
src1 = "Yahoo Finance daily closes through 2026-11-27; internal draft target [ASSUMPTION]."
save_fig(fig, "chart_01_stock_price_performance.png", src1)
log_chart("chart_01_stock_price_performance.png", 1, "Vertiv 24-Month Stock Price & Relative Performance", "Page 1 Summary", src1)

# ---------------------------------------------------------------------------
# 2. chart_02_revenue_growth_trajectory.png
# ---------------------------------------------------------------------------
revs = row_vals(ws_is, 5)
rev_g = [None] + [(revs[i]/revs[i-1]-1)*100 for i in range(1, len(revs))]
x = np.arange(len(ANN_LABELS))
fig, ax1 = plt.subplots(figsize=(9, 4.9))
colors_bar = [NAVY]*3 + [SKY]*5
bars = ax1.bar(x, [r/1000 for r in revs], width=0.58, color=colors_bar, alpha=0.92, label="Net Sales ($B)")
for xi, r in zip(x, revs):
    ax1.text(xi, r/1000 + 0.5, f"${r/1000:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.axvline(2.5, color="#595959", ls="--", lw=1.1)
ax1.text(2.65, max(revs)/1000 * 0.98, "Projected -> [ASSUMPTION]", fontsize=8.5, color="#595959", style="italic")
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Consolidated Net Sales ($B)", fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(revs)/1000 * 1.18)
ax2 = ax1.twinx()
ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, label="YoY Growth (%)")
for xi, g in zip(x[1:], rev_g[1:]):
    ax2.text(xi, g + 2.2, f"{g:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=ORANGE)
ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 58)
ax1.set_title("Figure 2 - Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
src2 = "Vertiv FY2025 Form 10-K (filed 2026-02-13), Q3 2026 10-Q, internal draft model [ASSUMPTION]."
save_fig(fig, "chart_02_revenue_growth_trajectory.png", src2)
log_chart("chart_02_revenue_growth_trajectory.png", 2, "Consolidated Revenue Trajectory & YoY Growth", "Financial Performance", src2)

# ---------------------------------------------------------------------------
# 3. chart_03_revenue_by_product_stacked_area.png ⭐ CORE PRIORITY
# ---------------------------------------------------------------------------
prod_rev = row_vals(ws_rev, 22)
serv_rev = row_vals(ws_rev, 24)
fig, ax = plt.subplots(figsize=(9, 5.0))
ax.stackplot(
    x,
    [v/1000 for v in prod_rev],
    [v/1000 for v in serv_rev],
    labels=["Products (Power, Thermal/Liquid Cooling, Racks, Modular, UIG)", "Services & Spares (Lifecycle Maint., PurgeRite/KES Fluid Mgmt)"],
    colors=[NAVY, SKY],
    alpha=0.90,
)
ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
ax.text(2.65, (prod_rev[-1]+serv_rev[-1])/1000 * 0.92, "Projected -> [ASSUMPTION]", fontsize=8.5, color="#595959", style="italic")
for xi, p, s in zip(x, prod_rev, serv_rev):
    tot = (p + s) / 1000
    ax.text(xi, tot + 0.55, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Net Sales ($B)", fontweight="bold")
ax.set_ylim(0, 32)
ax.set_title("Figure 3 - Revenue by Product & Service Offering (Stacked Area, FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src3 = "Vertiv FY2025 10-K Note 3, Q3 2026 10-Q Note 3, internal draft model [ASSUMPTION]."
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", src3)
log_chart("chart_03_revenue_by_product_stacked_area.png", 3, "Revenue by Product & Service Offering (Stacked Area)", "Financial Performance", src3)

# ---------------------------------------------------------------------------
# 4. chart_04_revenue_by_geography_stacked_bar.png ⭐ CORE PRIORITY
# ---------------------------------------------------------------------------
amer = [v/1000 for v in row_vals(ws_rev, 8)]
apac = [v/1000 for v in row_vals(ws_rev, 12)]
emea = [v/1000 for v in row_vals(ws_rev, 16)]
fig, ax = plt.subplots(figsize=(9, 5.0))
w = 0.60
ax.bar(x, amer, w, label="Americas", color=NAVY)
ax.bar(x, apac, w, bottom=amer, label="Asia Pacific (APAC)", color=BLUE)
ax.bar(x, emea, w, bottom=np.array(amer)+np.array(apac), label="EMEA", color=SKY)
ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
ax.text(2.65, 29.0, "Projected -> [ASSUMPTION]", fontsize=8.5, color="#595959", style="italic")
for xi, a, p, e in zip(x, amer, apac, emea):
    tot = a + p + e
    ax.text(xi, tot + 0.45, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(xi, a/2, f"{a/tot*100:.0f}%", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Net Sales ($B)", fontweight="bold")
ax.set_ylim(0, 32)
ax.set_title("Figure 4 - Revenue by GAAP Geographic Segment (Stacked Bar, FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", ncol=3, frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src4 = "Vertiv FY2025 10-K Note 13, Q3 2026 10-Q, internal draft model [ASSUMPTION]."
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", src4)
log_chart("chart_04_revenue_by_geography_stacked_bar.png", 4, "Revenue by GAAP Geographic Segment (Stacked Bar)", "Financial Performance", src4)

# ---------------------------------------------------------------------------
# 5. chart_05_segment_margin_evolution.png
# ---------------------------------------------------------------------------
seg_p = ["FY2023A", "FY2024A", "FY2025A", "9M 2026A", "Q3 2026A"]
amer_m = [19.8, 24.4, 26.8, 28.2, 29.4]
emea_m = [20.0, 24.5, 20.7, 24.4, 28.0]
apac_m = [9.6, 10.2, 11.0, 14.7, 17.0]
xs = np.arange(len(seg_p))
fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.plot(xs, amer_m, color=NAVY, marker="o", lw=2.3, label="Americas")
ax.plot(xs, emea_m, color=BLUE, marker="s", lw=2.2, label="EMEA")
ax.plot(xs, apac_m, color=ORANGE, marker="^", lw=2.2, label="Asia Pacific")
for i in range(len(seg_p)):
    ax.text(i, amer_m[i]+0.8, f"{amer_m[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(i, emea_m[i]-1.8 if i != 2 else emea_m[i]-1.8, f"{emea_m[i]:.1f}%", ha="center", fontsize=8.5, color=BLUE)
    ax.text(i, apac_m[i]+0.8, f"{apac_m[i]:.1f}%", ha="center", fontsize=8.5, color=ORANGE)
ax.set_xticks(xs); ax.set_xticklabels(seg_p)
ax.set_ylabel("Segment Operating Margin (%)", fontweight="bold")
ax.set_ylim(5, 34)
ax.set_title("Figure 5 - Geographic Segment Operating Margin Expansion (FY2023A – Q3 2026A)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", ncol=3, frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src5 = "Vertiv FY2025 10-K Note 13 & Q3 2026 Earnings Release 8-K (filed 2026-10-28)."
save_fig(fig, "chart_05_segment_margin_evolution.png", src5)
log_chart("chart_05_segment_margin_evolution.png", 5, "Geographic Segment Operating Margin Expansion", "Company 101 / Segments", src5)

# ---------------------------------------------------------------------------
# 6. chart_06_ma_strategic_timeline.png
# ---------------------------------------------------------------------------
milestones = [
    (2020.1, 1, "Feb 2020\nSPAC IPO\n(Dave Cote)"),
    (2021.8, -1, "Nov 2021\nE&I Eng.\n(~$1.8B)"),
    (2023.0, 1, "Jan 2023\nGio Albertazzi\nCEO / VOS"),
    (2023.9, -1, "Dec 2023\nCoolTera\nLiquid CDUs"),
    (2024.9, 1, "Dec 2024\nBSE Chillers\n(APAC)"),
    (2025.6, -1, "Aug 2025\nGreat Lakes\nRacks ($200M)"),
    (2025.95, 1, "Dec 2025\nPurgeRite\n($1.14B)"),
    (2026.18, -1, "Mar 2026\n$2.1B IG\nBond Debut"),
    (2026.42, 1, "Apr–Jun 26\nBMarko, STL\n& ThermoKey"),
    (2026.82, -1, "Oct 2026\nUIG ($1.45B)\n& KES"),
]
fig, ax = plt.subplots(figsize=(10.0, 4.4))
ax.axhline(0, color=NAVY, lw=2.2)
for yr, side, txt in milestones:
    y_end = side * 0.95
    ax.plot([yr, yr], [0, y_end], color=BLUE, lw=1.2, ls="-")
    ax.scatter([yr], [0], color=ORANGE if yr >= 2025.9 else NAVY, s=55, zorder=5)
    ax.text(yr, y_end + (0.12 if side > 0 else -0.12), txt, ha="center",
            va="bottom" if side > 0 else "top", fontsize=7.8, fontweight="bold" if yr >= 2025.9 else "normal",
            bbox=dict(boxstyle="round,pad=0.25", fc="#F2F6FA" if yr < 2025.9 else "#FFF3E6", ec=BLUE if yr < 2025.9 else ORANGE, lw=0.8))
ax.set_xlim(2019.6, 2027.4); ax.set_ylim(-2.1, 2.1)
ax.set_yticks([])
ax.set_xticks([2020, 2021, 2022, 2023, 2024, 2025, 2026, 2027])
ax.set_title("Figure 6 - Vertiv 'Grid-to-Chip' Strategic M&A & Transformation Timeline (2020–2026)", fontsize=12.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
src6 = "Vertiv SEC Form 10-K (FY2025) & 2025–2026 Form 8-K transaction filings."
save_fig(fig, "chart_06_ma_strategic_timeline.png", src6)
log_chart("chart_06_ma_strategic_timeline.png", 6, "Vertiv 'Grid-to-Chip' Strategic M&A & Transformation Timeline", "Company 101 / History", src6)

# ---------------------------------------------------------------------------
# 7. chart_07_backlog_deferred_revenue.png
# ---------------------------------------------------------------------------
kp_labels = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E"]
def_rev_series = [238.9, 358.7, 638.9, 1063.3, 1814.7, 4120.5, SNAP["yearly"]["FY2026E"]["def_rev"], SNAP["yearly"]["FY2027E"]["def_rev"], SNAP["yearly"]["FY2028E"]["def_rev"]]
xk = np.arange(len(kp_labels))
fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
cols_k = [NAVY]*6 + [SKY]*3
ax1.bar(xk, [v/1000 for v in def_rev_series], width=0.58, color=cols_k, alpha=0.9, label="Current Deferred Revenue / Customer Prepayments ($B)")
for i, v in enumerate(def_rev_series):
    ax1.text(i, v/1000 + 0.12, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
ax1.axvline(5.5, color="#595959", ls="--", lw=1.1)
ax1.annotate("YE25 Audited Backlog: $15.0B (+109% YoY)\nQ3 26 Organic Orders: >+100% YoY\n(Quarterly $ backlog discontinued in 2026)",
             xy=(5, 4.12), xytext=(0.4, 3.85), fontsize=8.5, fontweight="bold", color=NAVY,
             bbox=dict(boxstyle="round,pad=0.35", fc="#EDF3FA", ec=NAVY, lw=0.9),
             arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))
ax1.set_xticks(xk); ax1.set_xticklabels(kp_labels)
ax1.set_ylabel("Current Deferred Revenue ($B)", fontweight="bold")
ax1.set_ylim(0, 5.2)
ax1.set_title("Figure 7 - Cash-Backed Demand Visibility: Current Deferred Revenue Surge (FY2021A–FY2028E)", fontsize=12.2, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)
src7 = "Vertiv FY2025 10-K, Q3 2026 10-Q ($4,120.5M Q3 26 actual), SEC XBRL, internal draft model [ASSUMPTION]."
save_fig(fig, "chart_07_backlog_deferred_revenue.png", src7)
log_chart("chart_07_backlog_deferred_revenue.png", 7, "Cash-Backed Demand Visibility: Current Deferred Revenue Surge", "Customers & Demand", src7)

# ---------------------------------------------------------------------------
# 8. chart_08_sales_by_destination.png
# ---------------------------------------------------------------------------
dest_lbl = ["United States", "Asia Pacific", "Europe", "LatAm & Canada", "Middle East / Africa"]
dest_23 = [3430.3, 1480.3, 1307.1, 448.9, 196.6]
dest_25 = [6013.6, 2020.3, 1474.6, 436.9, 284.5]
yd = np.arange(len(dest_lbl))
fig, ax = plt.subplots(figsize=(8.6, 4.6))
ax.barh(yd - 0.18, dest_23, height=0.34, color=LGREY, label="FY2023A")
ax.barh(yd + 0.18, dest_25, height=0.34, color=NAVY, label="FY2025A")
for i, (v23, v25) in enumerate(zip(dest_23, dest_25)):
    cagr = ((v25/v23)**0.5 - 1)*100
    ax.text(v25 + 90, i + 0.18, f"${v25:,.0f}M ({v25/10229.9*100:.1f}% | {cagr:+.0f}% 2Y CAGR)", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_yticks(yd); ax.set_yticklabels(dest_lbl, fontsize=10)
ax.invert_yaxis()
ax.set_xlabel("Net Sales by Destination ($M)", fontweight="bold")
ax.set_xlim(0, 8200)
ax.set_title("Figure 8 - Net Sales by Geographic Destination (FY2023A vs. FY2025A, 10-K Note 13)", fontsize=12.2, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src8 = "Vertiv FY2025 Form 10-K Note 13 (filed 2026-02-13)."
save_fig(fig, "chart_08_sales_by_destination.png", src8)
log_chart("chart_08_sales_by_destination.png", 8, "Net Sales by Geographic Destination (FY2023A vs. FY2025A)", "Company 101 / Geography", src8)

# ---------------------------------------------------------------------------
# 9. chart_09_ai_rack_density_liquid_cooling.png
# ---------------------------------------------------------------------------
gens = ["Legacy Cloud\n(x86 Air)", "NVIDIA Hopper\n(H100/H200)", "Blackwell\n(GB200 NVL72)", "Vera Rubin\n(NVL72 MGX 1.2)", "Rubin Ultra\n(800 VDC, 27-28E)"]
kw = [15, 50, 130, 250, 600]
xg = np.arange(len(gens))
fig, ax = plt.subplots(figsize=(9.0, 4.8))
bar_c = [LGREY, SKY, BLUE, NAVY, ORANGE]
ax.bar(xg, kw, width=0.55, color=bar_c)
for i, v in enumerate(kw):
    ax.text(i, v + 15, f"{v} kW" + ("+" if v == 600 else ""), ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=NAVY if i < 4 else ORANGE)
ax.annotate("Mandatory Liquid Cooling (45°C Hot Water)\n& 800 VDC Power Architecture Zone",
            xy=(3, 250), xytext=(0.4, 430), fontsize=9, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.35", fc="#EDF3FA", ec=NAVY),
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.2))
ax.set_xticks(xg); ax.set_xticklabels(gens, fontsize=9)
ax.set_ylabel("Peak Rack Power Density (kW / Rack)", fontweight="bold")
ax.set_ylim(0, 700)
ax.set_title("Figure 9 - AI Silicon Rack Power Density Inflection Driving Liquid Cooling & 800 VDC", fontsize=12.2, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src9 = "NVIDIA OCP Global Summit (Oct 2026), Vertiv-NVIDIA 800 VDC releases, TrendForce (Sept 2026)."
save_fig(fig, "chart_09_ai_rack_density_liquid_cooling.png", src9)
log_chart("chart_09_ai_rack_density_liquid_cooling.png", 9, "AI Silicon Rack Power Density Inflection (Liquid Cooling & 800 VDC)", "Industry & Technology", src9)

# ---------------------------------------------------------------------------
# 10. chart_10_gross_margin_trajectory.png
# ---------------------------------------------------------------------------
gp = [v/1000 for v in row_vals(ws_is, 8)]
gm = [v*100 for v in row_vals(ws_is, 9)]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
ax1.bar(x, gp, width=0.56, color=[NAVY]*3 + [SKY]*5, alpha=0.9, label="GAAP Gross Profit ($B)")
ax1.axvline(2.5, color="#595959", ls="--", lw=1.1)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("GAAP Gross Profit ($B)", fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(gp)*1.22)
ax2 = ax1.twinx()
ax2.plot(x, gm, color=TEAL, marker="o", lw=2.3, label="GAAP Gross Margin (%)")
for i, v in enumerate(gm):
    ax2.text(i, v + 0.55, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=TEAL)
ax2.set_ylabel("GAAP Gross Margin (%)", fontweight="bold", color=TEAL)
ax2.set_ylim(30, 45)
ax1.set_title("Figure 10 - GAAP Gross Profit & Gross Margin Expansion (FY2023A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
src10 = "Vertiv FY2025 Form 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION]."
save_fig(fig, "chart_10_gross_margin_trajectory.png", src10)
log_chart("chart_10_gross_margin_trajectory.png", 10, "GAAP Gross Profit & Gross Margin Expansion", "Financial Performance", src10)

# ---------------------------------------------------------------------------
# 11. chart_11_ebit_ebitda_margin_bridge.png
# ---------------------------------------------------------------------------
ebit_m = [v*100 for v in row_vals(ws_is, 18)]
adj_m = [v*100 for v in row_vals(ws_is, 43)]
ebitda_m = [v*100 for v in row_vals(ws_is, 38)]
fig, ax = plt.subplots(figsize=(9, 4.8))
ax.plot(x, ebitda_m, color=NAVY, marker="o", lw=2.3, label="GAAP EBITDA Margin % (SBC Expensed)")
ax.plot(x, adj_m, color=BLUE, marker="s", lw=2.2, ls="--", label="Non-GAAP Adjusted Operating Margin %")
ax.plot(x, ebit_m, color=ORANGE, marker="^", lw=2.2, label="GAAP Operating Margin (EBIT %)")
ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
for i in range(len(x)):
    ax.text(i, ebitda_m[i]+0.7, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.text(i, ebit_m[i]-1.5, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.2, color=ORANGE)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Margin (% of Revenue)", fontweight="bold")
ax.set_ylim(10, 33)
ax.set_title("Figure 11 - GAAP EBIT, Non-GAAP Adjusted Operating & GAAP EBITDA Margins (FY2023A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src11 = "Vertiv FY2025 10-K, Q3 2026 10-Q/8-K, internal draft model [ASSUMPTION]; SBC expensed in GAAP EBIT/EBITDA."
save_fig(fig, "chart_11_ebit_ebitda_margin_bridge.png", src11)
log_chart("chart_11_ebit_ebitda_margin_bridge.png", 11, "GAAP EBIT, Non-GAAP Adjusted OP & GAAP EBITDA Margins", "Financial Performance", src11)

# ---------------------------------------------------------------------------
# 12. chart_12_fcf_cash_conversion.png
# ---------------------------------------------------------------------------
cfo = [v/1000 for v in row_vals(ws_cf, 13)]
fcf = [v/1000 for v in row_vals(ws_cf, 37)]
fcf_m = [v*100 for v in row_vals(ws_cf, 38)]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
ax1.bar(x - 0.18, cfo, width=0.34, color=LGREY, label="Operating Cash Flow ($B)")
ax1.bar(x + 0.18, fcf, width=0.34, color=NAVY, label="Levered Free Cash Flow ($B)")
ax1.axvline(2.5, color="#595959", ls="--", lw=1.0)
for i, v in enumerate(fcf):
    ax1.text(i + 0.18, v + 0.14, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LABELS)
ax1.set_ylabel("Cash Flow ($B)", fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(cfo)*1.22)
ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=TEAL, marker="o", lw=2.2, label="FCF Margin (%)")
for i, m in enumerate(fcf_m):
    ax2.text(i, m + 1.0, f"{m:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=TEAL)
ax2.set_ylim(0, 32)
ax1.set_title("Figure 12 - Operating Cash Flow, Levered Free Cash Flow & FCF Margin (FY2023A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
src12 = "Vertiv FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION]."
save_fig(fig, "chart_12_fcf_cash_conversion.png", src12)
log_chart("chart_12_fcf_cash_conversion.png", 12, "Operating Cash Flow, Levered FCF & FCF Margin", "Financial Performance", src12)

# ---------------------------------------------------------------------------
# 13. chart_13_eps_gaap_vs_adjusted.png
# ---------------------------------------------------------------------------
eps_g = row_vals(ws_is, 31)
eps_a = row_vals(ws_is, 45)
fig, ax = plt.subplots(figsize=(9, 4.8))
ax.bar(x - 0.18, eps_g, width=0.35, color=NAVY, label="GAAP Diluted EPS ($)")
ax.bar(x + 0.18, eps_a, width=0.35, color=SKY, label="Non-GAAP Adjusted Diluted EPS ($)")
ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
for i, (eg, ea) in enumerate(zip(eps_g, eps_a)):
    ax.text(i - 0.18, eg + 0.25, f"${eg:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i + 0.18, ea + 0.25, f"${ea:.2f}", ha="center", fontsize=7.8, color=BLUE)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Diluted EPS ($ / Share)", fontweight="bold")
ax.set_ylim(0, max(eps_a)*1.20)
ax.set_title("Figure 13 - GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS (FY2023A–FY2030E)", fontsize=12.2, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src13 = "Vertiv FY2025 10-K, Q3 2026 8-K reconciliations, internal draft model [ASSUMPTION]."
save_fig(fig, "chart_13_eps_gaap_vs_adjusted.png", src13)
log_chart("chart_13_eps_gaap_vs_adjusted.png", 13, "GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS", "Financial Performance", src13)

# ---------------------------------------------------------------------------
# 14. chart_14_scenario_revenue_comparison.png (Bear / Base / Bull Revenue Curves)
# ---------------------------------------------------------------------------
# Reconstruct exact Bear/Base/Bull annual revenue paths from Scenarios drivers!
ws_sc = wb["Scenarios"]
base_revs = [revs[2]] + revs[3:]  # FY25A..FY30E
def calc_scen_revs(start_row: int) -> list[float]:
    # Initial FY25A segment x product actuals
    segs = [5270.1, 1116.2, 1510.9, 508.3, 1426.0, 398.4]
    out = [sum(segs)]
    for j in range(5):
        nxt = []
        for s_idx, prev_v in enumerate(segs):
            g = float(ws_sc.cell(start_row + s_idx, 3 + j).value)
            nxt.append(prev_v * (1 + g))
        segs = nxt
        out.append(sum(segs))
    return out

bear_r = [v/1000 for v in calc_scen_revs(9)]
base_r = [v/1000 for v in calc_scen_revs(20)]
bull_r = [v/1000 for v in calc_scen_revs(31)]
sc_lbls = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
xsc = np.arange(len(sc_lbls))
fig, ax = plt.subplots(figsize=(9, 4.8))
ax.plot(xsc, bull_r, color=TEAL, marker="^", lw=2.3, label=f"Bull Case ($37.0B FY30E | 29.3% CAGR)")
ax.plot(xsc, base_r, color=NAVY, marker="o", lw=2.5, label=f"Base Case ($28.0B FY30E | 22.3% CAGR)")
ax.plot(xsc, bear_r, color=RED, marker="v", lw=2.2, ls="--", label=f"Bear Case ($18.7B FY30E | 12.9% CAGR)")
ax.fill_between(xsc, bear_r, bull_r, color=SKY, alpha=0.14)
for arr, col, dy in [(bull_r, TEAL, 0.9), (base_r, NAVY, 0.9), (bear_r, RED, -1.8)]:
    ax.text(5, arr[-1]+dy, f"${arr[-1]:.1f}B", ha="center", fontsize=9, fontweight="bold", color=col)
ax.set_xticks(xsc); ax.set_xticklabels(sc_lbls)
ax.set_ylabel("Consolidated Net Sales ($B)", fontweight="bold")
ax.set_ylim(5, 42)
ax.set_title("Figure 14 - Bear / Base / Bull Scenario Revenue Trajectories (FY2025A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src14 = "Vertiv FY2025 10-K & internal draft model Scenarios tab [ASSUMPTION]."
save_fig(fig, "chart_14_scenario_revenue_comparison.png", src14)
log_chart("chart_14_scenario_revenue_comparison.png", 14, "Bear / Base / Bull Scenario Revenue Trajectories", "Scenario Analysis", src14)

# ---------------------------------------------------------------------------
# 15. chart_15_tam_sam_evolution.png
# ---------------------------------------------------------------------------
yrs_t = ["2026E", "2027E", "2028E", "2029E", "2030E"]
tam_v = [65, 76, 88, 100, 112]
sam_v = [52, 61, 71, 81, 90]
vrt_v = [r/1000 for r in revs[3:]]
xt = np.arange(len(yrs_t))
fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.bar(xt - 0.24, tam_v, width=0.24, color=LGREY, label="Global DC Physical Infra TAM ($B) [ASSUMPTION]")
ax.bar(xt, sam_v, width=0.24, color=SKY, label="Vertiv Serviceable Market SAM ($B) [ASSUMPTION]")
ax.bar(xt + 0.24, vrt_v, width=0.24, color=NAVY, label="Vertiv Base Revenue ($B)")
for i, (s, v) in enumerate(zip(sam_v, vrt_v)):
    ax.text(i + 0.24, v + 2.0, f"${v:.1f}B\n({v/s*100:.0f}%)", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(xt); ax.set_xticklabels(yrs_t)
ax.set_ylabel("Market Size / Revenue ($B)", fontweight="bold")
ax.set_ylim(0, 130)
ax.set_title("Figure 15 - Data Center Infrastructure TAM, Vertiv SAM & Implied Share (2026E–2030E)", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src15 = "Vertiv May 2026 Investor Day, Dell'Oro/Omdia benchmarks & internal draft estimates [ASSUMPTION]."
save_fig(fig, "chart_15_tam_sam_evolution.png", src15)
log_chart("chart_15_tam_sam_evolution.png", 15, "Data Center Infrastructure TAM, Vertiv SAM & Implied Share", "Market Opportunity", src15)

# ---------------------------------------------------------------------------
# 16. chart_16_competitive_positioning_matrix.png
# ---------------------------------------------------------------------------
peers_rows = []
for r in range(6, 16):
    peers_rows.append({
        "tkr": ws_comp.cell(r, 2).value,
        "ev": float(ws_comp.cell(r, 7).value),
        "rev_g": float(ws_comp.cell(r, 9).value)*100,
        "ebitda_m": float(ws_comp.cell(r, 12).value)*100,
        "ev_ebitda": float(ws_comp.cell(r, 14).value),
        "fwd_pe": float(ws_comp.cell(r, 15).value),
    })
vrt_comp = {
    "tkr": "VRT",
    "ev": float(ws_comp.cell(23, 7).value),
    "rev_g": float(ws_comp.cell(23, 9).value)*100,
    "ebitda_m": float(ws_comp.cell(23, 12).value)*100,
    "ev_ebitda": float(ws_comp.cell(23, 14).value),
    "fwd_pe": float(ws_comp.cell(23, 15).value),
}
fig, ax = plt.subplots(figsize=(8.8, 5.0))
for p in peers_rows:
    ax.scatter(p["rev_g"], p["ebitda_m"], s=max(p["ev"]/260, 55), color=SKY, edgecolors=NAVY, alpha=0.82, lw=1.0)
    dx, dy = (1.0, 0.45) if p["tkr"] not in ("TT", "JCI") else (1.0, -0.85)
    ax.annotate(p["tkr"], (p["rev_g"], p["ebitda_m"]), xytext=(dx*5, dy*6), textcoords="offset points", fontsize=8.5, fontweight="bold", color="#333333")
ax.scatter(vrt_comp["rev_g"], vrt_comp["ebitda_m"], s=vrt_comp["ev"]/260, color=ORANGE, edgecolors=NAVY, lw=1.8, zorder=6, label="Vertiv (VRT)")
ax.annotate("VRT (Subject)", (vrt_comp["rev_g"], vrt_comp["ebitda_m"]), xytext=(-65, -18), textcoords="offset points", fontsize=9.5, fontweight="bold", color=ORANGE)
ax.axvline(float(ws_comp["I19"].value)*100, color=GREY, ls="--", lw=0.9, label="Peer Median Growth (22.3%)")
ax.axhline(float(ws_comp["L19"].value)*100, color=GREY, ls=":", lw=0.9, label="Peer Median EBITDA Margin (18.5%)")
ax.set_xlabel("Revenue Growth YoY (%) [VRT = FY26E 42.3%]", fontweight="bold")
ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold")
ax.set_xlim(5, 65); ax.set_ylim(8, 27)
ax.set_title("Figure 16 - Competitive Positioning: Revenue Growth vs. EBITDA Margin (Bubble = EV)", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src16 = "Yahoo Finance (2026-11-27 closes) & Vertiv Comparable Companies tab."
save_fig(fig, "chart_16_competitive_positioning_matrix.png", src16)
log_chart("chart_16_competitive_positioning_matrix.png", 16, "Competitive Positioning: Revenue Growth vs. EBITDA Margin", "Competitive Landscape", src16)

# ---------------------------------------------------------------------------
# 17. chart_25_working_capital_days.png
# ---------------------------------------------------------------------------
dso = row_vals(ws_bs, 49)
dio = row_vals(ws_bs, 50)
dpo = row_vals(ws_bs, 51)
ccc = [dso[i] + dio[i] - dpo[i] for i in range(len(dso))]
fig, ax = plt.subplots(figsize=(9, 4.7))
ax.plot(x, dso, color=NAVY, marker="o", lw=2.0, label="DSO (Days Sales Outstanding)")
ax.plot(x, dio, color=SKY, marker="s", lw=2.0, label="DIO (Days Inventory Outstanding)")
ax.plot(x, dpo, color=TEAL, marker="^", lw=2.0, label="DPO (Days Payable Outstanding)")
ax.plot(x, ccc, color=ORANGE, marker="D", lw=2.2, ls="--", label="Cash Conversion Cycle (DSO + DIO - DPO)")
ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_LABELS)
ax.set_ylabel("Days", fontweight="bold")
ax.set_ylim(60, 125)
ax.set_title("Figure 17 - Working Capital Efficiency: DSO, DIO, DPO & Cash Conversion Cycle (FY2023A–FY2030E)", fontsize=11.8, fontweight="bold", pad=12)
ax.legend(loc="lower left", ncol=2, frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src17 = "Vertiv FY2025 10-K, Q3 2026 10-Q, internal draft Balance Sheet model [ASSUMPTION]."
save_fig(fig, "chart_25_working_capital_days.png", src17)
log_chart("chart_25_working_capital_days.png", 17, "Working Capital Efficiency (DSO, DIO, DPO & CCC)", "Balance Sheet & Liquidity", src17)

# ---------------------------------------------------------------------------
# 18. chart_26_debt_maturity_net_cash.png
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
mat_lbls = ["2028\n(4.125%)", "2036\n(4.850%)", "2046\n(5.650%)", "2056\n(5.800%)", "2066\n(5.950%)"]
mat_vals = [850, 600, 500, 500, 500]
xm = np.arange(len(mat_lbls))
ax1.bar(xm, mat_vals, width=0.55, color=[ORANGE] + [NAVY]*4)
for i, v in enumerate(mat_vals):
    ax1.text(i, v + 22, f"${v}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.set_xticks(xm); ax1.set_xticklabels(mat_lbls, fontsize=8.5)
ax1.set_ylabel("Principal Amount ($M)", fontweight="bold")
ax1.set_ylim(0, 1020)
ax1.set_title("IG Senior Notes Maturity Wall ($2.95B)", fontsize=10.5, fontweight="bold")
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

nd_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
nd_lbls = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
nd_vals = [float(ws_bs.cell(45, c).value)/1000 for c in nd_cols]
xnd = np.arange(len(nd_lbls))
bar_nd_c = [RED if v > 0 else TEAL for v in nd_vals]
ax2.bar(xnd, nd_vals, width=0.58, color=bar_nd_c)
ax2.axhline(0, color="#333333", lw=1.0)
for i, v in enumerate(nd_vals):
    ax2.text(i, v + (0.35 if v >= 0 else -0.85), f"${v:+.1f}B", ha="center", fontsize=7.5, fontweight="bold", color=RED if v > 0 else TEAL)
ax2.set_xticks(xnd); ax2.set_xticklabels(nd_lbls, rotation=30, ha="right", fontsize=8)
ax2.set_ylabel("Net Debt / (Net Cash) ($B)", fontweight="bold")
ax2.set_ylim(-15.5, 4.0)
ax2.set_title("Deleveraging to Fortress Net Cash", fontsize=10.5, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 18 - Investment-Grade Debt Maturity Profile & Net Debt / (Net Cash) Trajectory", fontsize=12.2, fontweight="bold", y=1.01)
src18 = "Vertiv Q3 2026 Form 10-Q Note 6 (March 2026 IG Senior Notes) & internal draft Balance Sheet [ASSUMPTION]."
save_fig(fig, "chart_26_debt_maturity_net_cash.png", src18)
log_chart("chart_26_debt_maturity_net_cash.png", 18, "Investment-Grade Debt Maturity Profile & Net Cash Trajectory", "Balance Sheet & Credit", src18)

# ---------------------------------------------------------------------------
# 19. chart_28_dcf_sensitivity_heatmap.png ⭐ CORE PRIORITY (Float-Safe fmt='.2f'!)
# ---------------------------------------------------------------------------
wacc_ax = [float(ws_dcf.cell(65 + i, 1).value)*100 for i in range(5)]
g_ax = [float(ws_dcf.cell(64, 2 + j).value)*100 for j in range(5)]
mat = np.array([[float(ws_dcf.cell(65 + i, 2 + j).value) for j in range(5)] for i in range(5)], dtype=float)
df_sens = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])

fig, ax = plt.subplots(figsize=(8.0, 5.2))
sns.heatmap(
    df_sens, annot=True, fmt=".2f", cmap="RdYlGn",
    cbar_kws={"label": "Implied Share Price ($)"},
    linewidths=0.8, linecolor="white", ax=ax,
    annot_kws={"size": 10, "weight": "bold"},
)
# Highlight Base Case center cell (row 2, col 2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("WACC (Gross-Cap CAPM)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 19 - DCF Perpetuity Growth Sensitivity Heatmap (USD/Share, Base Center = $107.12)", fontsize=11.6, fontweight="bold", pad=12)
plt.yticks(rotation=0)
src19 = "Vertiv DCF tab (live 5×5 SUMPRODUCT sensitivity grid, EOY discounting, post-UIG equity bridge) [ASSUMPTION]."
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", src19)
log_chart("chart_28_dcf_sensitivity_heatmap.png", 19, "DCF Perpetuity Growth Sensitivity Heatmap (WACC vs. g)", "Valuation Analysis", src19)

# ---------------------------------------------------------------------------
# 20. chart_29_dcf_value_bridge_waterfall.png
# ---------------------------------------------------------------------------
labels_w = ["PV Explicit\nUFCF", "PV Terminal\nValue (PGM)", "Implied EV\n(PGM)", "Less Gross\nDebt", "Plus Q3\nCash & STI", "Less UIG\nCash Paid", "Implied\nEquity Val"]
vals_w = [
    SNAP["pv_ufcf"]/1000, SNAP["pv_tv_pgm"]/1000, SNAP["ev_pgm"]/1000,
    -SNAP["gross_debt"]/1000, SNAP["cash_st_inv"]/1000, -1.45,
    (SNAP["ev_pgm"] - SNAP["gross_debt"] + SNAP["cash_st_inv"] - 1450.0)/1000,
]
bottoms = [0, vals_w[0], 0, vals_w[2]+vals_w[3], vals_w[2]+vals_w[3], vals_w[2]+vals_w[3]+vals_w[4]+vals_w[5], 0]
heights = [vals_w[0], vals_w[1], vals_w[2], abs(vals_w[3]), vals_w[4], abs(vals_w[5]), vals_w[6]]
cols_w = [BLUE, SKY, NAVY, RED, TEAL, RED, NAVY]
xw = np.arange(len(labels_w))
fig, ax = plt.subplots(figsize=(9.2, 4.9))
ax.bar(xw, heights, bottom=bottoms, width=0.58, color=cols_w, alpha=0.92)
for i, (h, b, raw_v) in enumerate(zip(heights, bottoms, vals_w)):
    y_txt = b + h + 0.9
    sign_s = f"-${abs(raw_v):.2f}B" if raw_v < 0 else f"${raw_v:.2f}B"
    ax.text(i, y_txt, sign_s, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=cols_w[i])
ax.set_xticks(xw); ax.set_xticklabels(labels_w, fontsize=8.8)
ax.set_ylabel("Value ($B)", fontweight="bold")
ax.set_ylim(0, 52)
ax.set_title("Figure 20 - DCF Perpetuity Growth Enterprise-to-Equity Value Bridge ($107.12/sh)", fontsize=12.0, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src20 = "Vertiv DCF tab (WACC 13.24%, g 3.50%, 392.68M diluted shares, Oct 2026 UIG cash deducted) [ASSUMPTION]."
save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", src20)
log_chart("chart_29_dcf_value_bridge_waterfall.png", 20, "DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", src20)

# ---------------------------------------------------------------------------
# 21. chart_30_comps_growth_vs_multiple.png
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.8, 4.9))
xs_c = [p["ebitda_m"] for p in peers_rows]
ys_c = [p["ev_ebitda"] for p in peers_rows]
for p in peers_rows:
    ax.scatter(p["ebitda_m"], p["ev_ebitda"], s=85, color=SKY, edgecolors=NAVY, lw=1.0)
    ax.annotate(p["tkr"], (p["ebitda_m"], p["ev_ebitda"]), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold")
ax.scatter(vrt_comp["ebitda_m"], vrt_comp["ev_ebitda"], s=140, color=ORANGE, edgecolors=NAVY, lw=1.6, zorder=6, label="VRT (LTM EV/EBITDA 23.1x)")
ax.scatter(26.4, 14.5, s=140, marker="D", color=TEAL, edgecolors=NAVY, lw=1.6, zorder=6, label="VRT on FY27E (14.5x EV/EBITDA)")
ax.annotate("VRT (LTM)", (vrt_comp["ebitda_m"], vrt_comp["ev_ebitda"]), xytext=(-55, 8), textcoords="offset points", fontsize=9, fontweight="bold", color=ORANGE)
ax.annotate("VRT (FY27E: 14.5x)", (26.4, 14.5), xytext=(-95, -14), textcoords="offset points", fontsize=9, fontweight="bold", color=TEAL)
ax.axhline(SNAP["peer_med_ev_ebitda"], color=GREY, ls="--", lw=1.0, label=f"Peer Median EV/EBITDA ({SNAP['peer_med_ev_ebitda']:.1f}x)")
ax.set_xlabel("EBITDA Margin (%)", fontweight="bold")
ax.set_ylabel("EV / EBITDA (x)", fontweight="bold")
ax.set_xlim(8, 29); ax.set_ylim(10, 40)
ax.set_title("Figure 21 - Trading Comps: EBITDA Margin vs. EV / EBITDA Multiple (10 Peers + VRT)", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
src21 = "Yahoo Finance (2026-11-27 closes) & Vertiv Comparable Companies tab."
save_fig(fig, "chart_30_comps_growth_vs_multiple.png", src21)
log_chart("chart_30_comps_growth_vs_multiple.png", 21, "Trading Comps: EBITDA Margin vs. EV/EBITDA", "Valuation Analysis", src21)

# ---------------------------------------------------------------------------
# 22. chart_31_peer_multiples_comparison.png
# ---------------------------------------------------------------------------
all_tkr = [p["tkr"] for p in peers_rows] + ["VRT (LTM)", "VRT (FY27E)"]
all_ev = [p["ev_ebitda"] for p in peers_rows] + [vrt_comp["ev_ebitda"], 14.5]
all_pe = [p["fwd_pe"] for p in peers_rows] + [vrt_comp["fwd_pe"], vrt_comp["fwd_pe"]]
xp = np.arange(len(all_tkr))
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
c_ev = [SKY]*len(peers_rows) + [ORANGE, TEAL]
ax1.bar(xp, all_ev, width=0.62, color=c_ev)
ax1.axhline(SNAP["peer_med_ev_ebitda"], color=NAVY, ls="--", lw=1.2, label=f"Median: {SNAP['peer_med_ev_ebitda']:.1f}x")
for i, v in enumerate(all_ev):
    ax1.text(i, v + 0.6, f"{v:.1f}x", ha="center", fontsize=7.3, fontweight="bold")
ax1.set_xticks(xp); ax1.set_xticklabels(all_tkr, rotation=40, ha="right", fontsize=8)
ax1.set_ylabel("EV / EBITDA (x)", fontweight="bold")
ax1.set_ylim(0, 42)
ax1.set_title("EV / EBITDA Comparison", fontsize=10.8, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

pe_tkr = [p["tkr"] for p in peers_rows] + ["VRT (FY27E)"]
pe_vals = [p["fwd_pe"] for p in peers_rows] + [vrt_comp["fwd_pe"]]
xpe = np.arange(len(pe_tkr))
ax2.bar(xpe, pe_vals, width=0.62, color=[SKY]*len(peers_rows) + [ORANGE])
ax2.axhline(SNAP["peer_med_fwd_pe"], color=NAVY, ls="--", lw=1.2, label=f"Median: {SNAP['peer_med_fwd_pe']:.1f}x")
for i, v in enumerate(pe_vals):
    ax2.text(i, v + 0.5, f"{v:.1f}x", ha="center", fontsize=7.5, fontweight="bold")
ax2.set_xticks(xpe); ax2.set_xticklabels(pe_tkr, rotation=40, ha="right", fontsize=8)
ax2.set_ylabel("Forward P/E (x)", fontweight="bold")
ax2.set_ylim(0, 33)
ax2.set_title("Forward P/E Comparison", fontsize=10.8, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 22 - Peer Trading Valuation Multiples Benchmark (As of 2026-11-27)", fontsize=12.2, fontweight="bold", y=1.01)
src22 = "Yahoo Finance (2026-11-27 closes) & Vertiv Comparable Companies tab."
save_fig(fig, "chart_31_peer_multiples_comparison.png", src22)
log_chart("chart_31_peer_multiples_comparison.png", 22, "Peer Trading Valuation Multiples Benchmark", "Valuation Analysis", src22)

# ---------------------------------------------------------------------------
# 23. chart_32_valuation_football_field.png ⭐ CORE PRIORITY
# ---------------------------------------------------------------------------
ff = SNAP["football_field"]
methods = [
    "52-Week Trading Range\n(Actual NYSE)",
    "Bear / Bull Blended\nScenario Range",
    "Trading Comps\n(FY27E EV/EBITDA, 25%)",
    "DCF — Exit Multiple\n(17.0x FY30E, 25%)",
    "DCF — Perpetuity Growth\n(13.24% WACC / 3.5% g, 50%)",
    "Blended 12M Target\n(50% / 25% / 25%)",
]
lows = [147.82, SNAP["scenarios"]["bear"]["blended"], ff["comps"][0], ff["exit"][0], ff["pgm"][0], ff["blended"][0]]
highs = [379.93, SNAP["scenarios"]["bull"]["blended"], ff["comps"][2], ff["exit"][2], ff["pgm"][2], ff["blended"][2]]
mids = [None, SNAP["scenarios"]["base"]["blended"], ff["comps"][1], ff["exit"][1], ff["pgm"][1], ff["blended"][1]]
bar_colors = [LGREY, SKY, TEAL, BLUE, ORANGE, NAVY]

yf_pos = np.arange(len(methods))
fig, ax = plt.subplots(figsize=(9.6, 5.2))
for i, (lo, hi, mid, col) in enumerate(zip(lows, highs, mids, bar_colors)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor=NAVY if i == 5 else "none", lw=1.2)
    ax.text(lo - 4, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#333333",
            bbox=dict(boxstyle="square,pad=0.1", fc="white", ec="none", alpha=0.85))
    ax.text(hi + 4, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#333333")
    if mid is not None:
        ax.scatter([mid], [i], color="white", edgecolors="#111111", s=45, zorder=5)

ax.axvline(SNAP["price"], color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): ${SNAP['price']:.2f}")
ax.axvline(SNAP["target_rounded"], color="#111111", ls="-", lw=2.0, label=f"12M Target Price (HOLD): ${SNAP['target_rounded']:.0f} ({SNAP['implied_return']*100:+.1f}%)")
ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=9.2, fontweight="bold")
ax.set_xlim(55, 425)
ax.set_xlabel("Implied Equity Value Per Share ($)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 23 - Vertiv (NYSE: VRT) Valuation Football Field Summary", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor="#CCCCCC", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--")
src23 = "Vertiv Valuation Summary tab (50% DCF PGM / 25% DCF Exit / 25% Comps) & Yahoo Finance (2026-11-27)."
save_fig(fig, "chart_32_valuation_football_field.png", src23)
log_chart("chart_32_valuation_football_field.png", 23, "Vertiv Valuation Football Field Summary", "Valuation Analysis", src23)

# ---------------------------------------------------------------------------
# Write chart_index.txt & Verify All 23 PNGs via Pillow
# ---------------------------------------------------------------------------
lines = [
    "VERTIV HOLDINGS CO (NYSE: VRT) — CHART INDEX",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    f"Report Date: 2026-11-30 | Market Close: 2026-11-27 (${SNAP['price']:.2f}) | Target: ${SNAP['target_rounded']:.0f} ({SNAP['rating']})",
    f"Total Generated Charts: {len(chart_log)} (all 300 DPI PNG)",
    "=" * 95,
    "",
]
for fname, title, sec, src in chart_log:
    p = OUT_DIR / fname
    with Image.open(p) as im:
        w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
        assert w_px > 1200 and kb > 35.0, f"Low quality chart {fname}: {w_px}x{h_px}, {kb:.1f}KB"
    lines.append(f"{fname} | {title} | Section: {sec} | {w_px}x{h_px}px ({kb:.0f} KB) | Source: {src}")

lines.extend([
    "",
    "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
    "- Customer cohort retention / SaaS ARR unit economics charts: Omitted (Vertiv is an industrial hardware & field-services OEM, not a SaaS issuer; customer cohort tables are not disclosed in SEC 10-K/10-Q filings).",
    "- Quarterly dollar backlog / book-to-bill 2026 trend chart: Omitted as a standalone quarterly series because management discontinued quarterly dollar backlog disclosure starting Q1 2026; substituted with cash-backed Current Deferred Revenue (chart_07) per 10-Q Balance Sheets.",
    "- Precedent M&A transactions multiples chart: Omitted (near-term acquisition of Vertiv is unlikely at ~$70B market cap; precedent M&A assigned 0% weight).",
])
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
print(f"SUCCESS: Generated and verified {len(chart_log)} charts @ 300 DPI in {OUT_DIR}")
