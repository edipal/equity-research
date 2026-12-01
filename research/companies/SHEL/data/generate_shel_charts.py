#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator for Shell plc (NYSE: SHEL)
Generates 22 publication-grade 300 DPI PNG charts directly from recalculated Excel cached values
and verified yfinance market CSVs, plus chart_index.txt.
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
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO / "research/companies/SHEL/data"
CHARTS_DIR = REPO / "research/companies/SHEL/reports/charts"
CHARTS_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2A9D8F"
GREEN = "#4E9A4E"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"

PALETTE = [NAVY, BLUE, TEAL, AMBER, "#8C564B", GREY]

exact = json.loads((DATA_DIR / "exact_model_dump.json").read_text())
snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
periods = exact["periods"]  # 10 periods: FY23A..FY31E
# Clean annual series (exclude LTM Q3 26A index 3 when plotting annual trajectory FY23A-FY31E)
ann_idx = [0, 1, 2, 4, 5, 6, 7, 8, 9]
ann_lbls = [periods[i] for i in ann_idx]  # FY23A, FY24A, FY25A, FY26E..FY31E


def pick_ann(vals):
    return [float(vals[i]) for i in ann_idx]


def finish_chart(fig, fname: str, source: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.2, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    out = CHARTS_DIR / fname
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


manifest_entries = []


def reg(fname, title, section, source):
    manifest_entries.append((fname, title, section, source))


# =============================================================================
# 1. chart_01: Stock Price Performance (24M Normalized vs S&P 500, XLE & Brent)
# =============================================================================
shel_h = pd.read_csv(DATA_DIR / "hist_shel.csv", index_col=0, parse_dates=True).loc["2024-11-27":"2026-11-27"]
spx_h = pd.read_csv(DATA_DIR / "hist_gspc.csv", index_col=0, parse_dates=True).loc["2024-11-27":"2026-11-27"]
xle_h = pd.read_csv(DATA_DIR / "hist_xle.csv", index_col=0, parse_dates=True).loc["2024-11-27":"2026-11-27"]
bz_h = pd.read_csv(DATA_DIR / "hist_bz_f.csv", index_col=0, parse_dates=True).loc["2024-11-27":"2026-11-27"]

df_p = pd.DataFrame({
    "SHEL": shel_h["Close"],
    "S&P 500": spx_h["Close"],
    "XLE": xle_h["Close"],
    "Brent": bz_h["Close"],
}).dropna()
df_norm = df_p / df_p.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.8), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
ax1.plot(df_norm.index, df_norm["SHEL"], color=NAVY, lw=2.3, label=f"Shell plc (NYSE: SHEL) — ${shel_h['Close'].iloc[-1]:.2f}")
ax1.plot(df_norm.index, df_norm["XLE"], color=AMBER, lw=1.6, ls="--", label="Energy Sector ETF (XLE)")
ax1.plot(df_norm.index, df_norm["S&P 500"], color=GREY, lw=1.5, ls=":", label="S&P 500 (^GSPC)")
ax1.axhline(100, color="#999999", lw=0.8, ls="-.")
ax1.set_ylabel("Indexed Price (Nov 2024 = 100)", fontsize=10, fontweight="bold")
ax1.set_title("Figure 1 — Shell plc (NYSE: SHEL) 24-Month Indexed Price Performance vs. XLE & S&P 500", fontsize=12, fontweight="bold", pad=10)
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
clean_ax(ax1)

ax2.bar(shel_h.index, shel_h["Volume"] / 1e6, color=LTBLUE, alpha=0.65, width=2.0)
ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold")
ax2.set_xlabel("Date", fontsize=9.5, fontweight="bold")
clean_ax(ax2)
finish_chart(fig, "chart_01_stock_price_performance.png", "yfinance market data through 2026-11-27 close (SHEL $95.47, 52W $68.62–$109.37).")
reg("chart_01_stock_price_performance.png", "Figure 1 — 24-Month Indexed Stock Performance vs. XLE & S&P 500", "Page 1 Summary", "yfinance (2026-11-27)")

# =============================================================================
# 2. chart_02: Consolidated Revenue & YoY Growth (FY2023A–FY2031E)
# =============================================================================
rev_ann = [v / 1e3 for v in pick_ann(exact["is"]["6"]["vals"])]
yoy_ann = [None if exact["is"]["7"]["vals"][i] is None else exact["is"]["7"]["vals"][i] * 100 for i in ann_idx]

fig, ax1 = plt.subplots(figsize=(9, 4.9))
x = np.arange(len(ann_lbls))
bars = ax1.bar(x, rev_ann, width=0.58, color=[NAVY]*3 + [BLUE]*6, alpha=0.9, label="Consolidated Revenue ($B)")
for i, v in enumerate(rev_ann):
    ax1.text(i, v + 5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
ax1.axvline(2.5, color="#595959", ls="--", lw=1.1)
ax1.text(2.65, max(rev_ann)*1.08, "Projected (Base Case [ASSUMPTION]) →", fontsize=8.5, color="#595959")
ax1.set_ylim(0, max(rev_ann)*1.18)
ax1.set_xticks(x)
ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax1.set_ylabel("Consolidated Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
clean_ax(ax1)

ax2 = ax1.twinx()
vx = [i for i, y in enumerate(yoy_ann) if y is not None]
vy = [yoy_ann[i] for i in vx]
ax2.plot(vx, vy, color=AMBER, marker="o", lw=2.0, label="YoY Growth (%)")
ax2.axhline(0, color="#AAAAAA", lw=0.7, ls=":")
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=AMBER)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
lines1, l1 = ax1.get_legend_handles_labels()
lines2, l2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
finish_chart(fig, "chart_02_revenue_and_growth.png", "Shell FY2025 Form 20-F, Q3 2026 Form 6-K, and Analyst Base Case Model [ASSUMPTION].")
reg("chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue Trajectory & YoY Growth", "Financial Analysis", "20-F / Model")

# =============================================================================
# 3. chart_03 (CORE PRIORITY ⭐): Revenue by IFRS Operating Segment — Stacked Area
# =============================================================================
seg_map = {
    "Marketing": [v/1e3 for v in pick_ann(exact["rev_model"]["18"]["vals"])],
    "Chemicals & Products": [v/1e3 for v in pick_ann(exact["rev_model"]["19"]["vals"])],
    "Integrated Gas": [v/1e3 for v in pick_ann(exact["rev_model"]["16"]["vals"])],
    "Renewables & Energy Sol.": [v/1e3 for v in pick_ann(exact["rev_model"]["20"]["vals"])],
    "Upstream (3rd-Party)*": [v/1e3 for v in pick_ann(exact["rev_model"]["17"]["vals"])],
}
fig, ax = plt.subplots(figsize=(9.2, 5.2))
ax.stackplot(x, *seg_map.values(), labels=list(seg_map.keys()), colors=[NAVY, BLUE, TEAL, AMBER, GREY], alpha=0.88)
ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
ax.text(2.65, 368, "Projected (Base Case) →", fontsize=8.8, color="#333333", fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("Third-Party Revenue ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 405)
ax.set_title("Figure 3 — Third-Party Revenue by IFRS Operating Segment (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
clean_ax(ax)
finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "Shell FY2025 20-F Note 7, Q3 2026 6-K Note 2 & Model [ASSUMPTION]. *Upstream sells primarily inter-segment.")
reg("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Third-Party Revenue by IFRS Segment (Stacked Area) [CORE]", "Financial Analysis", "20-F Note 7 / Model")

# =============================================================================
# 4. chart_04 (CORE PRIORITY ⭐): Revenue by Geographic Origin — Stacked Bar
# =============================================================================
geo_map = {
    "Europe (incl. UK)": [v/1e3 for v in pick_ann(exact["rev_model"]["35"]["vals"])],
    "Asia, Oceania & Africa": [v/1e3 for v in pick_ann(exact["rev_model"]["36"]["vals"])],
    "United States (USA)": [v/1e3 for v in pick_ann(exact["rev_model"]["37"]["vals"])],
    "Other Americas (incl. Canada/ARC)": [v/1e3 for v in pick_ann(exact["rev_model"]["38"]["vals"])],
}
fig, ax = plt.subplots(figsize=(9.2, 5.2))
bottom = np.zeros(len(ann_lbls))
for idx_g, (g_lbl, g_vals) in enumerate(geo_map.items()):
    arr = np.array(g_vals)
    ax.bar(x, arr, width=0.60, bottom=bottom, label=g_lbl, color=[NAVY, BLUE, TEAL, AMBER][idx_g], alpha=0.92)
    bottom += arr
for i, tot in enumerate(bottom):
    ax.text(i, tot + 5, f"${tot:.0f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
ax.axvline(2.5, color="#333333", ls="--", lw=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("Third-Party Revenue ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, max(bottom)*1.16)
ax.set_title("Figure 4 — Consolidated Revenue by Geographic Origin (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
clean_ax(ax)
finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Shell FY2025 Form 20-F Note 7 (p.249) & Analyst Geographic Mix Projections [ASSUMPTION].")
reg("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geographic Origin (Stacked Bar) [CORE]", "Financial Analysis", "20-F Note 7 / Model")

# =============================================================================
# 5. chart_05: Commodity Price Deck (Brent Crude & EU TTF/LNG — Bear/Base/Bull)
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
fcst_x = np.arange(len(ann_lbls))
brent_base = pick_ann(exact["rev_model"]["6"]["vals"])
brent_bear = brent_base[:3] + [90, 62, 60, 60, 60, 60]
brent_bull = brent_base[:3] + [94, 90, 86, 86, 86, 86]
ax1.plot(fcst_x, brent_bull, color=GREEN, lw=2.0, marker="^", label="Bull ($86/b mid-cycle)")
ax1.plot(fcst_x, brent_base, color=NAVY, lw=2.4, marker="o", label="Base ($75/b mid-cycle)")
ax1.plot(fcst_x, brent_bear, color=RED, lw=2.0, marker="v", label="Bear ($60/b mid-cycle)")
ax1.fill_between(fcst_x[3:], brent_bear[3:], brent_bull[3:], color=LTBLUE, alpha=0.18)
ax1.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax1.set_xticks(fcst_x); ax1.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.5)
ax1.set_ylabel("Brent Crude ($/bbl)", fontsize=9.5, fontweight="bold")
ax1.set_title("Brent Crude Price Deck ($/bbl)", fontsize=10.5, fontweight="bold")
ax1.legend(loc="lower left", fontsize=8)
clean_ax(ax1)

ttf_base = pick_ann(exact["rev_model"]["7"]["vals"])
ttf_bear = ttf_base[:3] + [13.0, 8.5, 8.0, 8.0, 8.2, 8.5]
ttf_bull = ttf_base[:3] + [14.0, 12.8, 12.2, 12.0, 12.2, 12.5]
ax2.plot(fcst_x, ttf_bull, color=GREEN, lw=2.0, marker="^", label="Bull ($12.2/MMBtu)")
ax2.plot(fcst_x, ttf_base, color=NAVY, lw=2.4, marker="o", label="Base ($10.5/MMBtu)")
ax2.plot(fcst_x, ttf_bear, color=RED, lw=2.0, marker="v", label="Bear ($8.0/MMBtu)")
ax2.fill_between(fcst_x[3:], ttf_bear[3:], ttf_bull[3:], color=LTBLUE, alpha=0.18)
ax2.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax2.set_xticks(fcst_x); ax2.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.5)
ax2.set_ylabel("EU TTF / LNG ($/MMBtu)", fontsize=9.5, fontweight="bold")
ax2.set_title("Global LNG / EU TTF Benchmark Deck", fontsize=10.5, fontweight="bold")
ax2.legend(loc="lower left", fontsize=8)
clean_ax(ax2)
fig.suptitle("Figure 5 — Commodity Price Deck: Historical Actuals & Bear / Base / Bull Forecasts", fontsize=12, fontweight="bold", y=1.01)
finish_chart(fig, "chart_05_commodity_price_deck.png", "Shell FY2025 Form 20-F (p.42), yfinance spot (2026-11-27), and Analyst Scenario Deck [ASSUMPTION].")
reg("chart_05_commodity_price_deck.png", "Figure 5 — Bear / Base / Bull Brent Crude & LNG Commodity Deck", "Industry & Assumptions", "20-F / Model")

# =============================================================================
# 6. chart_06: 9M 2026 vs 9M 2025 Segment Adjusted Earnings & Adjusted EBITDA
# =============================================================================
segs_5 = ["Integrated Gas", "Upstream", "Marketing", "Chemicals &\nProducts", "Renewables &\nEnergy Sol."]
ae_9m25 = [6.363, 5.873, 3.416, 1.117, 0.041]
ae_9m26 = [7.546, 9.052, 3.827, 8.657, 0.716]
eb_9m26 = [14.060, 25.421, 6.816, 14.409, 1.133]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
sx = np.arange(len(segs_5))
w = 0.36
ax1.bar(sx - w/2, ae_9m25, w, color=LTGREY, edgecolor=GREY, label="9M 2025A")
ax1.bar(sx + w/2, ae_9m26, w, color=NAVY, label="9M 2026A")
for i, v in enumerate(ae_9m26):
    ax1.text(i + w/2, v + 0.2, f"${v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_xticks(sx); ax1.set_xticklabels(segs_5, fontsize=8.3)
ax1.set_ylabel("Adjusted Earnings ($B)", fontsize=9.5, fontweight="bold")
ax1.set_title("9M 2026 vs. 9M 2025 Adjusted Earnings", fontsize=10.5, fontweight="bold")
ax1.legend(loc="upper right", fontsize=8.5)
clean_ax(ax1)

bars2 = ax2.bar(sx, eb_9m26, width=0.55, color=[TEAL, NAVY, BLUE, AMBER, GREEN])
for i, v in enumerate(eb_9m26):
    ax2.text(i, v + 0.4, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
ax2.set_xticks(sx); ax2.set_xticklabels(segs_5, fontsize=8.3)
ax2.set_ylabel("9M 2026 Adjusted EBITDA ($B)", fontsize=9.5, fontweight="bold")
ax2.set_title("9M 2026 Adjusted EBITDA Mix ($61.2B Total)", fontsize=10.5, fontweight="bold")
ax2.set_ylim(0, 29)
clean_ax(ax2)
fig.suptitle("Figure 6 — Segment Profitability Inflection: 9M 2026 Adjusted Earnings & EBITDA", fontsize=12, fontweight="bold", y=1.01)
finish_chart(fig, "chart_06_segment_profitability_9m26.png", "Shell plc Q3 2026 Unaudited Condensed Interim Financial Report (Form 6-K filed 2026-10-29, Note 2 & APM A).")
reg("chart_06_segment_profitability_9m26.png", "Figure 6 — 9M 2026 vs. 9M 2025 Segment Adjusted Earnings & EBITDA", "Company 101 / Segments", "Q3 2026 6-K")

# =============================================================================
# 7. chart_07: LNG Liquefaction & Global LNG Sales Trajectory (CMD25 4-5% Growth)
# =============================================================================
lng_liq = pick_ann(exact["rev_model"]["11"]["vals"])
lng_sls = pick_ann(exact["rev_model"]["12"]["vals"])

fig, ax = plt.subplots(figsize=(9, 4.8))
ax.bar(x - 0.19, lng_sls, width=0.38, color=NAVY, label="Total LNG Sales Volumes (mtpa — incl. Pavilion & 3rd-Party)")
ax.bar(x + 0.19, lng_liq, width=0.38, color=TEAL, label="Equity LNG Liquefaction Volumes (mtpa — incl. LNG Canada)")
for i in range(len(ann_lbls)):
    ax.text(i - 0.19, lng_sls[i] + 1.2, f"{lng_sls[i]:.1f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i + 0.19, lng_liq[i] + 1.2, f"{lng_liq[i]:.1f}", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
ax.text(2.65, 98, "CMD25 Target: 4%-5% p.a. LNG Sales Growth →", fontsize=8.5, color="#595959", fontweight="bold")
ax.set_ylim(0, 108)
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("Million Tonnes per Annum (mtpa)", fontsize=10, fontweight="bold")
ax.set_title("Figure 7 — Global #1 LNG Franchise: Liquefaction & Total Sales Volume Growth (FY2023A–FY2031E)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
clean_ax(ax)
finish_chart(fig, "chart_07_lng_volume_growth.png", "Shell FY2025 Form 20-F, Q3 2026 6-K, CMD25 (March 2025) & Analyst Estimates [ASSUMPTION].")
reg("chart_07_lng_volume_growth.png", "Figure 7 — Global LNG Liquefaction & Sales Volume Growth", "Integrated Gas / Moat", "20-F / CMD25 / Model")

# =============================================================================
# 8. chart_08: Upstream & Integrated Gas Production + ARC Resources Step-Up
# =============================================================================
prod_ann = pick_ann(exact["rev_model"]["10"]["vals"])
fig, ax = plt.subplots(figsize=(9, 4.6))
cols_p = [GREY]*3 + [BLUE] + [NAVY]*5
ax.bar(x, prod_ann, width=0.58, color=cols_p, alpha=0.92)
for i, v in enumerate(prod_ann):
    ax.text(i, v + 45, f"{v:,.0f}", ha="center", fontsize=8.2, fontweight="bold")
ax.annotate("ARC Resources Closed Sept 2, 2026\n(+370 kboe/d Montney; full-yr in FY27E)",
            xy=(4, prod_ann[4]), xytext=(1.5, 3420),
            arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.6),
            fontsize=8.8, fontweight="bold", color=AMBER,
            bbox=dict(boxstyle="round,pad=0.3", fc="#FFF6EC", ec=AMBER))
ax.axvline(2.5, color="#595959", ls="--", lw=1.1)
ax.set_ylim(0, 3800)
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("Total Oil & Gas Production (kboe/d)", fontsize=10, fontweight="bold")
ax.set_title("Figure 8 — Total Oil & Gas Production Profile: ARC Resources & Deepwater Ramp (kboe/d)", fontsize=11.8, fontweight="bold", pad=12)
clean_ax(ax)
finish_chart(fig, "chart_08_production_arc_ramp.png", "Shell FY2025 20-F, Q3 2026 6-K Note 8 (ARC Resources), and Analyst Projections [ASSUMPTION].")
reg("chart_08_production_arc_ramp.png", "Figure 8 — Total Oil & Gas Production Profile (ARC Resources Ramp)", "Company 101 / Upstream", "Q3 2026 6-K / Model")

# =============================================================================
# 9. chart_09: Global LNG Market TAM Expansion & Shell Position (2024–2040E)
# =============================================================================
tam_yrs = ["2024A", "2025A", "2026E", "2030E", "2035E", "2040E"]
tam_global = [407, 420, 442, 545, 625, 680]  # Shell LNG Outlook / IEA mid-range [ASSUMPTION]
shel_share = [65.8, 69.5, 75.5, 90.1, 102.0, 112.0]  # Shell LNG sales [ASSUMPTION post-2031]

fig, ax1 = plt.subplots(figsize=(9, 4.7))
tx = np.arange(len(tam_yrs))
ax1.bar(tx, tam_global, width=0.52, color=LTBLUE, alpha=0.75, label="Global LNG Market Demand (mtpa)")
ax1.bar(tx, shel_share, width=0.52, color=NAVY, label="Shell Portfolio LNG Sales (mtpa)")
for i in range(len(tam_yrs)):
    ax1.text(i, tam_global[i] + 12, f"{tam_global[i]} mt", ha="center", fontsize=8.5, fontweight="bold", color="#333333")
    pct = shel_share[i] / tam_global[i] * 100
    ax1.text(i, shel_share[i] / 2, f"{shel_share[i]:.0f} mt\n({pct:.1f}%)", ha="center", va="center", fontsize=8, fontweight="bold", color="white")
ax1.set_xticks(tx); ax1.set_xticklabels(tam_yrs)
ax1.set_ylabel("LNG Volume (Million Tonnes per Annum)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, 770)
ax1.set_title("Figure 9 — Secular Global LNG Market Expansion (TAM) & Shell Market Share (2024A–2040E)", fontsize=11.8, fontweight="bold", pad=12)
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
clean_ax(ax1)
finish_chart(fig, "chart_09_global_lng_tam.png", "Shell LNG Outlook, IEA Scenarios, FY2025 20-F & Analyst Estimates [ASSUMPTION].")
reg("chart_09_global_lng_tam.png", "Figure 9 — Secular Global LNG TAM Expansion & Shell Share", "Market Opportunity (TAM)", "Shell LNG Outlook / Model")

# =============================================================================
# 10. chart_10: Gross Margin & Operating Cost Discipline (% of Revenue)
# =============================================================================
gm_ann = [v*100 for v in pick_ann(exact["is"]["11"]["vals"])]
pm_ann = [exact["is"]["12"]["vals"][i]/exact["is"]["6"]["vals"][i]*100 for i in ann_idx]
sga_ann = [exact["is"]["13"]["vals"][i]/exact["is"]["6"]["vals"][i]*100 for i in ann_idx]

fig, ax = plt.subplots(figsize=(9, 4.7))
ax.plot(x, gm_ann, color=NAVY, marker="o", lw=2.4, label="Gross Margin (% of Rev)")
ax.plot(x, [pm_ann[i]+sga_ann[i] for i in range(len(x))], color=RED, marker="s", lw=2.0, ls="--", label="Prod & Mfg + SG&A (% of Rev)")
ax.plot(x, pm_ann, color=AMBER, marker="^", lw=1.6, ls=":", label="Prod & Mfg OpEx (% of Rev)")
ax.plot(x, sga_ann, color=TEAL, marker="d", lw=1.6, ls=":", label="SG&A (% of Rev)")
for i in [0, 2, 3, 4, 8]:
    ax.text(i, gm_ann[i] + 0.9, f"{gm_ann[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("Percentage of Consolidated Revenue (%)", fontsize=10, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(0, 40)
ax.set_title("Figure 10 — Gross Margin & Structural Cost Reduction Trajectory (% of Revenue)", fontsize=11.8, fontweight="bold", pad=12)
ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.5)
clean_ax(ax)
finish_chart(fig, "chart_10_gross_margin_and_opex.png", "Shell FY2025 20-F ($5.1B structural cost cuts achieved by YE25), Q3 2026 6-K & Base Model [ASSUMPTION].")
reg("chart_10_gross_margin_and_opex.png", "Figure 10 — Gross Margin & Structural OpEx Discipline", "Financial Analysis", "20-F / Model")

# =============================================================================
# 11. chart_11: IFRS EBITDA, EBIT & Margin Evolution (FY2023A–FY2031E)
# =============================================================================
ebitda_ann = [v/1e3 for v in pick_ann(exact["is"]["19"]["vals"])]
ebit_ann = [v/1e3 for v in pick_ann(exact["is"]["17"]["vals"])]
eb_mgn = [v*100 for v in pick_ann(exact["is"]["20"]["vals"])]
ebit_mgn = [v*100 for v in pick_ann(exact["is"]["18"]["vals"])]

fig, ax1 = plt.subplots(figsize=(9, 4.9))
ax1.bar(x - 0.18, ebitda_ann, width=0.36, color=NAVY, label="IFRS EBITDA ($B)")
ax1.bar(x + 0.18, ebit_ann, width=0.36, color=LTBLUE, label="IFRS EBIT — SBC Expensed ($B)")
for i in range(len(x)):
    ax1.text(i - 0.18, ebitda_ann[i] + 1.5, f"${ebitda_ann[i]:.1f}B", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
ax1.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax1.set_ylim(0, 102)
ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax1.set_ylabel("Earnings ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
clean_ax(ax1)

ax2 = ax1.twinx()
ax2.plot(x, eb_mgn, color=AMBER, marker="o", lw=2.1, label="EBITDA Margin (%)")
ax2.plot(x, ebit_mgn, color=TEAL, marker="s", lw=1.8, ls="--", label="EBIT Margin (%)")
ax2.set_ylim(0, 32)
ax2.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold", color=AMBER)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 11 — IFRS EBITDA, EBIT & Margin Normalization (FY2023A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
finish_chart(fig, "chart_11_ebitda_ebit_margins.png", "Shell FY2025 20-F, Q3 2026 6-K & Analyst Base Case Model [ASSUMPTION].")
reg("chart_11_ebitda_ebit_margins.png", "Figure 11 — IFRS EBITDA, EBIT & Margin Evolution", "Financial Analysis", "20-F / Model")

# =============================================================================
# 12. chart_12: CFFO, Cash CapEx & Organic Free Cash Flow Generation
# =============================================================================
cffo_ann = [v/1e3 for v in pick_ann(exact["cf"]["12"]["vals"])]
capex_ann = [abs(v)/1e3 for v in pick_ann(exact["cf"]["17"]["vals"])]
fcf_ann = [v/1e3 for v in pick_ann(exact["cf"]["37"]["vals"])]

fig, ax = plt.subplots(figsize=(9.2, 4.9))
w = 0.27
ax.bar(x - w, cffo_ann, w, color=NAVY, label="Cash Flow from Operations (CFFO)")
ax.bar(x, capex_ann, w, color=AMBER, label="Total Cash CapEx (CMD25 $20–$22B)")
ax.bar(x + w, fcf_ann, w, color=TEAL, label="Organic Free Cash Flow (CFFO - CapEx - Int)")
for i in range(len(x)):
    ax.text(i - w, cffo_ann[i] + 1.2, f"${cffo_ann[i]:.0f}", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.text(i + w, fcf_ann[i] + 1.2, f"${fcf_ann[i]:.0f}", ha="center", fontsize=7.6, fontweight="bold", color=TEAL)
ax.axhline(22.0, color=AMBER, ls=":", lw=1.1, label="CMD25 Organic CapEx Ceiling ($22B)")
ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax.set_ylim(0, 82)
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
ax.set_title("Figure 12 — Cash Flow Machine: CFFO, Disciplined CapEx & Organic Free Cash Flow ($B)", fontsize=11.8, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
clean_ax(ax)
finish_chart(fig, "chart_12_cffo_capex_fcf.png", "Shell FY2025 20-F, Q3 2026 6-K, CMD25 Guidance & Analyst Base Model [ASSUMPTION].")
reg("chart_12_cffo_capex_fcf.png", "Figure 12 — CFFO, Cash CapEx & Organic Free Cash Flow", "Financial Analysis", "20-F / Model")

# =============================================================================
# 13. chart_13: Shareholder Returns Flywheel (Dividends + Buybacks & % CFFO + Share Count)
# =============================================================================
divs_ann = [abs(v)/1e3 for v in pick_ann(exact["cf"]["25"]["vals"])]
bb_ann = [abs(v)/1e3 for v in pick_ann(exact["cf"]["27"]["vals"])]
payout_ann = [v*100 for v in pick_ann(exact["cf"]["40"]["vals"])]
adr_sh = [v/2.0 for v in pick_ann(exact["is"]["34"]["vals"])]  # Ending ADR-equiv M shares

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.7))
ax1.bar(x, divs_ann, width=0.58, color=BLUE, label="Cash Dividends ($B)")
ax1.bar(x, bb_ann, width=0.58, bottom=divs_ann, color=NAVY, label="Share Buybacks ($B)")
for i in range(len(x)):
    tot = divs_ann[i] + bb_ann[i]
    ax1.text(i, tot + 0.6, f"${tot:.1f}B\n({payout_ann[i]:.0f}%)", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)
ax1.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax1.set_ylim(0, 34)
ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.2)
ax1.set_ylabel("Distributions ($B) / [% of CFFO]", fontsize=9.2, fontweight="bold")
ax1.set_title("CMD25 40%-50% CFFO Shareholder Returns", fontsize=10.5, fontweight="bold")
ax1.legend(loc="upper left", fontsize=8)
clean_ax(ax1)

ax2.plot(x, adr_sh, color=TEAL, marker="o", lw=2.4, label="Ending ADR-Equiv Shares (M, 2:1)")
ax2.fill_between(x, min(adr_sh)*0.9, adr_sh, color=TEAL, alpha=0.14)
for i in [0, 2, 3, 4, 8]:
    ax2.text(i, adr_sh[i] + 55, f"{adr_sh[i]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax2.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax2.set_ylim(1900, 3550)
ax2.set_xticks(x); ax2.set_xticklabels(ann_lbls, rotation=35, ha="right", fontsize=8.2)
ax2.set_ylabel("Ending ADR-Equivalent Shares (Millions)", fontsize=9.2, fontweight="bold")
ax2.set_title("Buyback Share Count Reduction (-34% FY23-31E)", fontsize=10.5, fontweight="bold")
ax2.legend(loc="upper right", fontsize=8)
clean_ax(ax2)
fig.suptitle("Figure 13 — Capital Allocation Flywheel: Dividends, Buybacks & Per-ADR Share Shrinking", fontsize=12, fontweight="bold", y=1.01)
finish_chart(fig, "chart_13_shareholder_returns_flywheel.png", "Shell FY2025 20-F, Q3 2026 6-K ($5B Q3 buyback) & Analyst Base Model [ASSUMPTION].")
reg("chart_13_shareholder_returns_flywheel.png", "Figure 13 — Shareholder Returns Flywheel & Share Count Reduction", "Financial Analysis / Capital Allocation", "20-F / Model")

# =============================================================================
# 14. chart_14: Bear / Base / Bull Scenario Comparison (FY2027E & FY2031E EBITDA & EPS)
# =============================================================================
sc_lbls = ["Bear Case\n($60/b Brent)", "Base Case\n($75/b Brent)", "Bull Case\n($86/b Brent)"]
sc_eb27 = [snap["cases"]["Bear"]["fy27_ebitda"]/1e3, snap["cases"]["Base"]["fy27_ebitda"]/1e3, snap["cases"]["Bull"]["fy27_ebitda"]/1e3]
sc_eb31 = [snap["cases"]["Bear"]["fy31_ebitda"]/1e3, snap["cases"]["Base"]["fy31_ebitda"]/1e3, snap["cases"]["Bull"]["fy31_ebitda"]/1e3]
sc_eps27 = [snap["cases"]["Bear"]["fy27_eps_adr"], snap["cases"]["Base"]["fy27_eps_adr"], snap["cases"]["Bull"]["fy27_eps_adr"]]
sc_eps31 = [snap["cases"]["Bear"]["fy31_eps_adr"], snap["cases"]["Base"]["fy31_eps_adr"], snap["cases"]["Bull"]["fy31_eps_adr"]]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
sx3 = np.arange(3)
ax1.bar(sx3 - 0.18, sc_eb27, 0.35, color=LTBLUE, label="FY2027E IFRS EBITDA")
ax1.bar(sx3 + 0.18, sc_eb31, 0.35, color=NAVY, label="FY2031E IFRS EBITDA")
for i in range(3):
    ax1.text(i - 0.18, sc_eb27[i]+1.5, f"${sc_eb27[i]:.1f}B", ha="center", fontsize=8.3, fontweight="bold")
    ax1.text(i + 0.18, sc_eb31[i]+1.5, f"${sc_eb31[i]:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
ax1.set_xticks(sx3); ax1.set_xticklabels(sc_lbls, fontsize=9)
ax1.set_ylabel("IFRS EBITDA ($B)", fontsize=9.5, fontweight="bold")
ax1.set_ylim(0, 105)
ax1.set_title("EBITDA Across Macro Scenarios", fontsize=10.5, fontweight="bold")
ax1.legend(loc="upper left", fontsize=8.3)
clean_ax(ax1)

ax2.bar(sx3 - 0.18, sc_eps27, 0.35, color=AMBER, label="FY2027E Diluted EPS ($/ADR)")
ax2.bar(sx3 + 0.18, sc_eps31, 0.35, color=TEAL, label="FY2031E Diluted EPS ($/ADR)")
for i in range(3):
    ax2.text(i - 0.18, sc_eps27[i]+0.4, f"${sc_eps27[i]:.2f}", ha="center", fontsize=8.3, fontweight="bold")
    ax2.text(i + 0.18, sc_eps31[i]+0.4, f"${sc_eps31[i]:.2f}", ha="center", fontsize=8.3, fontweight="bold", color=TEAL)
ax2.set_xticks(sx3); ax2.set_xticklabels(sc_lbls, fontsize=9)
ax2.set_ylabel("Diluted EPS ($/NYSE ADR, 2:1)", fontsize=9.5, fontweight="bold")
ax2.set_ylim(0, 26)
ax2.set_title("Per-ADR EPS Compounding (Buyback Leverage)", fontsize=10.5, fontweight="bold")
ax2.legend(loc="upper left", fontsize=8.3)
clean_ax(ax2)
fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating & Earnings Comparison", fontsize=12, fontweight="bold", y=1.01)
finish_chart(fig, "chart_14_scenario_ebitda_eps.png", "Analyst 3-Statement Model Scenarios Tab (Case 1/2/3 live recalculation) [ASSUMPTION].")
reg("chart_14_scenario_ebitda_eps.png", "Figure 14 — Bear / Base / Bull EBITDA & Per-ADR EPS Comparison", "Scenario Analysis", "Model Scenarios Tab")

# =============================================================================
# 15. chart_15: Per-ADR Earnings & Organic FCF Compounding (EPS vs DPS vs FCF/ADR)
# =============================================================================
eps_adr = pick_ann(exact["is"]["39"]["vals"])
dps_adr = pick_ann(exact["is"]["41"]["vals"])
fcf_adr = pick_ann(exact["cf"]["38"]["vals"])

fig, ax = plt.subplots(figsize=(9, 4.7))
ax.plot(x, eps_adr, color=NAVY, marker="o", lw=2.4, label="IFRS Diluted EPS ($/ADR, 2:1)")
ax.plot(x, fcf_adr, color=TEAL, marker="s", lw=2.2, ls="--", label="Organic FCF per ADR ($/ADR)")
ax.plot(x, dps_adr, color=AMBER, marker="^", lw=2.0, label="Declared Dividend per ADR ($/ADR, +4% p.a.)")
for i in [0, 2, 3, 4, 8]:
    ax.text(i, eps_adr[i] + 0.45, f"${eps_adr[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(i, fcf_adr[i] - 0.95, f"${fcf_adr[i]:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
ax.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax.set_ylim(0, max(max(eps_adr), max(fcf_adr))*1.18)
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("USD per NYSE: SHEL ADR ($)", fontsize=10, fontweight="bold")
ax.set_title("Figure 15 — Per-ADR Compounding: Diluted EPS, Organic FCF/ADR & Progressive Dividend", fontsize=11.8, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
clean_ax(ax)
finish_chart(fig, "chart_15_per_adr_eps_fcf_dps.png", "Shell FY2025 20-F, Q3 2026 6-K & Analyst Base Model (2:1 ADR ratio) [ASSUMPTION].")
reg("chart_15_per_adr_eps_fcf_dps.png", "Figure 15 — Per-ADR EPS, Organic FCF & Dividend Compounding", "Financial Analysis", "20-F / Model")

# =============================================================================
# 16. chart_16: Balance Sheet Fortress — Net Debt (Incl. vs Ex-Leases) & Gearing
# =============================================================================
nd_incl = [v/1e3 for v in pick_ann(exact["bs"]["45"]["vals"])]
nd_ex = [v/1e3 for v in pick_ann(exact["bs"]["46"]["vals"])]
gear_incl = [v*100 for v in pick_ann(exact["bs"]["47"]["vals"])]
gear_ex = [v*100 for v in pick_ann(exact["bs"]["48"]["vals"])]

fig, ax1 = plt.subplots(figsize=(9.2, 4.9))
ax1.bar(x - 0.18, nd_incl, 0.36, color=NAVY, label="Net Debt Incl. IFRS 16 Leases ($B)")
ax1.bar(x + 0.18, nd_ex, 0.36, color=TEAL, label="Net Debt Excl. IFRS 16 Leases ($B)")
ax1.axhline(0, color="#333333", lw=0.9)
for i in [0, 2, 3, 5, 8]:
    ax1.text(i - 0.18, nd_incl[i] + 1.2, f"${nd_incl[i]:.1f}B", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax1.text(i + 0.18, nd_ex[i] + (1.2 if nd_ex[i]>=0 else -3.2), f"${nd_ex[i]:.1f}B", ha="center", fontsize=7.6, fontweight="bold", color=TEAL)
ax1.axvline(2.5, color="#595959", ls="--", lw=1.0)
ax1.set_ylim(-25, 58)
ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax1.set_ylabel("Net Debt ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
clean_ax(ax1)

ax2 = ax1.twinx()
ax2.plot(x, gear_incl, color=AMBER, marker="o", lw=2.0, label="Gearing % (Incl. Leases)")
ax2.plot(x, gear_ex, color=RED, marker="s", lw=1.8, ls="--", label="Gearing % (Excl. Leases)")
ax2.set_ylim(-15, 28)
ax2.set_ylabel("Gearing (% of Total Capital)", fontsize=10, fontweight="bold", color=AMBER)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 16 — Balance Sheet Fortress: Net Debt (Incl. vs. Ex-IFRS 16 Leases) & Gearing", fontsize=11.8, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.2, ncol=2)
finish_chart(fig, "chart_16_net_debt_gearing_leases.png", "Shell FY2025 20-F Note 21, Q3 2026 6-K APM E & Analyst Base Model [ASSUMPTION].")
reg("chart_16_net_debt_gearing_leases.png", "Figure 16 — Net Debt (Incl. vs Ex-IFRS 16 Leases) & Gearing", "Balance Sheet & Credit", "20-F / Q3 26 6-K / Model")

# =============================================================================
# 17. chart_17: IFRS Net Income vs CCS Adjusted Earnings Reconciliation (FY23–LTM26)
# =============================================================================
rec_lbls = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A"]
ni_rec = [exact["is"]["44"]["vals"][i]/1e3 for i in range(4)]
adj_rec = [exact["is"]["47"]["vals"][i]/1e3 for i in range(4)]
ccs_rec = [exact["is"]["45"]["vals"][i]/1e3 for i in range(4)]
id_rec = [exact["is"]["46"]["vals"][i]/1e3 for i in range(4)]

fig, ax = plt.subplots(figsize=(8.8, 4.6))
rx = np.arange(4)
ax.bar(rx - 0.18, ni_rec, 0.35, color=BLUE, label="IFRS Net Income Attributable to Shareholders ($B)")
ax.bar(rx + 0.18, adj_rec, 0.35, color=NAVY, label="CCS Adjusted Earnings (Non-GAAP, $B)")
for i in range(4):
    ax.text(i - 0.18, ni_rec[i] + 0.6, f"${ni_rec[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax.text(i + 0.18, adj_rec[i] + 0.6, f"${adj_rec[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(rx); ax.set_xticklabels(rec_lbls, fontsize=9.5)
ax.set_ylim(0, 38)
ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
ax.set_title("Figure 17 — Accounting Quality: IFRS Net Income vs. CCS Adjusted Earnings (FY2023A–LTM Q3 26A)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
clean_ax(ax)
finish_chart(fig, "chart_17_ifrs_vs_ccs_reconciliation.png", "Shell FY2025 Form 20-F Note 7 & Q3 2026 Form 6-K Note 2 (explicit GAAP/IFRS vs. Non-GAAP reconciliation).")
reg("chart_17_ifrs_vs_ccs_reconciliation.png", "Figure 17 — IFRS Net Income vs. CCS Adjusted Earnings Reconciliation", "Accounting Quality", "20-F / Q3 26 6-K")

# =============================================================================
# 17b. chart_25: Cash CapEx Allocation by IFRS Segment (Capital Discipline Pullback)
# =============================================================================
cap_lbls = ["FY2023A\n($24.4B)", "FY2024A\n($21.1B)", "FY2025A\n($20.9B)", "9M 2026A\n($16.4B*)"]
cap_ig  = [4.196, 4.767, 4.689, 7.039]   # 9M 26 includes $3.3B ARC cash purchase
cap_up  = [8.343, 7.890, 9.316, 5.483]
cap_mkt = [5.790, 2.445, 1.862, 1.043]
cap_cp  = [3.014, 3.290, 3.063, 1.548]
cap_res = [2.681, 2.549, 1.866, 1.175]
cap_oth = [0.368, 0.144, 0.119, 0.073]

fig, ax = plt.subplots(figsize=(9, 4.7))
cx = np.arange(4)
bot = np.zeros(4)
for lbl_s, arr_s, col_s in [
    ("Upstream", cap_up, NAVY),
    ("Integrated Gas (9M26 incl. ARC)", cap_ig, TEAL),
    ("Chemicals & Products", cap_cp, BLUE),
    ("Marketing", cap_mkt, AMBER),
    ("Renewables & Energy Sol.", cap_res, GREEN),
    ("Corporate", cap_oth, GREY),
]:
    a = np.array(arr_s)
    ax.bar(cx, a, width=0.52, bottom=bot, color=col_s, label=lbl_s, alpha=0.92)
    bot += a
for i, tot in enumerate(bot):
    ax.text(i, tot + 0.5, f"${tot:.1f}B", ha="center", fontsize=8.8, fontweight="bold")
ax.axhline(22.0, color=RED, ls="--", lw=1.2, label="CMD25 Annual CapEx Ceiling ($22B)")
ax.set_xticks(cx); ax.set_xticklabels(cap_lbls, fontsize=9, fontweight="bold")
ax.set_ylim(0, 29)
ax.set_ylabel("Cash Capital Expenditure ($B)", fontsize=10, fontweight="bold")
ax.set_title("Figure 18 — Capital Allocation Discipline: Cash CapEx by Segment (FY2023A–9M 2026A)", fontsize=11.8, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.2, ncol=2)
clean_ax(ax)
finish_chart(fig, "chart_25_capex_by_segment.png", "Shell FY2025 Form 20-F Note 7 (p.250) & Q3 2026 Form 6-K Note 2. *9M 2026 includes $3.3B ARC cash consideration.")
reg("chart_25_capex_by_segment.png", "Figure 18 — Cash Capital Expenditure Allocation by Segment", "Capital Allocation", "20-F / Q3 26 6-K")

# =============================================================================
# 18. chart_26: Debt Maturity Profile (Bonds & Bank Debt Ex-Leases, YE2025 20-F Note 21)
# =============================================================================
mat_lbls = ["< 1 Year\n(2026)", "1–2 Years\n(2027)", "2–3 Years\n(2028)", "3–4 Years\n(2029)", "4–5 Years\n(2030)", "5+ Years\n(2031+)"]
mat_bonds = [3.922, 2.638, 5.678, 2.438, 3.771, 26.635]
mat_bank = [0.596, 0.167, 0.530, 0.230, 0.263, 0.178]
fig, ax = plt.subplots(figsize=(9, 4.6))
mx = np.arange(len(mat_lbls))
ax.bar(mx, mat_bonds, width=0.55, color=NAVY, label="US Shelf & EMTN Bonds ($45.1B)")
ax.bar(mx, mat_bank, width=0.55, bottom=mat_bonds, color=LTBLUE, label="Bank & Other Borrowings ($2.0B)")
for i in range(len(mat_lbls)):
    tot = mat_bonds[i] + mat_bank[i]
    ax.text(i, tot + 0.6, f"${tot:.1f}B", ha="center", fontsize=8.5, fontweight="bold")
ax.axhline(36.425, color=TEAL, ls="--", lw=1.6, label="Q3 2026 Cash & Equivalents ($36.4B — covers all maturities through 2030+)")
ax.set_xticks(mx); ax.set_xticklabels(mat_lbls, fontsize=9)
ax.set_ylim(0, 42)
ax.set_ylabel("Contractual Principal Maturities ($B)", fontsize=10, fontweight="bold")
ax.set_title("Figure 18 — Debt Maturity Schedule (Ex-Leases) vs. Cash Liquidity Fortress ($36.4B)", fontsize=11.8, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
clean_ax(ax)
finish_chart(fig, "chart_26_debt_maturity_schedule.png", "Shell FY2025 Form 20-F Note 21 (p.262) & Q3 2026 Form 6-K Cash ($36.4B); Ratings Aa2 / A+ / AA-.")
reg("chart_26_debt_maturity_schedule.png", "Figure 18 — Contractual Debt Maturity Profile vs. Cash Liquidity", "Balance Sheet & Credit", "20-F Note 21")

# =============================================================================
# 19. chart_28 (CORE PRIORITY ⭐): DCF Sensitivity 5x5 Heatmap (WACC vs Terminal g)
# =============================================================================
sp = exact["sens_perp"]
g_vals = [x*100 for x in sp[0][1:]]
w_vals = [row[0]*100 for row in sp[1:]]
mat = np.array([[float(c) for c in row[1:]] for row in sp[1:]], dtype=float)

df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(
    df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=95.47,
    cbar_kws={"label": "Implied Share Price ($/NYSE ADR)"},
    linewidths=0.8, linecolor="white", annot_kws={"size": 10, "weight": "bold"}, ax=ax
)
# Highlight Base Case center cell (row 2, col 2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.6))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 19 — Perpetuity DCF Sensitivity Heatmap ($/ADR; Base = $126.71, Current = $95.47)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "Live SUMPRODUCT 5×5 DCF Sensitivity Table (DCF!B74:G79); Center cell $126.71 matches DCF!C58.")
reg("chart_28_dcf_sensitivity_heatmap.png", "Figure 19 — DCF Perpetuity 5×5 Sensitivity Heatmap [CORE]", "Valuation Analysis", "Model DCF Tab")

# =============================================================================
# 20. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
# =============================================================================
pv_ufcf = exact["dcf_bridge"]["45"][1] / 1e3
pv_tv = exact["dcf_bridge"]["48"][1] / 1e3
imp_ev = exact["dcf_bridge"]["49"][1] / 1e3
g_debt = -exact["dcf_bridge"]["15"][1] / 1e3
nci_v = -exact["dcf_bridge"]["17"][1] / 1e3
cash_v = exact["dcf_bridge"]["18"][1] / 1e3
imp_eq = exact["dcf_bridge"]["57"][1] / 1e3

wf_lbls = ["PV Explicit\nUFCFs (5Y)", "PV Terminal\nValue (73.5%)", "Implied\nEV", "Less: Gross\nDebt (Incl. Leases)", "Less:\nNCI", "Plus:\nCash", "Implied\nEquity Value"]
wf_vals = [pv_ufcf, pv_tv, imp_ev, g_debt, nci_v, cash_v, imp_eq]
wf_bots = [0, pv_ufcf, 0, imp_ev + g_debt, imp_ev + g_debt + nci_v, imp_ev + g_debt + nci_v, 0]
wf_hts = [pv_ufcf, pv_tv, imp_ev, abs(g_debt), abs(nci_v), cash_v, imp_eq]
wf_cols = [BLUE, TEAL, NAVY, RED, RED, GREEN, NAVY]

fig, ax = plt.subplots(figsize=(9.4, 4.9))
wx = np.arange(len(wf_lbls))
ax.bar(wx, wf_hts, bottom=wf_bots, width=0.58, color=wf_cols, alpha=0.9)
for i, (v, b, h) in enumerate(zip(wf_vals, wf_bots, wf_hts)):
    y_txt = b + h + 8
    lbl_s = f"${v:+.1f}B" if i in (3, 4, 5) else f"${v:.1f}B"
    ax.text(i, y_txt, lbl_s, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
ax.set_xticks(wx); ax.set_xticklabels(wf_lbls, fontsize=8.5)
ax.set_ylim(0, 465)
ax.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
ax.set_title("Figure 20 — Perpetuity DCF Enterprise-to-Equity Value Bridge (USD 366.0B = USD 126.71/ADR)", fontsize=11.8, fontweight="bold", pad=12)
clean_ax(ax)
finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", "Analyst DCF Tab (Base Case: WACC 8.12%, g 1.50%, 2,888.4M Diluted ADRs) [ASSUMPTION].")
reg("chart_29_dcf_value_bridge_waterfall.png", "Figure 20 — DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", "Model DCF Tab")

# =============================================================================
# 21. chart_30 & chart_31: Peer Multiples Comparison (EV/EBITDA, EV/DACF, FCF Yield)
# =============================================================================
# Extract 10 peers + SHEL from comps_rows
p_rows = exact["comps_rows"][:10] + [exact["comps_rows"][-1]]
tickers_c = [r[1] for r in p_rows]
ev_eb_c = [float(r[10]) for r in p_rows]
ev_dacf_c = [float(r[11]) for r in p_rows]
fcf_y_c = [float(r[13])*100 for r in p_rows]
eb_mgn_c = [float(r[7])*100 for r in p_rows]

# chart_30: Scatter — FCF Yield (%) vs EV/EBITDA (x) showing Shell's Transatlantic Discount!
fig, ax = plt.subplots(figsize=(8.8, 5.0))
for i, t in enumerate(tickers_c):
    is_sh = (t == "SHEL")
    c_pt = RED if is_sh else (NAVY if t in ("XOM", "CVX") else BLUE)
    sz = 190 if is_sh else 95
    ax.scatter(fcf_y_c[i], ev_eb_c[i], s=sz, color=c_pt, edgecolors="black" if is_sh else "white", lw=1.5, zorder=5 if is_sh else 3)
    off_x = 0.35 if t != "BP" else -1.2
    off_y = 0.18 if t not in ("TTE", "E") else -0.32
    ax.text(fcf_y_c[i] + off_x, ev_eb_c[i] + off_y, f"{t} ({ev_eb_c[i]:.1f}x)" if is_sh else t,
            fontsize=9 if is_sh else 8.5, fontweight="bold" if is_sh else "normal", color=RED if is_sh else "#222222")
med_eb = exact["comps_rows"][12][10]
med_fcf = exact["comps_rows"][12][13] * 100
ax.axhline(med_eb, color=GREY, ls="--", lw=1.0, label=f"10-Peer Median EV/EBITDA ({med_eb:.2f}x)")
ax.axvline(med_fcf, color=TEAL, ls=":", lw=1.0, label=f"10-Peer Median FCF Yield ({med_fcf:.1f}%)")
ax.set_xlabel("LTM Free Cash Flow Yield (% of Market Cap)", fontsize=10, fontweight="bold")
ax.set_ylabel("LTM EV / EBITDA Multiple (x)", fontsize=10, fontweight="bold")
ax.set_title("Figure 21 — Transatlantic Valuation Discount: LTM EV/EBITDA vs. FCF Yield (10 Peers + SHEL)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
clean_ax(ax)
finish_chart(fig, "chart_30_comps_scatter_fcf_multiple.png", "yfinance market close 2026-11-27 (FX-adjusted USD) & Shell Q3 2026 6-K.")
reg("chart_30_comps_scatter_fcf_multiple.png", "Figure 21 — Peer Valuation Scatter: EV/EBITDA vs. FCF Yield", "Comparable Companies", "Model Comps Tab")

# chart_31: Horizontal Bar — Peer EV/EBITDA & EV/DACF Multiples Ranked
order_idx = np.argsort(ev_eb_c)[::-1]
t_ord = [tickers_c[i] for i in order_idx]
eb_ord = [ev_eb_c[i] for i in order_idx]
dacf_ord = [ev_dacf_c[i] for i in order_idx]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 5.0), sharey=True)
y_p = np.arange(len(t_ord))
bar_cols = [RED if t == "SHEL" else (NAVY if t in ("XOM", "CVX") else LTBLUE) for t in t_ord]
ax1.barh(y_p, eb_ord, height=0.62, color=bar_cols)
ax1.axvline(med_eb, color="#333333", ls="--", lw=1.3, label=f"Median: {med_eb:.2f}x")
for i, v in enumerate(eb_ord):
    ax1.text(v + 0.12, i, f"{v:.2f}x", va="center", fontsize=8.3, fontweight="bold" if t_ord[i]=="SHEL" else "normal")
ax1.set_yticks(y_p); ax1.set_yticklabels(t_ord, fontsize=9, fontweight="bold")
ax1.invert_yaxis()
ax1.set_xlim(0, 9.4)
ax1.set_xlabel("LTM EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
ax1.set_title("EV / LTM EBITDA", fontsize=10.5, fontweight="bold")
ax1.legend(loc="lower right", fontsize=8.3)
clean_ax(ax1)

med_dacf = exact["comps_rows"][12][11]
ax2.barh(y_p, dacf_ord, height=0.62, color=bar_cols)
ax2.axvline(med_dacf, color="#333333", ls="--", lw=1.3, label=f"Median: {med_dacf:.2f}x")
for i, v in enumerate(dacf_ord):
    ax2.text(v + 0.12, i, f"{v:.2f}x", va="center", fontsize=8.3, fontweight="bold" if t_ord[i]=="SHEL" else "normal")
ax2.set_xlim(0, 11.4)
ax2.set_xlabel("LTM EV / DACF (x)", fontsize=9.5, fontweight="bold")
ax2.set_title("EV / LTM DACF", fontsize=10.5, fontweight="bold")
ax2.legend(loc="lower right", fontsize=8.3)
clean_ax(ax2)
fig.suptitle("Figure 22 — Integrated Oil & Gas Peer Multiples Benchmarking (Shell Highlighted in Red)", fontsize=12, fontweight="bold", y=1.01)
finish_chart(fig, "chart_31_peer_multiples_bar.png", "yfinance close 2026-11-27 (EUR/CAD/NOK FX-converted) & Shell Q3 2026 6-K.")
reg("chart_31_peer_multiples_bar.png", "Figure 22 — Peer EV/EBITDA & EV/DACF Multiples Comparison", "Comparable Companies", "Model Comps Tab")

# =============================================================================
# 22. chart_32 (CORE PRIORITY ⭐): Valuation Football Field ($/ADR)
# =============================================================================
vs = exact["val_summary"]
ff_methods = [
    "52-Week Trading Range\n(0% Weight — Reference)",
    "Trading Comps: EV/EBITDA\n(Included in Composite)",
    "Trading Comps Composite\n(25% Weight)",
    "DCF — Exit Multiple (EOY)\n(25% Weight)",
    "DCF — Perpetuity Growth\n(50% Weight)",
    "Blended 12M Valuation\n(50% / 25% / 25%)",
]
ff_lows = [vs["25"][1], vs["26"][1], vs["23"][1], vs["22"][1], vs["21"][1], vs["24"][1]]
ff_bases = [vs["25"][2], vs["26"][2], vs["23"][2], vs["22"][2], vs["21"][2], vs["24"][2]]
ff_highs = [vs["25"][3], vs["26"][3], vs["23"][3], vs["22"][3], vs["21"][3], vs["24"][3]]
cur_px = vs["6"][2]
tgt_px = vs["8"][2]

fig, ax = plt.subplots(figsize=(9.4, 5.2))
fy = np.arange(len(ff_methods))
ff_cols = [LTGREY, LTBLUE, TEAL, BLUE, NAVY, "#0F2C4C"]
for i in range(len(ff_methods)):
    ax.barh(i, ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.54, color=ff_cols[i], alpha=0.88, edgecolor="#333333" if i==5 else "none", lw=1.2)
    ax.plot(ff_bases[i], i, marker="D", color="white" if i>=3 else "#111111", markersize=6.5, zorder=5)
    ax.text(ff_lows[i] - 1.5, i, f"${ff_lows[i]:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
    ax.text(ff_highs[i] + 1.5, i, f"${ff_highs[i]:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

ax.axvline(cur_px, color=RED, ls="--", lw=1.9, label=f"Current Price (2026-11-27): ${cur_px:.2f}")
ax.axvline(tgt_px, color="#000000", ls="-", lw=2.0, label=f"12M Price Target (Buy): ${tgt_px:.2f} (+20.5%)")
ax.set_xlim(44, 162)
ax.set_yticks(fy); ax.set_yticklabels(ff_methods, fontsize=9, fontweight="bold")
ax.set_xlabel("Implied Valuation per NYSE: SHEL ADR ($)", fontsize=10, fontweight="bold")
ax.set_title("Figure 23 — Shell plc (NYSE: SHEL) Valuation Football Field ($/ADR)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, ls="--")
finish_chart(fig, "chart_32_valuation_football_field.png", "Analyst Valuation Summary Tab (50% DCF Perp / 25% DCF Exit / 25% Comps); Market Close 2026-11-27.")
reg("chart_32_valuation_football_field.png", "Figure 23 — Valuation Football Field ($/ADR) [CORE]", "Valuation Summary", "Model Valuation Summary Tab")

# =============================================================================
# 23. chart_33: Bear / Base / Bull Implied Valuation & Probability-Weighted Expected Value
# =============================================================================
b_lbls = ["Bear Case\n(25% Prob | $60 Brent)", "Current Price\n(2026-11-27)", "Base Case\n(50% Prob | $75 Brent)", "Prob-Weighted\nExpected Value", "Bull Case\n(25% Prob | $86 Brent)"]
b_vals = [vs["31"][4], cur_px, vs["32"][4], vs["34"][4], vs["33"][4]]
b_cols = [RED, GREY, NAVY, TEAL, GREEN]

fig, ax = plt.subplots(figsize=(9.2, 4.7))
bx = np.arange(len(b_lbls))
ax.bar(bx, b_vals, width=0.54, color=b_cols, alpha=0.92)
ax.axhline(cur_px, color=RED, ls="--", lw=1.2)
for i, v in enumerate(b_vals):
    ret = (v / cur_px - 1) * 100
    ret_s = f"\n({ret:+.1f}%)" if i != 1 else "\n(Spot)"
    ax.text(i, v + 3, f"${v:.2f}{ret_s}", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=b_cols[i] if i!=1 else "#333333")
ax.set_xticks(bx); ax.set_xticklabels(b_lbls, fontsize=8.8, fontweight="bold")
ax.set_ylim(0, 200)
ax.set_ylabel("Implied Price per NYSE: SHEL ADR ($)", fontsize=10, fontweight="bold")
ax.set_title("Figure 24 — Risk/Reward Skew: Bear / Base / Bull Scenarios & Probability-Weighted Value", fontsize=11.8, fontweight="bold", pad=12)
clean_ax(ax)
finish_chart(fig, "chart_33_bear_base_bull_prices.png", "Analyst Valuation Summary Tab (25% Bear / 50% Base / 25% Bull) [ASSUMPTION].")
reg("chart_33_bear_base_bull_prices.png", "Figure 24 — Bear / Base / Bull & Probability-Weighted Implied Prices", "Valuation Summary", "Model Valuation Summary Tab")

# =============================================================================
# Write chart_index.txt & Verify All PNGs via Pillow
# =============================================================================
idx_lines = [
    "SHELL PLC (NYSE: SHEL) — CHART INDEX (300 DPI PNGs)",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($95.47/ADR)",
    f"Total Charts Generated: {len(manifest_entries)} (including all 4 core priority charts: chart_03, chart_04, chart_28, chart_32)",
    "=" * 96,
    "",
    "GENERATED CHARTS:",
]
for i, (fn, title, sec, src) in enumerate(manifest_entries, start=1):
    p = CHARTS_DIR / fn
    im = Image.open(p)
    kb = p.stat().st_size / 1024.0
    idx_lines.append(f"{i:02d}. {fn} | {title} | Section: {sec} | Source: {src} | {im.size[0]}x{im.size[1]}px ({kb:.1f} KB)")

idx_lines += [
    "",
    "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
    "- chart_09 (Customer Cohort Retention / SaaS NDR) & chart_19/20 (SaaS CAC/LTV): Not applicable to integrated oil, gas & LNG supermajors.",
    "- chart_27 (Detailed Top-10 Institutional Ownership Pie): Omitted to avoid fabricating live non-13F FTSE registry breakdown.",
    "- chart_35 (Sell-Side Target Price Distribution): Omitted because verified institutional consensus distribution feed is not connected.",
]

(CHARTS_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
print(f"Successfully generated and verified {len(manifest_entries)} charts at 300 DPI in {CHARTS_DIR}")
for line in idx_lines[5:5+len(manifest_entries)]:
    print(" ", line)
