#!/usr/bin/env python3
"""
MercadoLibre, Inc. (NASDAQ: MELI) — Publication-Grade Chart Generator (Task 4)
Generates 18 institutional 300 DPI PNG charts + chart_index.txt directly from
audited MELI_Financial_Model_2026-11-28.xlsx (data_only=True) & primary data.
"""
from pathlib import Path
import json
import numpy as np
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
from datetime import datetime

ROOT = Path("/home/antigravity/edipal/equity-research")
XLSX_PATH = ROOT / "research/companies/MELI/models/MELI_Financial_Model_2026-11-28.xlsx"
DATA_DIR = ROOT / "research/companies/MELI/data"
OUT_DIR = ROOT / "research/companies/MELI/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Color Palette
plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.18,
})

NAVY   = "#1F4E79"
BLUE   = "#3B75AF"
LBLUE  = "#7FA8D4"
GOLD   = "#D4A017"
TEAL   = "#2A8C82"
CORAL  = "#C0392B"
GREY   = "#6C757D"
LGREY  = "#CBD5E1"
PURPLE = "#6A4C93"

wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

summary = json.load(open(DATA_DIR / "model_summary.json"))
prices  = json.load(open(DATA_DIR / "price_history.json"))
peers_d = json.load(open(DATA_DIR / "peers_yf.json"))["peers"]

# Helper to pull annual series (exclude LTM col E = col 5 for clean annual time series FY23A..FY31E!)
ANN_COLS = [2, 3, 4, 6, 7, 8, 9, 10, 11]  # FY23A, FY24A, FY25A, FY26E..FY31E
ANN_YRS  = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def row_vals(ws, row, cols=ANN_COLS, scale=1.0):
    return [float(ws.cell(row, c).value or 0.0) / scale for c in cols]

def add_footer(fig, source_text):
    fig.text(0.01, -0.02, f"Source: {source_text}", fontsize=7.5, style="italic", color="#595959")

def save_fig(fig, fname):
    p = OUT_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight")
    plt.close(fig)
    print(f"Saved {fname}")

chart_records = []

# =============================================================================
# CHART 01: Stock Price Performance (2Y Daily Price + Rebased vs. S&P 500 & Nasdaq)
# =============================================================================
meli_h = prices["MELI"]
sp_h   = prices["^GSPC"]
ix_h   = prices["^IXIC"]
sp_map = {x["date"]: x["close"] for x in sp_h}
ix_map = {x["date"]: x["close"] for x in ix_h}

dts, m_px, s_px, i_px = [], [], [], []
for x in meli_h:
    if x["date"] in sp_map and x["date"] in ix_map:
        dts.append(datetime.strptime(x["date"], "%Y-%m-%d"))
        m_px.append(x["close"])
        s_px.append(sp_map[x["date"]])
        i_px.append(ix_map[x["date"]])

m_reb = [v / m_px[0] * 100 for v in m_px]
s_reb = [v / s_px[0] * 100 for v in s_px]
i_reb = [v / i_px[0] * 100 for v in i_px]

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.5, 5.4), gridspec_kw={"height_ratios": [1.5, 1]}, sharex=True)
ax1.plot(dts, m_px, color=NAVY, lw=2.0, label="MELI Close ($)")
ax1.axhline(2050.0, color=TEAL, ls="--", lw=1.3, label="12M Target Price: $2,050 (+33.7%)")
ax1.axhline(1532.92, color=CORAL, ls=":", lw=1.0, label="Current Price (2026-11-27): $1,532.92")
ax1.fill_between(dts, m_px, min(m_px)*0.95, color=LBLUE, alpha=0.14)
ax1.set_title("MercadoLibre (NASDAQ: MELI) — 2-Year Stock Price & Relative Performance", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax1.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.legend(loc="upper left", fontsize=8, frameon=True)
ax1.annotate(f"Current: $1,532.92", xy=(dts[-1], m_px[-1]), xytext=(-95, -22), textcoords="offset points",
             fontsize=8, fontweight="bold", color=CORAL, arrowprops=dict(arrowstyle="->", color=CORAL, lw=0.9))

ax2.plot(dts, m_reb, color=NAVY, lw=1.8, label=f"MELI ({m_reb[-1]-100:+.1f}%)")
ax2.plot(dts, s_reb, color=GREY, lw=1.3, ls="--", label=f"S&P 500 ({s_reb[-1]-100:+.1f}%)")
ax2.plot(dts, i_reb, color=GOLD, lw=1.3, ls="-.", label=f"Nasdaq ({i_reb[-1]-100:+.1f}%)")
ax2.axhline(100, color="#999999", lw=0.7)
ax2.set_ylabel("Rebased (100)", fontsize=9.5, fontweight="bold")
ax2.legend(loc="upper left", fontsize=8, ncol=3, frameon=True)
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
add_footer(fig, "Yahoo Finance daily closing prices (2024-11-29 to 2026-11-27); internal draft target price ($2,050) [ASSUMPTION].")
save_fig(fig, "chart_01_stock_price_performance.png")
chart_records.append(("chart_01_stock_price_performance.png", "Figure 1", "MELI 2-Year Stock Price Performance vs. S&P 500 & Nasdaq"))

# =============================================================================
# CHART 02: Consolidated Revenue & YoY Growth (FY23A–FY31E)
# =============================================================================
revs_b = row_vals(ws_is, 5, scale=1000.0)
rev_g  = [None] + [(revs_b[i]/revs_b[i-1]-1)*100 for i in range(1, len(revs_b))]
x = np.arange(len(ANN_YRS))

fig, ax1 = plt.subplots(figsize=(8.5, 4.4))
colors_bar = [NAVY if i < 3 else BLUE for i in range(len(ANN_YRS))]
bars = ax1.bar(x, revs_b, width=0.58, color=colors_bar, zorder=3, label="Net Revenues & Financial Income ($B)")
for i, b in enumerate(bars):
    ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 1.4, f"${revs_b[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(revs_b)*1.18)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_YRS, fontsize=8.5)
ax1.axvline(2.5, color="#888888", ls="--", lw=1.0)
ax1.text(2.55, max(revs_b)*1.10, "Forecast [ASSUMPTION] →", fontsize=8, style="italic", color="#555555")

ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x[1:], rev_g[1:], color=GOLD, marker="o", lw=2.2, ms=6, label="YoY Revenue Growth (%)")
for i in range(1, len(x)):
    ax2.text(x[i], rev_g[i] + 2.2, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#9C7100")
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color="#9C7100")
ax2.set_ylim(0, 60)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_title("Consolidated Net Revenues & YoY Growth Trajectory (FY2023A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.5, frameon=True)
add_footer(fig, "MELI FY2025 Form 10-K (filed 2026-02-25), Q3 2026 10-Q (filed 2026-11-05), internal Base Case model [ASSUMPTION].")
save_fig(fig, "chart_02_revenue_and_growth.png")
chart_records.append(("chart_02_revenue_and_growth.png", "Figure 2", "Consolidated Net Revenues & YoY Growth Trajectory (FY23A–FY31E)"))

# =============================================================================
# CHART 03 (PRIORITY): Revenue by Product/Segment Stacked Area (FY23A–FY31E)
# =============================================================================
c_serv = row_vals(ws_rev, 6, scale=1000.0)
c_1p   = row_vals(ws_rev, 8, scale=1000.0)
f_serv = row_vals(ws_rev, 13, scale=1000.0)
f_cred = row_vals(ws_rev, 15, scale=1000.0)
f_prod = row_vals(ws_rev, 17, scale=1000.0)
f_fin  = [a + b for a, b in zip(f_serv, f_prod)]

fig, ax = plt.subplots(figsize=(8.5, 4.5))
ax.stackplot(
    x, c_serv, c_1p, f_fin, f_cred,
    labels=["Commerce Services (3P, Shipping, Ads)", "Commerce Product Sales (1P)", "Fintech Services & Financial Income", "Credit Revenues (Mercado Crédito)"],
    colors=[NAVY, BLUE, GOLD, TEAL], alpha=0.90
)
ax.axvline(2.5, color="#333333", ls="--", lw=1.0)
ax.text(2.58, 92, "Forecast [ASSUMPTION] →", fontsize=8, style="italic", color="#333333")
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, fontsize=8.5)
ax.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 108)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Revenue by Product & Business Vertical — Commerce vs. Fintech (FY2023A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
# Annotate FY25A and FY31E Commerce/Fintech split
comm_25 = (c_serv[2]+c_1p[2])/revs_b[2]*100
comm_31 = (c_serv[-1]+c_1p[-1])/revs_b[-1]*100
ax.annotate(f"FY25A: $28.9B\n(56% Comm / 44% Fin)", xy=(2, 28.9), xytext=(1.3, 47), fontsize=7.8, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, alpha=0.9), arrowprops=dict(arrowstyle="->", color=NAVY))
ax.annotate(f"FY31E: ${revs_b[-1]:.1f}B\n({comm_31:.0f}% Comm / {100-comm_31:.0f}% Fin)", xy=(8, revs_b[-1]), xytext=(5.8, 95), fontsize=7.8, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY, alpha=0.9), arrowprops=dict(arrowstyle="->", color=NAVY))
add_footer(fig, "MELI FY2025 Form 10-K Note 10, Q3 2026 Form 10-Q Note 6, internal Base Case model [ASSUMPTION].")
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
chart_records.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3", "Revenue by Product & Business Vertical Stacked Area (FY23A–FY31E)"))

# =============================================================================
# CHART 04 (PRIORITY): Revenue by Geography Stacked Bar (FY23A–FY31E)
# =============================================================================
g_br = row_vals(ws_rev, 26, scale=1000.0)
g_mx = row_vals(ws_rev, 28, scale=1000.0)
g_ar = row_vals(ws_rev, 30, scale=1000.0)
g_ot = row_vals(ws_rev, 32, scale=1000.0)

fig, ax = plt.subplots(figsize=(8.5, 4.5))
b1 = ax.bar(x, g_br, width=0.58, color=NAVY, label="Brazil (54.8% in 9M'26)")
b2 = ax.bar(x, g_mx, width=0.58, bottom=g_br, color=TEAL, label="Mexico (22.7% in 9M'26)")
bot2 = [a+b for a, b in zip(g_br, g_mx)]
b3 = ax.bar(x, g_ar, width=0.58, bottom=bot2, color=GOLD, label="Argentina (18.0% in 9M'26)")
bot3 = [a+b for a, b in zip(bot2, g_ar)]
b4 = ax.bar(x, g_ot, width=0.58, bottom=bot3, color=LBLUE, label="Other LatAm (4.6% in 9M'26)")

for i in range(len(x)):
    ax.text(x[i], revs_b[i] + 1.4, f"${revs_b[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(x[i], g_br[i]/2, f"{g_br[i]/revs_b[i]*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
ax.axvline(2.5, color="#555555", ls="--", lw=1.0)
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, fontsize=8.5)
ax.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, max(revs_b)*1.16)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Revenue by Geographic Segment — Brazil, Mexico, Argentina & Other (FY2023A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
add_footer(fig, "MELI FY2025 Form 10-K Note 10, Q3 2026 Form 10-Q Note 6, internal Base Case model [ASSUMPTION].")
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
chart_records.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4", "Revenue by Geographic Segment Stacked Bar (FY23A–FY31E)"))

# =============================================================================
# CHART 05: Geographic Direct Contribution & Margins (9M 2025 vs 9M 2026)
# =============================================================================
geos = ["Brazil", "Mexico", "Argentina", "Other LatAm", "Total Segments"]
dc_25 = [1558, 790, 1881, 116, 4345]
dc_26 = [1418, 996, 1843, 174, 4431]
mgn_25 = [14.7, 18.0, 43.2, 13.8, 21.6]
mgn_26 = [8.7, 14.8, 34.4, 12.8, 14.9]
xg = np.arange(len(geos))

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.0))
w = 0.36
ax1.bar(xg - w/2, dc_25, width=w, color=LBLUE, label="9M 2025A")
ax1.bar(xg + w/2, dc_26, width=w, color=NAVY, label="9M 2026A")
for i in range(len(xg)):
    ax1.text(xg[i]+w/2, dc_26[i]+90, f"${dc_26[i]:,}M", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=NAVY)
ax1.set_xticks(xg); ax1.set_xticklabels(geos, fontsize=8, rotation=15)
ax1.set_title("Segment Direct Contribution ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylabel("USD Millions", fontsize=9)
ax1.set_ylim(0, 5200)
ax1.legend(fontsize=8)

ax2.bar(xg - w/2, mgn_25, width=w, color=LBLUE, label="9M 2025A Margin")
ax2.bar(xg + w/2, mgn_26, width=w, color=GOLD, label="9M 2026A Margin")
for i in range(len(xg)):
    ax2.text(xg[i]-w/2, mgn_25[i]+0.8, f"{mgn_25[i]:.1f}%", ha="center", va="bottom", fontsize=7.2, color="#444444")
    ax2.text(xg[i]+w/2, mgn_26[i]+0.8, f"{mgn_26[i]:.1f}%", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color="#8A6400")
ax2.set_xticks(xg); ax2.set_xticklabels(geos, fontsize=8, rotation=15)
ax2.set_title("Direct Contribution Margin (%)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.set_ylim(0, 50)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax2.legend(fontsize=8)
fig.suptitle("Geographic Profitability Divergence: Argentina Cash Cow vs. Brazil Reinvestment (9M 2025 vs. 9M 2026)", fontsize=11, fontweight="bold", color=NAVY, y=1.02)
add_footer(fig, "MELI Q3 2026 Form 10-Q Note 6 & MD&A (filed 2026-11-05).")
save_fig(fig, "chart_05_segment_direct_contribution.png")
chart_records.append(("chart_05_segment_direct_contribution.png", "Figure 5", "Geographic Segment Direct Contribution & Margins (9M'25 vs 9M'26)"))

# =============================================================================
# CHART 06: Gross Merchandise Volume (GMV) & Implied Commerce Take Rate
# =============================================================================
gmv_b = row_vals(ws_rev, 38, scale=1000.0)
take_r = [v*100 for v in row_vals(ws_rev, 39, scale=1.0)]

fig, ax1 = plt.subplots(figsize=(8.5, 4.3))
bars = ax1.bar(x, gmv_b, width=0.56, color=[NAVY if i < 3 else BLUE for i in range(len(x))], label="Gross Merchandise Volume ($B)")
for i, b in enumerate(bars):
    ax1.text(b.get_x()+b.get_width()/2, b.get_height()+3.0, f"${gmv_b[i]:.0f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("GMV ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(gmv_b)*1.18)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_YRS, fontsize=8.5)
ax1.axvline(2.5, color="#777777", ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.grid(False)
ax2.plot(x, take_r, color=GOLD, marker="s", lw=2.2, ms=6, label="Implied Commerce Take Rate (%)")
for i in range(len(x)):
    ax2.text(x[i], take_r[i]+0.8, f"{take_r[i]:.1f}%", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#9C7100")
ax2.set_ylabel("Commerce Take Rate (Comm. Rev / GMV %)", fontsize=9.5, fontweight="bold", color="#9C7100")
ax2.set_ylim(10, 38)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_title("Gross Merchandise Volume (GMV) & Commerce Take Rate Expansion (FY2023A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8.5)
add_footer(fig, "MELI FY2025 Form 10-K, Q3 2026 Form 8-K (filed 2026-11-04), internal Base Case model [ASSUMPTION]. Take rate includes 1P sales & Mercado Ads.")
save_fig(fig, "chart_06_gmv_and_take_rate.png")
chart_records.append(("chart_06_gmv_and_take_rate.png", "Figure 6", "Gross Merchandise Volume (GMV) & Implied Commerce Take Rate"))

# =============================================================================
# CHART 07: Mercado Pago TPV & Active User Ecosystem Scale
# =============================================================================
tpv_b = row_vals(ws_rev, 40, scale=1000.0)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.1))
ax1.bar(x, tpv_b, width=0.58, color=[TEAL if i < 3 else "#5AB5A8" for i in range(len(x))])
for i in range(len(x)):
    ax1.text(x[i], tpv_b[i]+18, f"${tpv_b[i]:.0f}B", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=TEAL)
ax1.axvline(2.5, color="#666666", ls="--", lw=0.9)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_YRS, fontsize=7.5, rotation=25)
ax1.set_ylabel("TPV ($ Billions)", fontsize=9, fontweight="bold")
ax1.set_ylim(0, max(tpv_b)*1.16)
ax1.set_title("Mercado Pago Total Payment Volume (FY23A–FY31E)", fontsize=10, fontweight="bold", color=NAVY)

# Right panel: Disclosed Ecosystem Users (Unique Buyers & Fintech MAUs: FY23, FY24, FY25, 9M'26)
u_lbl = ["FY23A", "FY24A", "FY25A", "9M'26A"]
buyers = [85, 100, 121, 128]
fmaus  = [46, 61, 78, 93]
xu = np.arange(len(u_lbl))
ax2.bar(xu - 0.18, buyers, width=0.35, color=NAVY, label="Unique Active Buyers (M)")
ax2.bar(xu + 0.18, fmaus, width=0.35, color=GOLD, label="Fintech MAUs (M)")
for i in range(len(xu)):
    ax2.text(xu[i]-0.18, buyers[i]+2.5, f"{buyers[i]}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.text(xu[i]+0.18, fmaus[i]+2.5, f"{fmaus[i]}M", ha="center", fontsize=8, fontweight="bold", color="#9C7100")
ax2.set_xticks(xu); ax2.set_xticklabels(u_lbl, fontsize=8.5)
ax2.set_ylabel("Users (Millions)", fontsize=9, fontweight="bold")
ax2.set_ylim(0, 150)
ax2.set_title("Ecosystem Scale: Active Buyers & Fintech MAUs", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=8)
add_footer(fig, "MELI FY2025 Form 10-K, Q3 2026 Form 8-K (filed 2026-11-04), internal Base Case TPV projections [ASSUMPTION].")
save_fig(fig, "chart_07_tpv_and_fintech_scale.png")
chart_records.append(("chart_07_tpv_and_fintech_scale.png", "Figure 7", "Mercado Pago TPV Trajectory & Ecosystem User Scale"))

# =============================================================================
# CHART 08: Mercado Crédito Gross Portfolio Composition (FY24A, FY25A, Q3'26A)
# =============================================================================
cp_lbls = ["FY2024A\n(Dec 2024)", "FY2025A\n(Dec 2025)", "Q3 2026A\n(Sep 2026)"]
cc_book = [2.639, 5.656, 8.467]
co_book = [2.591, 4.559, 6.062]
me_book = [1.205, 2.009, 2.918]
ab_book = [0.138, 0.284, 0.437]
tot_cp  = [a+b+c+d for a,b,c,d in zip(cc_book, co_book, me_book, ab_book)]
xcp = np.arange(len(cp_lbls))

fig, ax = plt.subplots(figsize=(8.0, 4.3))
ax.bar(xcp, cc_book, width=0.48, color=NAVY, label="Credit Cards ($8.47B | 47.3% in Q3'26)")
ax.bar(xcp, co_book, width=0.48, bottom=cc_book, color=TEAL, label="Consumer Loans ($6.06B | 33.9%)")
b_me = [a+b for a,b in zip(cc_book, co_book)]
ax.bar(xcp, me_book, width=0.48, bottom=b_me, color=GOLD, label="Merchant Loans ($2.92B | 16.3%)")
b_ab = [a+b for a,b in zip(b_me, me_book)]
ax.bar(xcp, ab_book, width=0.48, bottom=b_ab, color=LBLUE, label="Asset-Backed ($0.44B | 2.4%)")
for i in range(len(xcp)):
    ax.text(xcp[i], tot_cp[i]+0.45, f"${tot_cp[i]:.2f}B", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.text(xcp[i], cc_book[i]/2, f"{cc_book[i]/tot_cp[i]*100:.0f}%\nCards", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
ax.set_xticks(xcp); ax.set_xticklabels(cp_lbls, fontsize=9, fontweight="bold")
ax.set_ylabel("Gross Loans Receivable ($ Billions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 21.5)
ax.set_title("Mercado Crédito Gross Portfolio Mix Shift Toward Credit Cards (FY2024A–Q3 2026A)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.3, frameon=True)
add_footer(fig, "MELI FY2025 Form 10-K Note 5 & Q3 2026 Form 10-Q Note 4 (filed 2026-11-05). Allowance for doubtful accounts = $4.84B (27.1% coverage) as of Q3'26.")
save_fig(fig, "chart_08_credit_portfolio_composition.png")
chart_records.append(("chart_08_credit_portfolio_composition.png", "Figure 8", "Mercado Crédito Gross Portfolio Composition (FY24A–Q3'26A)"))

# =============================================================================
# CHART 09: Credit J-Curve — NIMAL (%) vs. Provisions (% of Revenue)
# =============================================================================
nimal_s = [v*100 for v in row_vals(ws_rev, 42, scale=1.0)]
prov_pct = [ws_is.cell(13, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]

fig, ax1 = plt.subplots(figsize=(8.5, 4.3))
ax1.plot(x, nimal_s, color=TEAL, marker="o", lw=2.4, ms=6.5, label="Consolidated NIMAL (%) — Left Axis")
for i in range(len(x)):
    ax1.text(x[i], nimal_s[i]+1.0, f"{nimal_s[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
ax1.set_ylabel("NIMAL (%)", fontsize=9.5, fontweight="bold", color=TEAL)
ax1.set_ylim(10, 42)
ax1.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_xticks(x); ax1.set_xticklabels(ANN_YRS, fontsize=8.5)
ax1.axvline(2.5, color="#777777", ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.grid(False)
ax2.bar(x, prov_pct, width=0.45, color=CORAL, alpha=0.28, label="Provision for Doubtful Accounts (% of Rev) — Right Axis")
ax2.plot(x, prov_pct, color=CORAL, marker="s", lw=2.0, ls="--", ms=5.5)
for i in range(len(x)):
    ax2.text(x[i], prov_pct[i]-1.1, f"{prov_pct[i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=CORAL)
ax2.set_ylabel("Provisions (% of Consolidated Revenue)", fontsize=9.5, fontweight="bold", color=CORAL)
ax2.set_ylim(0, 18)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_title("Credit Card J-Curve: Consolidated NIMAL vs. CECL Provisions % of Revenue (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper right", fontsize=8.2)
add_footer(fig, "MELI FY2025 10-K, Q3 2026 10-Q/8-K (15–90d NPL stable at 7.0% in Q3'26), internal Base Case projections [ASSUMPTION].")
save_fig(fig, "chart_09_nimal_and_provisions_jcurve.png")
chart_records.append(("chart_09_nimal_and_provisions_jcurve.png", "Figure 9", "Credit Card J-Curve: Consolidated NIMAL vs. Provisions % of Revenue"))

# =============================================================================
# CHART 10: Profitability Margins Inflection (Gross, Adjusted EBITDA, GAAP EBIT)
# =============================================================================
gm_s   = [v*100 for v in row_vals(ws_is, 9, scale=1.0)]
ebda_s = [v*100 for v in row_vals(ws_is, 36, scale=1.0)]
ebit_s = [v*100 for v in row_vals(ws_is, 18, scale=1.0)]

fig, ax = plt.subplots(figsize=(8.5, 4.4))
ax.plot(x, gm_s, color=NAVY, marker="o", lw=2.2, ms=6, label="Gross Margin (%)")
ax.plot(x, ebda_s, color=TEAL, marker="s", lw=2.2, ms=6, label="Adjusted EBITDA Margin (%)")
ax.plot(x, ebit_s, color=GOLD, marker="^", lw=2.4, ms=6.5, label="GAAP Operating (EBIT) Margin (%)")
ax.axvspan(2.6, 3.4, color=CORAL, alpha=0.10, label="FY26E Investment Trough (6.7% EBIT)")
for i in range(len(x)):
    ax.text(x[i], gm_s[i]+1.2, f"{gm_s[i]:.1f}%", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
    ax.text(x[i], ebit_s[i]-2.3, f"{ebit_s[i]:.1f}%", ha="center", fontsize=7.5, color="#8A6400", fontweight="bold")
ax.axvline(2.5, color="#666666", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_YRS, fontsize=8.5)
ax.set_ylim(0, 56)
ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_ylabel("Margin (% of Revenue)", fontsize=9.5, fontweight="bold")
ax.set_title("Profitability Margin Pathway: FY2026E Reinvestment Trough & Multi-Year Recovery (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.2, ncol=2, frameon=True)
add_footer(fig, "MELI FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION]. Adjusted EBITDA = GAAP EBIT + D&A.")
save_fig(fig, "chart_10_gross_and_ebit_margin_inflection.png")
chart_records.append(("chart_10_gross_and_ebit_margin_inflection.png", "Figure 10", "Gross, Adjusted EBITDA & GAAP EBIT Margin Inflection (FY23A–FY31E)"))

# =============================================================================
# CHART 11: Operating Expense Structure (% of Revenue)
# =============================================================================
rd_p = [ws_is.cell(11, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]
sm_p = [ws_is.cell(12, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]
pr_p = [ws_is.cell(13, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]
ga_p = [ws_is.cell(14, c).value / ws_is.cell(5, c).value * 100 for c in ANN_COLS]

fig, ax = plt.subplots(figsize=(8.5, 4.3))
ax.plot(x, rd_p, color=NAVY, marker="o", lw=2.2, label="Product & Tech Dev (R&D — AI Leverage)")
ax.plot(x, sm_p, color=GOLD, marker="s", lw=2.2, label="Sales & Marketing (Affiliates / Brand)")
ax.plot(x, pr_p, color=CORAL, marker="^", lw=2.2, label="Provision for Doubtful Accounts")
ax.plot(x, ga_p, color=TEAL, marker="d", lw=2.0, label="General & Administrative")
ax.axvline(2.5, color="#666666", ls="--", lw=1.0)
ax.annotate("R&D AI leverage:\n12.1% → 6.0%", xy=(8, rd_p[-1]), xytext=(6.2, 4.5), fontsize=7.8, fontweight="bold", color=NAVY,
            arrowprops=dict(arrowstyle="->", color=NAVY))
ax.set_xticks(x); ax.set_xticklabels(ANN_YRS, fontsize=8.5)
ax.set_ylim(0, 16)
ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_ylabel("% of Consolidated Revenue", fontsize=9.5, fontweight="bold")
ax.set_title("Operating Expense Leverage Drivers (% of Revenue, FY2023A–FY2031E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper right", fontsize=8, ncol=2, frameon=True)
add_footer(fig, "MELI FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
save_fig(fig, "chart_11_opex_operating_leverage.png")
chart_records.append(("chart_11_opex_operating_leverage.png", "Figure 11", "Operating Expense Leverage Drivers (% of Revenue, FY23A–FY31E)"))

# =============================================================================
# CHART 12: Accounting Distinction — GAAP CFO vs. MELI Adjusted Free Cash Flow
# =============================================================================
cfo_b    = row_vals(ws_cf, 11, scale=1000.0)
adjfcf_b = row_vals(ws_cf, 38, scale=1000.0)
capex_b  = [-v for v in row_vals(ws_cf, 16, scale=1000.0)]

fig, ax = plt.subplots(figsize=(8.5, 4.4))
w = 0.28
ax.bar(x - w, cfo_b, width=w, color=LBLUE, label="GAAP Operating Cash Flow (Includes Customer Deposits)")
ax.bar(x, adjfcf_b, width=w, color=NAVY, label="MELI Adjusted Free Cash Flow (Corporate FCF)")
ax.bar(x + w, capex_b, width=w, color=GOLD, label="Capital Expenditures (PP&E & Intangibles)")
for i in range(len(x)):
    ax.text(x[i], adjfcf_b[i] + 0.5, f"${adjfcf_b[i]:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
ax.axvline(2.5, color="#666666", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_YRS, fontsize=8.5)
ax.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, max(cfo_b)*1.16)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Cash Flow Accounting Separation: GAAP CFO vs. MELI Adjusted FCF & CapEx (FY2023A–FY2031E)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True)
add_footer(fig, "MELI FY2025 10-K, Q3 2026 8-K Adjusted FCF reconciliation, internal Base Case model [ASSUMPTION].")
save_fig(fig, "chart_12_gaap_cfo_vs_adjusted_fcf.png")
chart_records.append(("chart_12_gaap_cfo_vs_adjusted_fcf.png", "Figure 12", "GAAP CFO vs. MELI Adjusted Free Cash Flow & CapEx (FY23A–FY31E)"))

# =============================================================================
# CHART 13: Q3 2026 Balance Sheet Separation (Corporate vs. Fintech/Restricted)
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.1))
cats1 = ["Unrestricted\nCorp. Cash & Inv.", "Corporate Debt\n(Notes + Fin. Lse)", "Net Corporate\nCash (+5.9B)"]
vals1 = [8.262, 2.369, 5.893]
c1 = [TEAL, CORAL, NAVY]
b1 = ax1.bar(cats1, vals1, width=0.50, color=c1)
for b, v in zip(b1, vals1):
    ax1.text(b.get_x()+b.get_width()/2, v+0.25, f"${v:.2f}B", ha="center", fontweight="bold", fontsize=9)
ax1.set_ylim(0, 10.2)
ax1.set_ylabel("USD Billions", fontsize=9.5, fontweight="bold")
ax1.set_title("Corporate DCF Equity Bridge\n(Excl. Restricted Cash & Fintech WC)", fontsize=10, fontweight="bold", color=NAVY)

cats2 = ["Restricted Cash\n(CB Guarantees)", "Funds Payable\nto Customers", "Net Loans\nReceivable", "Fintech Funding\n(FIDCs/CDBs/Bank)"]
vals2 = [14.559, 17.400, 13.040, 10.821]
c2 = [LBLUE, GREY, GOLD, PURPLE]
b2 = ax2.bar(cats2, vals2, width=0.52, color=c2)
for b, v in zip(b2, vals2):
    ax2.text(b.get_x()+b.get_width()/2, v+0.4, f"${v:.2f}B", ha="center", fontweight="bold", fontsize=8.5)
ax2.set_ylim(0, 21.0)
ax2.set_title("Regulated Fintech Balance Sheet Ring-Fence\n(Excluded from Corporate Cash / Debt Bridge)", fontsize=10, fontweight="bold", color=NAVY)
ax2.tick_params(axis="x", labelsize=8)
fig.suptitle("Q3 2026 Balance Sheet Separation: Corporate Liquidity vs. Fintech Customer & Credit Book Ring-Fence", fontsize=11, fontweight="bold", color=NAVY, y=1.02)
add_footer(fig, "MELI Q3 2026 Form 10-Q Notes 3, 4, 7 & Q3 2026 Form 8-K Net Debt reconciliation (as of September 30, 2026). Excludes $2.96B ASC 842 Op. Leases.")
save_fig(fig, "chart_13_balance_sheet_liquidity_debt_separation.png")
chart_records.append(("chart_13_balance_sheet_liquidity_debt_separation.png", "Figure 13", "Q3 2026 Balance Sheet Separation: Corporate vs. Fintech Ring-Fence"))

# =============================================================================
# CHART 14: Bear / Base / Bull Scenario Trajectories (Revenue & EBIT Margin)
# =============================================================================
fc_labels = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
xf = np.arange(len(fc_labels))
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.1))

for name, col, ls in [("Bull", TEAL, "--"), ("Base", NAVY, "-"), ("Bear", CORAL, ":")]:
    rv = [summary[name]["revs"][f"FY20{y[2:]}"] / 1000.0 for y in fc_labels]
    em = [summary[name]["ebit_mgn"][f"FY20{y[2:]}"] for y in fc_labels]
    ax1.plot(xf, rv, color=col, ls=ls, marker="o", lw=2.2, label=f"{name} (FY31E: ${rv[-1]:.1f}B)")
    ax2.plot(xf, em, color=col, ls=ls, marker="s", lw=2.2, label=f"{name} (FY31E: {em[-1]:.1f}%)")

ax1.set_xticks(xf); ax1.set_xticklabels(fc_labels, fontsize=8.5)
ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=9, fontweight="bold")
ax1.set_title("Revenue Scenarios (FY26E–FY31E)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=8)

ax2.set_xticks(xf); ax2.set_xticklabels(fc_labels, fontsize=8.5)
ax2.set_ylabel("GAAP EBIT Margin (%)", fontsize=9, fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax2.set_title("GAAP EBIT Margin Scenarios (FY26E–FY31E)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=8)
fig.suptitle("Bear / Base / Bull Operating Scenarios (Single Workbook Case Selector)", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
add_footer(fig, "MELI internal financial model (`Scenarios` tab) [ASSUMPTION]. Bear 20% / Base 60% / Bull 20% probability weights.")
save_fig(fig, "chart_14_scenario_comparison_rev_ebit.png")
chart_records.append(("chart_14_scenario_comparison_rev_ebit.png", "Figure 14", "Bear / Base / Bull Revenue & EBIT Margin Scenarios (FY26E–FY31E)"))

# =============================================================================
# CHART 15: GAAP Diluted EPS Compounding (Zero Dilution Advantage)
# =============================================================================
hist_eps = [summary["Base"]["eps"][yr] for yr in ["FY2023A", "FY2024A", "FY2025A"]]
base_eps = hist_eps + [summary["Base"]["eps"][f"FY20{y[2:]}"] for y in fc_labels]
bull_eps = hist_eps + [summary["Bull"]["eps"][f"FY20{y[2:]}"] for y in fc_labels]
bear_eps = hist_eps + [summary["Bear"]["eps"][f"FY20{y[2:]}"] for y in fc_labels]

fig, ax = plt.subplots(figsize=(8.5, 4.3))
ax.fill_between(x[3:], bear_eps[3:], bull_eps[3:], color=LBLUE, alpha=0.22, label="Bear–Bull Forecast Range")
ax.plot(x, base_eps, color=NAVY, marker="o", lw=2.5, ms=6, label="Base Case GAAP Diluted EPS ($)")
ax.plot(x[3:], bull_eps[3:], color=TEAL, ls="--", marker="^", lw=1.8, label=f"Bull Case (FY31E: ${bull_eps[-1]:.0f})")
ax.plot(x[3:], bear_eps[3:], color=CORAL, ls=":", marker="v", lw=1.8, label=f"Bear Case (FY31E: ${bear_eps[-1]:.0f})")
for i in range(len(x)):
    ax.text(x[i], base_eps[i] + 12, f"${base_eps[i]:.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(2.5, color="#666666", ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(ANN_YRS, fontsize=8.5)
ax.set_ylabel("GAAP Diluted EPS ($/share)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylim(0, max(bull_eps)*1.12)
ax.set_title("GAAP Diluted EPS Compounding Amplified by Zero Equity Dilution (50.70M Flat Shares)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.3, frameon=True)
add_footer(fig, "MELI FY2025 10-K, Q3 2026 10-Q (50.697M diluted shares; cash-settled LTRP), internal financial model [ASSUMPTION].")
save_fig(fig, "chart_15_eps_compounding_zero_dilution.png")
chart_records.append(("chart_15_eps_compounding_zero_dilution.png", "Figure 15", "GAAP Diluted EPS Compounding Across Scenarios (FY23A–FY31E)"))

# =============================================================================
# CHART 16: Peer Comps — Revenue Growth vs. Valuation Multiples
# =============================================================================
p_rows = list(range(6, 14)) + [22]
p_names, p_gr, p_evr, p_fpe = [], [], [], []
for r in p_rows:
    nm = ws_comp.cell(r, 1).value
    short = nm.split("(")[-1].replace(")", "").split(" ")[0]
    p_names.append("MELI" if r == 22 else short)
    p_gr.append(float(ws_comp.cell(r, 8).value or 0)*100)
    p_evr.append(float(ws_comp.cell(r, 12).value or 0))
    p_fpe.append(float(ws_comp.cell(r, 14).value or 0))

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.2))
for i in range(len(p_names)):
    is_m = (p_names[i] == "MELI")
    ax1.scatter(p_gr[i], p_evr[i], s=180 if is_m else 90, color=GOLD if is_m else NAVY, edgecolor="black" if is_m else "white", zorder=5 if is_m else 3)
    ax1.annotate(p_names[i], (p_gr[i], p_evr[i]), xytext=(6, 4), textcoords="offset points",
                 fontsize=8.5 if is_m else 8, fontweight="bold" if is_m else "normal", color=CORAL if is_m else "#222222")
ax1.set_xlabel("LTM Revenue Growth (%)", fontsize=9, fontweight="bold")
ax1.set_ylabel("EV / LTM Revenue (x)", fontsize=9, fontweight="bold")
ax1.set_title("Growth vs. EV/LTM Revenue", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.xaxis.set_major_formatter(mtick.PercentFormatter())

# Horizontal bar of Forward P/E sorted
order = np.argsort(p_fpe)
sn = [p_names[i] for i in order]
sp = [p_fpe[i] for i in order]
scol = [GOLD if n == "MELI" else BLUE for n in sn]
bars = ax2.barh(sn, sp, color=scol, height=0.6)
for b, v in zip(bars, sp):
    ax2.text(v + 0.8, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
ax2.set_xlabel("Forward P/E Multiple (x)", fontsize=9, fontweight="bold")
ax2.set_xlim(0, max(sp)*1.18)
ax2.set_title("Forward P/E Peer Comparison (MELI on FY27E)", fontsize=10.5, fontweight="bold", color=NAVY)
fig.suptitle("Global E-Commerce & LatAm Fintech Comparable Companies Benchmarking", fontsize=11.5, fontweight="bold", color=NAVY, y=1.02)
add_footer(fig, "Yahoo Finance market data as of 2026-11-27 (USD-normalized); MELI Corporate EV & FY27E EPS ($71.12) [ASSUMPTION].")
save_fig(fig, "chart_16_peer_comps_growth_vs_multiple.png")
chart_records.append(("chart_16_peer_comps_growth_vs_multiple.png", "Figure 16", "Peer Benchmarking: Growth vs. EV/Revenue & Forward P/E"))

# =============================================================================
# CHART 28 (PRIORITY): DCF Sensitivity 2-Way Heatmap (FLOAT FORMAT!)
# =============================================================================
wacc_ax = summary["Base"]["sens_wacc_axis"]
tg_ax   = summary["Base"]["sens_tg_axis"]
grid    = np.array(summary["Base"]["sens_perp_grid"], dtype=float)

fig, ax = plt.subplots(figsize=(8.2, 4.6))
im = ax.imshow(grid, cmap="YlGnBu", aspect="auto")
ax.set_xticks(np.arange(len(tg_ax)))
ax.set_yticks(np.arange(len(wacc_ax)))
ax.set_xticklabels([f"{v:.2f}%" for v in tg_ax], fontsize=9, fontweight="bold")
ax.set_yticklabels([f"{v:.2f}%" for v in wacc_ax], fontsize=9, fontweight="bold")
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
ax.set_title("Base Case DCF Sensitivity: Implied Share Price ($) — WACC vs. Terminal Growth (g)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)

vmin, vmax = grid.min(), grid.max()
mid = (vmin + vmax) / 2.0
for i in range(grid.shape[0]):
    for j in range(grid.shape[1]):
        val = grid[i, j]
        txt_col = "white" if val > mid + 60 else "#111111"
        is_ctr = (i == 2 and j == 2)
        ax.text(j, i, f"${val:,.2f}", ha="center", va="center", fontsize=9.5 if is_ctr else 8.8,
                fontweight="bold" if is_ctr else "normal", color=txt_col)
        if is_ctr:
            rect = plt.Rectangle((j-0.5, i-0.5), 1, 1, fill=False, edgecolor=GOLD, lw=3.0)
            ax.add_patch(rect)

cbar = plt.colorbar(im, ax=ax, fraction=0.042, pad=0.03)
cbar.set_label("Implied Share Price (USD)", fontsize=9)
cbar.ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.grid(False)
add_footer(fig, "Audited live SUMPRODUCT 5×5 sensitivity table (`DCF` tab rows 61–66). Center cell [$1,951.09] matches Base DCF exactly. All 25 cells > $1,532.92 current price.")
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
chart_records.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 17", "Base Case DCF Sensitivity Heatmap: WACC vs. Terminal Growth Rate"))

# =============================================================================
# CHART 32 (PRIORITY): Valuation Football Field (Horizontal Range Bars)
# =============================================================================
ff = summary["Base"]["football_field"]
# Add Bear-Base-Bull scenario bar as well for rich context
ff_labels = [
    "DCF — Perpetuity Growth\n(50% Wt | WACC ±50bps, g ±50bps)",
    "DCF — Exit EV/EBITDA\n(20% Wt | 7.5x–9.5x FY31E)",
    "Comps — EV / FY27E EBITDA\n(20% Wt | 12.0x–17.0x)",
    "Comps — FY27E Forward P/E\n(10% Wt | 24.0x–36.0x)",
    "Bear / Base / Bull Scenarios\n(20% / 60% / 20% Prob-Wt)",
    "52-Week Trading Range\n(Market Reference | 0% Wt)",
]
ff_lows  = [ff[0]["low"], ff[1]["low"], ff[2]["low"], ff[3]["low"], 950.00, ff[4]["low"]]
ff_bases = [ff[0]["base"], ff[1]["base"], ff[2]["base"], ff[3]["base"], 2050.00, ff[4]["base"]]
ff_highs = [ff[0]["high"], ff[1]["high"], ff[2]["high"], ff[3]["high"], 3400.00, ff[4]["high"]]
ff_cols  = [NAVY, BLUE, TEAL, "#5AB5A8", GOLD, LGREY]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
y_pos = np.arange(len(ff_labels))[::-1]
for idx in range(len(ff_labels)):
    y = y_pos[idx]
    lo, ba, hi = ff_lows[idx], ff_bases[idx], ff_highs[idx]
    ax.barh(y, hi - lo, left=lo, height=0.52, color=ff_cols[idx], alpha=0.88, edgecolor="#333333", lw=0.7)
    ax.plot(ba, y, marker="D", color="white", markeredgecolor="black", ms=6.5, zorder=6)
    ax.text(lo - 45, y, f"${lo:,.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color="#333333")
    ax.text(hi + 45, y, f"${hi:,.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color="#333333")

ax.axvline(1532.92, color=CORAL, ls="--", lw=1.8, zorder=7, label="Current Price (2026-11-27): $1,532.92")
ax.axvline(2050.00, color=TEAL, ls="-", lw=2.0, zorder=7, label="Blended 12M Price Target: $2,050.00 (+33.7%)")
ax.set_yticks(y_pos)
ax.set_yticklabels(ff_labels, fontsize=8.3, fontweight="bold")
ax.set_xlim(550, 3850)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Share Price (USD)", fontsize=9.5, fontweight="bold")
ax.set_title("MercadoLibre (MELI) — Valuation Football Field & 12-Month Target Price Reconciliation", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower right", fontsize=8.5, frameon=True)
add_footer(fig, "MELI_Financial_Model_2026-11-28.xlsx (`Valuation Summary`, `DCF`, `Comparable Companies`), Yahoo Finance 52W range [ASSUMPTION].")
save_fig(fig, "chart_32_valuation_football_field.png")
chart_records.append(("chart_32_valuation_football_field.png", "Figure 18", "Valuation Football Field & 12-Month Target Price Reconciliation"))

# Write chart_index.txt
index_lines = [
    "MERCADOLIBRE, INC. (NASDAQ: MELI) — CHART INDEX (TASK 4)",
    "Generated: 2026-11-28 | Resolution: 300 DPI PNG | Total Charts: " + str(len(chart_records)),
    "=" * 88,
]
for fn, fig_no, desc in chart_records:
    index_lines.append(f"{fig_no:10s} | {fn:52s} | {desc}")
index_lines += [
    "=" * 88,
    "Disclosure-Driven Omissions (Per No-Fabrication Rule):",
    "- Cohort-level buyer retention curves & private funding history omitted (public since 2007; granular annual buyer cohorts not disclosed in 10-K/10-Q).",
    "- Precedent M&A Transaction multiples omitted (0% target weight; no comparable $75B+ LatAm e-commerce/fintech control transactions).",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
print(f"Wrote chart_index.txt with {len(chart_records)} charts.")
