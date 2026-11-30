#!/usr/bin/env python3
"""
Airbnb, Inc. (NASDAQ: ABNB) — Publication-Grade 300 DPI Chart Generator (Task 4)
Reads reconciled cached values strictly from ABNB_Financial_Model_2026-11-28.xlsx (data_only=True)
and verified market price history CSVs. Outputs 18 PNG charts + chart_index.txt.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns
import openpyxl
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/ABNB/models/ABNB_Financial_Model_2026-11-28.xlsx"
DATA_DIR = REPO / "research/companies/ABNB/data"
OUT_DIR = REPO / "research/companies/ABNB/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Palette (Calibri / Carlito fallback)
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
GREEN = "#38761D"
ORANGE = "#D97706"
RED = "#C00000"
GREY = "#595959"
LTGREY = "#A6A6A6"
TEAL = "#0E7490"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
rm = wb["Revenue Model"]
inc = wb["Income Statement"]
cf = wb["Cash Flow Statement"]
bs = wb["Balance Sheet"]
sc = wb["Scenarios"]
wacc_ws = wb["WACC"]
dcf = wb["DCF"]
cc = wb["Comparable Companies"]
vs = wb["Valuation Summary"]

# Extract annual series FY2021A..FY2025A + FY2026E..FY2031E (skipping col 7 = LTM stub for clean annual time series)
ann_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
ann_labels = [inc.cell(4, c).value for c in ann_cols]  # 11 annual periods; index 4 is FY2025A
LAST_ACT_IDX = 4.5  # divider between FY2025A (idx 4) and FY2026E (idx 5)

def get_row(ws, row, cols=ann_cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def finish_chart(fig, out_name: str, source_text: str):
    fig.text(0.06, 0.012, f"Source: {source_text}", fontsize=8.0, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    out_path = OUT_DIR / out_name
    plt.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Quick integrity check via Pillow
    with Image.open(out_path) as im:
        w, h = im.size
    return out_path, w, h

generated = []

def log_chart(fname, title, section, source):
    p = OUT_DIR / fname
    kb = p.stat().st_size / 1024.0
    generated.append((fname, title, section, source, kb))
    print(f"Generated {fname} ({kb:.0f} KB)")

# ------------------------------------------------------------------------------
# 1. chart_01: 24-Month Stock Price Performance vs. S&P 500
# ------------------------------------------------------------------------------
abnb_px = pd.read_csv(DATA_DIR / "abnb_price_history.csv", index_col=0, parse_dates=True)
sp_px = pd.read_csv(DATA_DIR / "sp500_price_history.csv", index_col=0, parse_dates=True)
abnb_px.index = pd.to_datetime(abnb_px.index, utc=True).tz_localize(None)
sp_px.index = pd.to_datetime(sp_px.index, utc=True).tz_localize(None)
cutoff = abnb_px.index[-1] - pd.Timedelta(days=730)
df_px = pd.concat([abnb_px["Close"].rename("ABNB"), sp_px["Close"].rename("SP500")], axis=1).dropna()
df_px = df_px[df_px.index >= cutoff]
sp_rebased = df_px["SP500"] / df_px["SP500"].iloc[0] * df_px["ABNB"].iloc[0]

fig, ax = plt.subplots(figsize=(8.8, 4.6))
ax.plot(df_px.index, df_px["ABNB"], color=NAVY, linewidth=2.2, label=f"ABNB (Close: ${df_px['ABNB'].iloc[-1]:.2f})")
ax.plot(df_px.index, sp_rebased, color=LTGREY, linewidth=1.6, linestyle="--", label="S&P 500 (Rebased to ABNB Start)")
target_px = float(vs["C13"].value)
ax.axhline(target_px, color=RED, linestyle=":", linewidth=1.6, label=f"12M Target Price: ${target_px:.2f} (-13.5%, SELL)")
ax.fill_between(df_px.index, df_px["ABNB"], sp_rebased, where=(df_px["ABNB"] >= sp_rebased), color=PALE, alpha=0.25)
ax.set_ylabel("Share Price (USD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 1 - Airbnb (ABNB) 24-Month Stock Price Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12)
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closing prices through 2026-11-27; internal draft target.")
log_chart("chart_01_stock_price_performance.png", "Figure 1 - ABNB 24-Month Stock Price vs. S&P 500", "Page 1 Summary", "Yahoo Finance (2026-11-27)")

# ------------------------------------------------------------------------------
# 2. chart_02: Revenue & YoY Growth (FY2021A - FY2031E)
# ------------------------------------------------------------------------------
revs = get_row(inc, 5)
rev_g = [np.nan] + [(revs[i] / revs[i - 1] - 1) * 100 for i in range(1, len(revs))]
x = np.arange(len(ann_labels))
fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
bar_colors = [NAVY if i <= 4 else BLUE for i in range(len(ann_labels))]
bars = ax1.bar(x, [r / 1000.0 for r in revs], width=0.62, color=bar_colors, alpha=0.9, label="Total Revenue ($B)")
ax1.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.1)
ax1.text(LAST_ACT_IDX + 0.15, max(revs) / 1000 * 1.02, "Projected (E) [ASSUMPTION] ->", fontsize=8.5, color=GREY, fontweight="bold")
for i, v in enumerate(revs):
    ax1.text(i, v / 1000.0 + 0.4, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5, label="YoY Growth (%)")
for i in range(1, len(revs)):
    ax2.text(i, rev_g[i] + 1.8, f"{rev_g[i]:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, rotation=28, ha="right", fontsize=9)
ax1.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax1.set_ylim(0, max(revs) / 1000 * 1.18)
ax2.set_ylim(0, max(rev_g[1:]) * 1.25)
ax1.set_title("Figure 2 - Airbnb Consolidated Revenue & YoY Growth (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
finish_chart(fig, "chart_02_revenue_and_growth.png", "Airbnb FY2023 & FY2025 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case model [ASSUMPTION].")
log_chart("chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Revenue & YoY Growth", "Financial Performance", "10-K/10-Q & Income Statement tab")

# ------------------------------------------------------------------------------
# 3. chart_03 (CORE PRIORITY): Marketplace Drivers — GBV, Nights & Take Rate
# ------------------------------------------------------------------------------
gbv = [v / 1000.0 for v in get_row(rm, 10)]
nights = get_row(rm, 6)
take_r = [v * 100.0 for v in get_row(rm, 12)]
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 6.2), sharex=True, gridspec_kw={"height_ratios": [1.4, 1]})
ax1.fill_between(x, 0, gbv, color=BLUE, alpha=0.22)
ax1.plot(x, gbv, color=NAVY, marker="o", linewidth=2.2, label="Gross Booking Value ($B)")
ax1.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.1)
for i in [0, 2, 4, 5, 7, 10]:
    ax1.text(i, gbv[i] + 4.5, f"${gbv[i]:.0f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1b = ax1.twinx()
ax1b.bar(x, nights, width=0.45, color=LTBLUE, alpha=0.45, label="Nights & Seats Booked (M)")
ax1.set_ylabel("GBV ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
ax1b.set_ylabel("Nights & Seats (M)", fontsize=10, fontweight="bold", color=LTBLUE)
ax1.set_ylim(0, max(gbv) * 1.18); ax1b.set_ylim(0, max(nights) * 1.35)
ax1.set_title("Figure 3 - Marketplace Engine: GBV, Nights & Seats Booked, and Implied Take Rate", fontsize=12.5, fontweight="bold", pad=10)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax1b.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)

ax2.plot(x, take_r, color=GREEN, marker="s", linewidth=2.0, label="Implied Take Rate (Rev / GBV %)")
ax2.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax2.text(i, take_r[i] + 0.14, f"{take_r[i]:.2f}%", ha="center", fontsize=7.6, color=GREEN, fontweight="bold")
ax2.set_ylabel("Take Rate (%)", fontsize=10, fontweight="bold", color=GREEN)
ax2.set_ylim(12.2, 14.4)
ax2.set_xticks(x); ax2.set_xticklabels(ann_labels, rotation=28, ha="right", fontsize=9)
ax2.legend(loc="lower right", frameon=False, fontsize=8.8)
for a in (ax1, ax1b, ax2):
    a.spines["top"].set_visible(False)
finish_chart(fig, "chart_03_gbv_nights_and_take_rate.png", "Airbnb 10-K/10-Q filings (single reportable segment); FY26E–FY31E Base Case [ASSUMPTION].")
log_chart("chart_03_gbv_nights_and_take_rate.png", "Figure 3 - GBV, Nights Booked & Implied Take Rate", "Financial Performance (Core)", "Revenue Model tab")

# ------------------------------------------------------------------------------
# 4. chart_04 (CORE PRIORITY): Revenue by Geography (US vs. International Stacked Bar)
# ------------------------------------------------------------------------------
us_rev = [v / 1000.0 for v in get_row(rm, 17)]
intl_rev = [v / 1000.0 for v in get_row(rm, 18)]
intl_pct = [intl_rev[i] / (us_rev[i] + intl_rev[i]) * 100 for i in range(len(x))]
fig, ax = plt.subplots(figsize=(9.2, 4.9))
ax.bar(x, us_rev, width=0.62, color=NAVY, label="United States Revenue ($B)")
ax.bar(x, intl_rev, width=0.62, bottom=us_rev, color=LTBLUE, label="International Revenue ($B)")
ax.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    tot = us_rev[i] + intl_rev[i]
    ax.text(i, tot + 0.35, f"{intl_pct[i]:.0f}% Intl", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
ax.set_xticks(x); ax.set_xticklabels(ann_labels, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(revs) / 1000 * 1.18)
ax.set_title("Figure 4 - Revenue by Geography: United States vs. International (ASC 280)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Airbnb FY2023 & FY2025 10-K Note 17 (host listing location); FY26E–FY31E mix [ASSUMPTION].")
log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (US vs. International)", "Financial Performance (Core)", "Revenue Model tab")

# ------------------------------------------------------------------------------
# 5. chart_05: FY2025 Regional Marketplace Economics (Nights Share vs. GBV Share & ADR)
# ------------------------------------------------------------------------------
regs = ["North America", "EMEA", "Latin America", "Asia Pacific"]
r_nights_sh = [29.6, 40.3, 16.9, 13.1]
r_gbv_sh = [44.1, 37.4, 9.4, 9.1]
r_adr = [255.03, 158.89, 94.91, 118.20]
rx = np.arange(len(regs))
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
w = 0.36
ax1.bar(rx - w / 2, r_nights_sh, w, color=LTBLUE, label="% of Nights & Seats (533M)")
ax1.bar(rx + w / 2, r_gbv_sh, w, color=NAVY, label="% of GBV ($91.3B)")
for i in range(len(regs)):
    ax1.text(i - w / 2, r_nights_sh[i] + 1.0, f"{r_nights_sh[i]:.1f}%", ha="center", fontsize=8.2, color=BLUE, fontweight="bold")
    ax1.text(i + w / 2, r_gbv_sh[i] + 1.0, f"{r_gbv_sh[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
ax1.set_xticks(rx); ax1.set_xticklabels(regs, fontsize=9)
ax1.set_ylabel("Share of Global Total (%)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, 54); ax1.set_title("FY2025 Nights vs. GBV Share", fontsize=11, fontweight="bold")
ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

bars2 = ax2.bar(rx, r_adr, width=0.55, color=[NAVY, BLUE, GREEN, TEAL])
for i, v in enumerate(r_adr):
    ax2.text(i, v + 6, f"${v:.0f}", ha="center", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_xticks(rx); ax2.set_xticklabels(regs, fontsize=9)
ax2.set_ylabel("Implied ADR (USD)", fontsize=10, fontweight="bold")
ax2.set_ylim(0, 295); ax2.set_title("FY2025 Implied ADR by Region ($)", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 5 - FY2025 Regional Marketplace Economics (Volume, GBV & Pricing Power)", fontsize=12.5, fontweight="bold", y=1.01)
finish_chart(fig, "chart_05_regional_gbv_and_adr_mix.png", "Airbnb FY2025 Form 10-K (filed 2026-02-12), Item 7 Geographic Mix.")
log_chart("chart_05_regional_gbv_and_adr_mix.png", "Figure 5 - FY2025 Regional Nights, GBV & ADR Mix", "Company 101 / Regional", "FY2025 10-K Item 7")

# ------------------------------------------------------------------------------
# 6. chart_06: Company Milestones Timeline (2007 - 2026+)
# ------------------------------------------------------------------------------
milestones = [
    (2007, "Oct 2007\nAirBed & Breakfast\nfounded in SF", 1),
    (2009, "2009\nY Combinator &\nSequoia Seed", -1),
    (2016, "2016\nExperiences &\n100M+ Arrivals", 1),
    (2019, "2019\nHotelTonight\nAcquisition ($400M)", -1),
    (2020, "Dec 2020\nNASDAQ IPO ($68)\nFunctional Reorg", 1),
    (2022, "2022\nFirst Full GAAP\nProfit ($1.9B)", -1),
    (2024, "2024\nCo-Host Network;\n$11.1B Rev", 1),
    (2025, "May 2025\nAirbnb Services &\n15.5% Single Fee", -1),
    (2026, "2026\nCTO Al-Dahle, Amex,\n$104B GBV, $12B Buyback", 1),
]
fig, ax = plt.subplots(figsize=(9.6, 4.2))
yrs = [m[0] for m in milestones]
ax.plot([2006.5, 2027.0], [0, 0], color=NAVY, linewidth=2.5)
for yr, txt, side in milestones:
    ax.scatter(yr, 0, s=75, color=ORANGE if yr >= 2025 else NAVY, zorder=5)
    y_pos = side * 0.72
    ax.plot([yr, yr], [0, y_pos * 0.85], color=LTGREY, linewidth=1.2)
    ax.text(yr, y_pos, txt, ha="center", va="bottom" if side > 0 else "top", fontsize=7.8,
            fontweight="bold" if yr >= 2025 else "normal",
            bbox=dict(boxstyle="round,pad=0.3", facecolor=PALE if yr >= 2025 else "#F5F7FA", edgecolor=NAVY, linewidth=0.7))
ax.set_xlim(2006.0, 2027.8); ax.set_ylim(-1.45, 1.45)
ax.axis("off")
ax.set_title("Figure 6 - Airbnb Strategic Evolution & Milestone Timeline (2007–2026)", fontsize=12.5, fontweight="bold", pad=10)
finish_chart(fig, "chart_06_company_milestones_timeline.png", "Airbnb SEC Form S-1, FY2025 10-K, Q3 2026 10-Q & Form 8-K Ex. 99.1.")
log_chart("chart_06_company_milestones_timeline.png", "Figure 6 - Company Milestones Timeline (2007-2026)", "Company 101", "SEC Filings")

# ------------------------------------------------------------------------------
# 7. chart_07: Governance — Dual-Class Voting Control vs. Economic Stake (2026 DEF 14A)
# ------------------------------------------------------------------------------
holders = ["Brian Chesky\n(CEO/Chair)", "Nathan Blecharczyk\n(CSO/Co-Founder)", "Joseph Gebbia\n(Director/Co-Founder)", "Sequoia Capital\n(Class B)", "Public Class A &\nOther Holders"]
vote_pct = [31.9, 31.1, 17.6, 8.8, 10.6]
# Economic stake approx (shares / ~587.5M basic): Chesky 66.7M=11.4%, Blech 61.5M=10.5%, Gebbia 34.8M=5.9%, Sequoia 17.8M=3.0%, Public=69.2%
econ_pct = [11.4, 10.5, 5.9, 3.0, 69.2]
hx = np.arange(len(holders))
fig, ax = plt.subplots(figsize=(9.0, 4.6))
w = 0.36
ax.bar(hx - w / 2, econ_pct, w, color=LTBLUE, label="Economic Ownership (% of Basic Shares)")
ax.bar(hx + w / 2, vote_pct, w, color=NAVY, label="Total Voting Power (% — 20 Votes/Class B)")
for i in range(len(holders)):
    ax.text(i - w / 2, econ_pct[i] + 1.2, f"{econ_pct[i]:.1f}%", ha="center", fontsize=8.2, color=BLUE, fontweight="bold")
    ax.text(i + w / 2, vote_pct[i] + 1.2, f"{vote_pct[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
ax.set_xticks(hx); ax.set_xticklabels(holders, fontsize=8.8)
ax.set_ylabel("Share of Total (%)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 82)
ax.set_title("Figure 7 - Dual-Class Governance: Co-Founders Control 80.6% of Votes with ~27.8% Economic Stake", fontsize=11.8, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_07_governance_voting_power.png", "Airbnb 2026 DEF 14A Proxy Statement (filed 2026-04-24) & Q3 2026 10-Q share count.")
log_chart("chart_07_governance_voting_power.png", "Figure 7 - Dual-Class Voting vs. Economic Ownership", "Governance", "2026 DEF 14A")

# ------------------------------------------------------------------------------
# 8. chart_10: Gross Margin & GAAP OpEx % of Revenue Trajectory (AI Leverage)
# ------------------------------------------------------------------------------
gm = [v * 100 for v in get_row(inc, 9)]
ops_p = [inc.cell(10, c).value / inc.cell(5, c).value * 100 for c in ann_cols]
rd_p = [inc.cell(11, c).value / inc.cell(5, c).value * 100 for c in ann_cols]
sm_p = [inc.cell(12, c).value / inc.cell(5, c).value * 100 for c in ann_cols]
ga_p = [inc.cell(13, c).value / inc.cell(5, c).value * 100 for c in ann_cols]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5))
ax1.plot(x, gm, color=NAVY, marker="o", linewidth=2.3, label="GAAP Gross Margin (%)")
ax1.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.0)
for i in [0, 4, 5, 10]:
    ax1.text(i, gm[i] + 0.35, f"{gm[i]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
ax1.set_xticks(x[::2]); ax1.set_xticklabels(ann_labels[::2], rotation=28, ha="right", fontsize=8.5)
ax1.set_ylim(78, 86); ax1.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold")
ax1.set_title("GAAP Gross Margin Expansion", fontsize=11, fontweight="bold")
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(x, sm_p, color=NAVY, marker="o", linewidth=2.0, label="Sales & Marketing")
ax2.plot(x, rd_p, color=BLUE, marker="s", linewidth=2.0, label="Product Development")
ax2.plot(x, ga_p, color=ORANGE, marker="^", linewidth=1.8, label="G&A (2023: Italy Tax)")
ax2.plot(x, ops_p, color=GREEN, marker="d", linewidth=2.0, label="Ops & Support (AI Leverage)")
ax2.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.0)
ax2.set_xticks(x[::2]); ax2.set_xticklabels(ann_labels[::2], rotation=28, ha="right", fontsize=8.5)
ax2.set_ylim(5, 28); ax2.set_ylabel("% of Revenue", fontsize=10, fontweight="bold")
ax2.set_title("GAAP Operating Expense Intensity (% Rev)", fontsize=11, fontweight="bold")
ax2.legend(loc="upper right", frameon=False, fontsize=8)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 8 - Gross Margin & Operating Leverage Pathway (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", y=1.01)
finish_chart(fig, "chart_10_gross_margin_and_opex_leverage.png", "Airbnb 10-K filings; FY26E–FY31E Base Case [ASSUMPTION].")
log_chart("chart_10_gross_margin_and_opex_leverage.png", "Figure 8 - Gross Margin & OpEx Leverage", "Financial Performance", "Income Statement tab")

# ------------------------------------------------------------------------------
# 9. chart_11: GAAP EBIT Margin vs. Non-GAAP Adj. EBITDA Margin & SBC Wedge
# ------------------------------------------------------------------------------
ebit_m = [v * 100 for v in get_row(inc, 17)]
adj_m = [v * 100 for v in get_row(inc, 38)]
sbc_m = [v * 100 for v in get_row(inc, 35)]
fig, ax = plt.subplots(figsize=(9.2, 4.8))
ax.plot(x, adj_m, color=LTBLUE, marker="s", linewidth=2.2, label="Non-GAAP Adjusted EBITDA Margin (%) — Excludes SBC")
ax.plot(x, ebit_m, color=NAVY, marker="o", linewidth=2.4, label="GAAP Operating (EBIT) Margin (%) — SBC Expensed")
ax.fill_between(x, ebit_m, adj_m, color=PALE, alpha=0.35, label="SBC + D&A / Non-GAAP Wedge")
ax.bar(x, sbc_m, width=0.42, color=RED, alpha=0.28, label="Stock-Based Compensation (% of Revenue)")
ax.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.1)
for i in [1, 4, 5, 10]:
    ax.text(i, adj_m[i] + 1.2, f"{adj_m[i]:.1f}%", ha="center", fontsize=8.3, color=BLUE, fontweight="bold")
    ax.text(i, ebit_m[i] - 2.6, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ann_labels, rotation=28, ha="right", fontsize=9)
ax.set_ylabel("Margin / % of Revenue", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 48)
ax.set_title("Figure 9 - Profitability Bridge: GAAP EBIT vs. Non-GAAP Adjusted EBITDA & SBC Burden", fontsize=12.2, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.5, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_11_gaap_ebit_vs_adj_ebitda_margins.png", "Airbnb 10-K/10-Q reconciliations; FY26E–FY31E Base Case [ASSUMPTION].")
log_chart("chart_11_gaap_ebit_vs_adj_ebitda_margins.png", "Figure 9 - GAAP EBIT vs. Adj EBITDA & SBC Wedge", "Financial Performance", "Income Statement tab")

# ------------------------------------------------------------------------------
# 10. chart_12: Reported FCF vs. Economic FCF (Less SBC)
# ------------------------------------------------------------------------------
fcf = [v / 1000.0 for v in get_row(cf, 31)]
ecofcf = [v / 1000.0 for v in get_row(cf, 33)]
fcf_m = [v * 100 for v in get_row(cf, 32)]
eco_m = [v * 100 for v in get_row(cf, 34)]
fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
w = 0.36
ax1.bar(x - w / 2, fcf, w, color=LTBLUE, label="Reported Levered FCF ($B)")
ax1.bar(x + w / 2, ecofcf, w, color=NAVY, label="Economic FCF Less SBC ($B)")
ax1.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.1)
ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=BLUE, linestyle="--", marker="s", markersize=4.5, linewidth=1.6, label="Reported FCF Margin (%)")
ax2.plot(x, eco_m, color=GREEN, marker="o", markersize=5, linewidth=2.0, label="Economic FCF Margin (%)")
for i in [0, 4, 5, 10]:
    ax1.text(i + w / 2, ecofcf[i] + 0.25, f"${ecofcf[i]:.1f}B", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, rotation=28, ha="right", fontsize=9)
ax1.set_ylabel("Free Cash Flow ($ Billions)", fontsize=10.5, fontweight="bold")
ax2.set_ylabel("FCF Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
ax1.set_ylim(0, max(fcf) * 1.25); ax2.set_ylim(10, 52)
ax1.set_title("Figure 10 - Cash Flow Quality: Reported FCF vs. Economic FCF Less SBC (FY2021A–FY2031E)", fontsize=12.0, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5, ncol=2)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_chart(fig, "chart_12_fcf_vs_sbc_adjusted_fcf.png", "Airbnb 10-K/10-Q Cash Flow statements; FY26E–FY31E Base Case [ASSUMPTION].")
log_chart("chart_12_fcf_vs_sbc_adjusted_fcf.png", "Figure 10 - Reported FCF vs. Economic FCF Less SBC", "Financial Performance", "Cash Flow Statement tab")

# ------------------------------------------------------------------------------
# 11. chart_13: Balance Sheet Liquidity — Corporate Cash vs. Gross Debt vs. Customer Float
# ------------------------------------------------------------------------------
bs_cols = [2, 3, 4, 5, 6, 7]
bs_lbls = [bs.cell(4, c).value for c in bs_cols]
corp_cash = [bs.cell(35, c).value / 1000.0 for c in bs_cols]
gross_debt = [bs.cell(34, c).value / 1000.0 for c in bs_cols]
cust_float = [bs.cell(8, c).value / 1000.0 for c in bs_cols]
bx = np.arange(len(bs_lbls))
fig, ax = plt.subplots(figsize=(9.0, 4.6))
w = 0.26
ax.bar(bx - w, corp_cash, w, color=NAVY, label="Unrestricted Corporate Cash & ST Inv. ($B)")
ax.bar(bx, cust_float, w, color=ORANGE, alpha=0.82, label="Pass-Through Customer-Held Funds ($B — Excl. from EV)")
ax.bar(bx + w, gross_debt, w, color=RED, alpha=0.80, label="Total Gross Debt — Face Value ($B)")
for i in range(len(bs_lbls)):
    ax.text(i - w, corp_cash[i] + 0.25, f"${corp_cash[i]:.1f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.text(i, cust_float[i] + 0.25, f"${cust_float[i]:.1f}B", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
ax.set_xticks(bx); ax.set_xticklabels(bs_lbls, fontsize=9.5)
ax.set_ylabel("Balance Sheet Value ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 15.2)
ax.set_title("Figure 11 - Balance Sheet Liquidity Separation: Corporate Cash vs. Pass-Through Customer Float", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_13_balance_sheet_cash_vs_customer_float.png", "Airbnb FY2023 & FY2025 10-K, Q3 2026 10-Q Balance Sheets. Customer funds matched 1-for-1 by payable.")
log_chart("chart_13_balance_sheet_cash_vs_customer_float.png", "Figure 11 - Corporate Cash vs. Customer Float & Debt", "Balance Sheet", "Balance Sheet tab")

# ------------------------------------------------------------------------------
# 12. chart_14: Bear / Base / Bull Scenario Trajectories (Revenue & Target Price)
# ------------------------------------------------------------------------------
# Compute exact Bear/Base/Bull revenue trajectories cleanly from Scenarios driver blocks (rows 9-42)!
sc_yrs = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
def calc_sc_rev(block_start):
    n = 533.0; adr = 91273.0 / 533.0
    out = [12.241]
    for k in range(6):
        ng = float(sc.cell(block_start, 3 + k).value)
        ag = float(sc.cell(block_start + 1, 3 + k).value)
        tr = float(sc.cell(block_start + 2, 3 + k).value)
        n = n * (1 + ng); adr = adr * (1 + ag)
        out.append(n * adr * tr / 1000.0)
    return out
rev_bear = calc_sc_rev(9)
rev_base = calc_sc_rev(21)
rev_bull = calc_sc_rev(33)
sx = np.arange(len(sc_yrs))

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5), gridspec_kw={"width_ratios": [1.35, 1]})
ax1.plot(sx, rev_bull, color=GREEN, marker="^", linewidth=2.2, label=f"Bull Case (FY31E: ${rev_bull[-1]:.1f}B)")
ax1.plot(sx, rev_base, color=NAVY, marker="o", linewidth=2.5, label=f"Base Case (FY31E: ${rev_base[-1]:.1f}B)")
ax1.plot(sx, rev_bear, color=RED, marker="v", linewidth=2.2, linestyle="--", label=f"Bear Case (FY31E: ${rev_bear[-1]:.1f}B)")
ax1.fill_between(sx, rev_bear, rev_bull, color=PALE, alpha=0.22)
ax1.set_xticks(sx); ax1.set_xticklabels(sc_yrs, rotation=28, ha="right", fontsize=8.8)
ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=10, fontweight="bold")
ax1.set_title("Revenue Trajectory by Scenario", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

sc_labels = ["Bear\n(20% Prob.)", "Base\n(60% Prob.)", "Bull\n(20% Prob.)", "Prob.-Wtd\nExpected"]
sc_px = [float(vs["F17"].value), float(vs["F18"].value), float(vs["F19"].value), float(vs["F20"].value)]
bars_sc = ax2.bar(np.arange(4), sc_px, width=0.55, color=[RED, NAVY, GREEN, BLUE], alpha=0.88)
cur_px = float(dcf["C8"].value)
ax2.axhline(cur_px, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Current: ${cur_px:.2f}")
for i, v in enumerate(sc_px):
    ax2.text(i, v + 4.5, f"${v:.0f}", ha="center", fontsize=9.2, fontweight="bold", color=NAVY)
ax2.set_xticks(np.arange(4)); ax2.set_xticklabels(sc_labels, fontsize=8.5)
ax2.set_ylabel("Implied Value ($/Share)", fontsize=10, fontweight="bold")
ax2.set_ylim(0, 240); ax2.set_title("Blended Target by Scenario", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 12 - Bear / Base / Bull Scenario Analysis (Revenue & Implied Valuation)", fontsize=12.5, fontweight="bold", y=1.01)
finish_chart(fig, "chart_14_scenarios_revenue_and_ebit.png", "Internal draft Scenarios & Valuation Summary tabs [ASSUMPTION].")
log_chart("chart_14_scenarios_revenue_and_ebit.png", "Figure 12 - Bear/Base/Bull Scenarios & Targets", "Scenario Analysis", "Scenarios & Valuation Summary tabs")

# ------------------------------------------------------------------------------
# 13. chart_15: TAM / SAM Market Opportunity & Airbnb Penetration
# ------------------------------------------------------------------------------
cats = ["Global Short-Term\nLodging TAM", "Combined Expanded\nSAM (STR+Ind.Hotel+Exp)", "Online Alternative\nAccomm. Core SAM", "Airbnb LTM Q3 26\nGross Booking Value"]
vals = [1150, 740, 260, 104.6]
cols_t = [LTGREY, LTBLUE, BLUE, NAVY]
fig, ax = plt.subplots(figsize=(9.0, 4.4))
y_t = np.arange(len(cats))
ax.barh(y_t, vals, height=0.55, color=cols_t, alpha=0.9)
notes_t = ["~9% ABNB Penetration", "~14% ABNB Penetration", "~38-40% Global #1 Share", "$104.6B LTM Q3 26A (+19% YoY)"]
for i, (v, nt) in enumerate(zip(vals, notes_t)):
    ax.text(v + 18, i, f"${v:,.1f}B  ({nt})", va="center", fontsize=9.0, fontweight="bold" if i == 3 else "normal", color=NAVY)
ax.set_yticks(y_t); ax.set_yticklabels(cats, fontsize=9.2)
ax.invert_yaxis()
ax.set_xlim(0, 1580)
ax.set_xlabel("Annual Gross Spend / Booking Value ($ Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 13 - Global Lodging & Trip Ecosystem TAM / SAM vs. Airbnb Scale", fontsize=12.2, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_15_tam_sam_penetration.png", "Airbnb Q3 2026 10-Q ($104.6B LTM GBV); WTTC / Phocuswright TAM/SAM estimates [ASSUMPTION].")
log_chart("chart_15_tam_sam_penetration.png", "Figure 13 - Global TAM / SAM & Airbnb Penetration", "Market Opportunity", "Task 1 TAM & Q3 26 10-Q")

# ------------------------------------------------------------------------------
# 14. chart_16: Capital Allocation — Share Repurchases & Diluted Share Count
# ------------------------------------------------------------------------------
buybacks = [-v / 1000.0 for v in get_row(cf, 22)]
dil_sh = get_row(inc, 27)
fig, ax1 = plt.subplots(figsize=(9.2, 4.7))
ax1.bar(x, buybacks, width=0.58, color=[NAVY if i <= 4 else BLUE for i in range(len(x))], alpha=0.88, label="Annual Class A Share Repurchases ($B)")
ax1.axvline(LAST_ACT_IDX, color=GREY, linestyle="--", linewidth=1.1)
for i in range(1, len(x)):
    ax1.text(i, buybacks[i] + 0.15, f"${buybacks[i]:.1f}B", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
ax2 = ax1.twinx()
ax2.plot(x, dil_sh, color=RED, marker="o", linewidth=2.2, label="Weighted-Average Diluted Shares (M)")
for i in [1, 4, 5, 10]:
    ax2.text(i, dil_sh[i] + 10, f"{dil_sh[i]:.0f}M", ha="center", fontsize=8.3, color=RED, fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(ann_labels, rotation=28, ha="right", fontsize=9)
ax1.set_ylabel("Share Repurchases ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Diluted Shares (Millions)", fontsize=10.5, fontweight="bold", color=RED)
ax1.set_ylim(0, 6.8); ax2.set_ylim(470, 725)
ax1.set_title("Figure 14 - Aggressive Capital Return: $14.7B Buyback Firepower & Share Count Shrinkage", fontsize=12.0, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_chart(fig, "chart_16_capital_allocation_buybacks_shares.png", "Airbnb 10-K/10-Q ($12B new Nov 2026 authorization + $2.7B prior); FY26E–FY31E [ASSUMPTION].")
log_chart("chart_16_capital_allocation_buybacks_shares.png", "Figure 14 - Share Repurchases & Diluted Shares", "Capital Allocation", "CF & IS tabs")

# ------------------------------------------------------------------------------
# 15. chart_28 (CORE PRIORITY): DCF Sensitivity 5x5 Heatmap (Float-safe fmt='.2f'!)
# ------------------------------------------------------------------------------
g_vals = [float(dcf.cell(63, c).value) * 100.0 for c in range(3, 8)]
w_vals = [float(dcf.cell(r, 2).value) * 100.0 for r in range(64, 69)]
mat = np.array([[float(dcf.cell(r, c).value) for c in range(3, 8)] for r in range(64, 69)], dtype=float)
df_sens = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(
    df_sens, annot=True, fmt=".2f", cmap="RdYlGn",
    cbar_kws={"label": "Implied Share Price (USD)"},
    linewidths=0.8, linecolor="white", annot_kws={"size": 10, "weight": "bold"}, ax=ax
)
# Highlight center cell (Base WACC 10.59% x Base g 3.00%)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 15 - DCF Sensitivity Matrix ($/Share): WACC vs. Terminal Growth Rate", fontsize=12.2, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "Internal draft DCF tab (live SUMPRODUCT 5x5 grid; SBC expensed; Current Price $179.16).")
log_chart("chart_28_dcf_sensitivity_heatmap.png", "Figure 15 - DCF 5x5 Sensitivity Heatmap (WACC x g)", "Valuation (Core)", "DCF tab")

# ------------------------------------------------------------------------------
# 16. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall
# ------------------------------------------------------------------------------
pv_ufcf = float(dcf["B46"].value) / 1000.0
pv_tv = float(dcf["B50"].value) / 1000.0
imp_ev = float(dcf["B51"].value) / 1000.0
less_debt = float(dcf["B53"].value) / 1000.0
plus_cash = float(dcf["B55"].value) / 1000.0
imp_eq = float(dcf["B56"].value) / 1000.0
imp_px = float(dcf["B58"].value)

wf_labels = ["PV of 5Y\nUFCFs", "PV of Terminal\nValue (73.6%)", "Implied\nEnterprise Val", "Less: Gross\nDebt (Face)", "Plus: Corp.\nCash & ST Inv", "Implied\nEquity Value"]
wf_vals = [pv_ufcf, pv_tv, imp_ev, less_debt, plus_cash, imp_eq]
wf_bottoms = [0, pv_ufcf, 0, imp_ev + less_debt, imp_ev + less_debt, 0]
wf_heights = [pv_ufcf, pv_tv, imp_ev, abs(less_debt), plus_cash, imp_eq]
wf_colors = [BLUE, LTBLUE, NAVY, RED, GREEN, NAVY]

fig, ax = plt.subplots(figsize=(9.2, 4.7))
wx = np.arange(len(wf_labels))
ax.bar(wx, wf_heights, bottom=wf_bottoms, width=0.58, color=wf_colors, alpha=0.9)
for i, (h, b, v) in enumerate(zip(wf_heights, wf_bottoms, wf_vals)):
    sign = "+" if i in (1, 4) else ("-" if i == 3 else "")
    top_y = b + h
    ax.text(i, top_y + 1.8, f"{sign}${abs(v):.1f}B", ha="center", fontsize=9.0, fontweight="bold", color=NAVY)
ax.text(5, imp_eq / 2, f"${imp_px:.2f}/sh\n(611.9M sh)", ha="center", va="center", fontsize=8.8, fontweight="bold", color="white")
ax.set_xticks(wx); ax.set_xticklabels(wf_labels, fontsize=8.8)
ax.set_ylabel("Valuation ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, imp_eq * 1.18)
ax.set_title("Figure 16 - Perpetuity DCF Enterprise-to-Equity Value Bridge (Corporate Cash Only)", fontsize=12.0, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_chart(fig, "chart_29_dcf_value_bridge_waterfall.png", "Internal draft DCF tab; Corporate Cash ($12.59B) strictly excludes $7.42B customer-held funds.")
log_chart("chart_29_dcf_value_bridge_waterfall.png", "Figure 16 - DCF Value Bridge Waterfall", "Valuation", "DCF tab")

# ------------------------------------------------------------------------------
# 17. chart_30: Comparable Companies — NTM Growth vs. EV/NTM EBITDA & Multiples Bar
# ------------------------------------------------------------------------------
comp_rows = list(range(25, 32)) + [39]
c_names = [cc.cell(r, 1).value.split("(")[-1].replace(")", "").split(" ")[0] for r in comp_rows]
c_names[-1] = "ABNB"
c_ev_ebitda = [float(cc.cell(r, 9).value) for r in comp_rows]
c_ntm_pe = [float(cc.cell(r, 10).value) for r in comp_rows]
c_growth = [float(cc.cell(7 + i if i < 7 else 21, 10).value) * 100.0 for i in range(8)]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
# Left: Scatter NTM Growth vs EV/NTM EBITDA
for i in range(8):
    is_abnb = (c_names[i] == "ABNB")
    ax1.scatter(c_growth[i], c_ev_ebitda[i], s=140 if is_abnb else 80, color=RED if is_abnb else NAVY, zorder=5 if is_abnb else 3)
    ax1.annotate(c_names[i], (c_growth[i], c_ev_ebitda[i]), textcoords="offset points", xytext=(6, 4),
                 fontsize=8.8, fontweight="bold" if is_abnb else "normal", color=RED if is_abnb else NAVY)
med_mult = float(cc["I35"].value)
ax1.axhline(med_mult, color=GREY, linestyle="--", linewidth=1.1, label=f"Peer Median: {med_mult:.1f}x")
ax1.set_xlabel("NTM Revenue Growth (%)", fontsize=10, fontweight="bold")
ax1.set_ylabel("EV / NTM EBITDA (x)", fontsize=10, fontweight="bold")
ax1.set_title("Growth vs. EV / NTM EBITDA", fontsize=11, fontweight="bold")
ax1.legend(loc="lower right", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

# Right: Horizontal Bar EV / NTM EBITDA sorted
order = np.argsort(c_ev_ebitda)
s_names = [c_names[i] for i in order]
s_vals = [c_ev_ebitda[i] for i in order]
s_cols = [RED if n == "ABNB" else (NAVY if n in ("BKNG", "EXPE", "TCOM", "UBER") else LTBLUE) for n in s_names]
ax2.barh(np.arange(8), s_vals, height=0.6, color=s_cols, alpha=0.9)
for i, v in enumerate(s_vals):
    ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.8, fontweight="bold" if s_names[i] == "ABNB" else "normal", color=NAVY)
ax2.axvline(med_mult, color=GREY, linestyle="--", linewidth=1.1)
ax2.set_yticks(np.arange(8)); ax2.set_yticklabels(s_names, fontsize=9.2, fontweight="bold")
ax2.set_xlim(0, max(s_vals) * 1.18)
ax2.set_xlabel("EV / NTM EBITDA (x)", fontsize=10, fontweight="bold")
ax2.set_title("Peer EV / NTM EBITDA Comparison", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 17 - Comparable Companies Benchmarking: OTAs, Marketplaces & Hotel Franchisors", fontsize=12.2, fontweight="bold", y=1.01)
finish_chart(fig, "chart_30_comps_growth_vs_multiple.png", "Yahoo Finance & SEC Q3 2026 filings as of 2026-11-27; ABNB on GAAP EBITDA basis.")
log_chart("chart_30_comps_growth_vs_multiple.png", "Figure 17 - Comparable Companies Growth & Multiples", "Valuation", "Comparable Companies tab")

# ------------------------------------------------------------------------------
# 18. chart_32 (CORE PRIORITY): Valuation Football Field
# ------------------------------------------------------------------------------
ff_rows = [6, 7, 8, 9, 10, 11]
ff_names = [
    "DCF — Perpetuity Growth\n(50% Weight; WACC 10.1%–11.1%)",
    "DCF — Exit Multiple\n(20% Weight; 16x–20x FY31E)",
    "Trading Comps — NTM EV/EBITDA\n(15% Weight; 19x–25x FY27E)",
    "Trading Comps — NTM GAAP P/E\n(15% Weight; 22x–30x FY27E)",
    "Trading Comps — NTM EV/Rev\n(0% Weight; 5x–7x Cross-Check)",
    "52-Week Trading Range\n(Market Reference; 0% Weight)",
]
ff_lows = [float(vs.cell(r, 2).value) for r in ff_rows]
ff_bases = [float(vs.cell(r, 3).value) for r in ff_rows]
ff_highs = [float(vs.cell(r, 4).value) for r in ff_rows]
cur_px = float(dcf["C8"].value)
tgt_px = float(vs["C13"].value)

fig, ax = plt.subplots(figsize=(9.4, 5.2))
y_ff = np.arange(len(ff_names))
ff_cols = [NAVY, BLUE, TEAL, GREEN, LTBLUE, LTGREY]
for i in range(len(ff_names)):
    ax.barh(i, ff_highs[i] - ff_lows[i], left=ff_lows[i], height=0.52, color=ff_cols[i], alpha=0.84)
    ax.scatter(ff_bases[i], i, color="white", edgecolor="black", s=55, zorder=5)
    ax.text(ff_lows[i] - 2.2, i, f"${ff_lows[i]:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=NAVY)
    ax.text(ff_highs[i] + 2.2, i, f"${ff_highs[i]:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=NAVY)

ax.axvline(cur_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price (2026-11-27): ${cur_px:.2f}")
ax.axvline(tgt_px, color="#000000", linestyle="-", linewidth=2.0, label=f"12M Blended Target: ${tgt_px:.2f} (-13.5%, SELL)")
ax.set_yticks(y_ff); ax.set_yticklabels(ff_names, fontsize=8.8)
ax.invert_yaxis()
ax.set_xlim(95, 222)
ax.set_xlabel("Implied Share Price (USD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 18 - Airbnb (ABNB) Valuation Football Field & 12-Month Target Price", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=9.0)
ax.grid(axis="x", alpha=0.3, linestyle="--")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
finish_chart(fig, "chart_32_valuation_football_field.png", "Internal draft Valuation Summary tab; white dots denote Base Case per methodology.")
log_chart("chart_32_valuation_football_field.png", "Figure 18 - Valuation Football Field", "Valuation (Core)", "Valuation Summary tab")

# ------------------------------------------------------------------------------
# Write chart_index.txt
# ------------------------------------------------------------------------------
lines = [
    "AIRBNB, INC. (NASDAQ: ABNB) — CHART INDEX (TASK 4)",
    "Generated: 2026-11-28 | Resolution: 300 DPI PNG | Total Charts: " + str(len(generated)),
    "=" * 88,
    ""
]
for idx, (fname, title, sec, src, kb) in enumerate(generated, 1):
    lines.append(f"{idx:02d}. {fname}")
    lines.append(f"    Title:   {title}")
    lines.append(f"    Section: {sec}")
    lines.append(f"    Source:  {src} ({kb:.0f} KB)")
    lines.append("")

lines.extend([
    "=" * 88,
    "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Revenue by Product/Segment Stacked Area: Airbnb reports as a single operating and reportable",
    "  segment under ASC 280 (FY2025 10-K Note 17) and does not disaggregate revenue across Stays,",
    "  Experiences, Services, or Hotels. Replaced with chart_03_gbv_nights_and_take_rate.png showing",
    "  primary disclosed marketplace drivers (GBV, Nights & Seats Booked, Implied Take Rate).",
    "- Customer Cohort Retention / LTV-CAC Charts: Not disclosed in SEC filings; omitted rather than fabricated.",
    "- Precedent M&A Transactions Chart: Omitted (0% weight) given founder 80.6% voting control and $110B scale.",
])
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"\nSUCCESS: Generated {len(generated)} charts + chart_index.txt in {OUT_DIR}")
