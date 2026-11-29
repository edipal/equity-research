#!/usr/bin/env python3
"""
Costco Wholesale Corporation (NASDAQ: COST) — Task 4 Chart Generation
Generates 18 publication-grade 300 DPI PNG charts directly from the audited
recalculated Excel model (COST_Financial_Model_2026-11-28.xlsx) and verified
market history CSVs, plus chart_index.txt.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

# Paths
MODEL_PATH = Path("research/companies/COST/models/COST_Financial_Model_2026-11-28.xlsx")
COST_CSV = Path("research/companies/COST/data/COST_history_5y.csv")
GSPC_CSV = Path("research/companies/COST/data/GSPC_history_5y.csv")
OUT_DIR = Path("research/companies/COST/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Theme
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
BLUE = "#2E75B6"
LIGHT_BLUE = "#7FA8D1"
TEAL = "#2A9D8F"
GOLD = "#D9A026"
CORAL = "#C0392B"
SLATE = "#595959"
LIGHT_GREY = "#D9D9D9"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_dcf = wb["DCF"]
ws_cp = wb["Comparable Companies"]
ws_vs = wb["Valuation Summary"]


def row_vals(ws, row, c_start=3, c_end=12):
    return [ws.cell(row, c).value for c in range(c_start, c_end + 1)]


YEARS = [ws_is.cell(4, c).value for c in range(3, 13)]
SHORT_YRS = [y.replace("FY20", "'") for y in YEARS]
HIST_N = 5

# Extract exact model arrays
tot_rev = np.array(row_vals(ws_is, 9)) / 1000.0        # $B
net_sales = np.array(row_vals(ws_is, 7)) / 1000.0      # $B
mem_fees = np.array(row_vals(ws_is, 8))                # $M
rev_g = [None] + [ws_is.cell(10, c).value * 100 for c in range(4, 13)]
merch_gm = np.array(row_vals(ws_is, 13)) * 100.0
tot_gp = np.array(row_vals(ws_is, 14)) / 1000.0
tot_gm = (tot_gp / tot_rev) * 100.0
sga_pct = np.array(row_vals(ws_is, 35)) * 100.0
ebit = np.array(row_vals(ws_is, 16))                   # $M
ebit_m = np.array(row_vals(ws_is, 17)) * 100.0
ebitda = np.array(row_vals(ws_is, 19)) / 1000.0        # $B
ebitda_m = np.array(row_vals(ws_is, 20)) * 100.0
dil_eps = np.array(row_vals(ws_is, 30))
cfo = np.array(row_vals(ws_cf, 18)) / 1000.0
capex = -np.array(row_vals(ws_cf, 21)) / 1000.0        # positive magnitude $B
lfcf = np.array(row_vals(ws_cf, 25)) / 1000.0
cash_sti = (np.array(row_vals(ws_bs, 7)) + np.array(row_vals(ws_bs, 8))) / 1000.0
gross_debt = np.array(row_vals(ws_bs, 47)) / 1000.0

cat_foods = np.array(row_vals(ws_rev, 21)) / 1000.0
cat_nonf = np.array(row_vals(ws_rev, 22)) / 1000.0
cat_fresh = np.array(row_vals(ws_rev, 23)) / 1000.0
cat_anc = np.array(row_vals(ws_rev, 24)) / 1000.0
cat_mem = mem_fees / 1000.0

geo_us = np.array(row_vals(ws_rev, 36)) / 1000.0
geo_can = np.array(row_vals(ws_rev, 37)) / 1000.0
geo_intl = np.array(row_vals(ws_rev, 38)) / 1000.0

wh_us = np.array(row_vals(ws_rev, 7))
wh_can = np.array(row_vals(ws_rev, 8))
wh_intl = np.array(row_vals(ws_rev, 9))
wh_tot = np.array(row_vals(ws_rev, 10))
sales_per_wh = np.array(row_vals(ws_rev, 11))

paid_mem = np.array(row_vals(ws_rev, 12))
exec_mem = np.array(row_vals(ws_rev, 13))
exec_pct = np.array(row_vals(ws_rev, 14)) * 100.0

CURR_PRICE = ws_dcf["C8"].value
TARGET_PRICE = ws_vs["C16"].value

index_entries = []


def finalize(fig, fname, title, source, chart_desc, fig_num):
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=7.5, style="italic", color=SLATE)
    plt.tight_layout(rect=[0, 0.035, 1, 0.96])
    out = OUT_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight")
    plt.close(fig)
    index_entries.append(f"Figure {fig_num:02d} | {fname} | {title} | {chart_desc} | Source: {source}")
    print(f"  Saved {fname}")


def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


# ---------------------------------------------------------------------------
# CHART 01: Stock Price Performance (24M vs S&P 500 + Target Price)
# ---------------------------------------------------------------------------
df_c = pd.read_csv(COST_CSV)
df_s = pd.read_csv(GSPC_CSV)
df_c["Date"] = pd.to_datetime(df_c["Date"], utc=True).dt.tz_convert(None)
df_s["Date"] = pd.to_datetime(df_s["Date"], utc=True).dt.tz_convert(None)
cutoff = df_c["Date"].max() - pd.Timedelta(days=730)
df_c = df_c[df_c["Date"] >= cutoff].copy()
df_s = df_s[df_s["Date"] >= cutoff].copy()
m = pd.merge(df_c[["Date", "Close"]], df_s[["Date", "Close"]], on="Date", suffixes=("_COST", "_SPX"))
m["SPX_rebased"] = m["Close_SPX"] / m["Close_SPX"].iloc[0] * m["Close_COST"].iloc[0]

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.plot(m["Date"], m["Close_COST"], color=NAVY, lw=2.2, label=f"COST Close (${CURR_PRICE:,.2f})")
ax.plot(m["Date"], m["SPX_rebased"], color=SLATE, lw=1.4, ls="--", alpha=0.85, label="S&P 500 (Rebased to COST)")
ax.axhline(TARGET_PRICE, color=CORAL, lw=1.6, ls=":", label=f"12M Target Price (${TARGET_PRICE:,.0f} | SELL)")
ax.fill_between(m["Date"], TARGET_PRICE, m["Close_COST"], where=(m["Close_COST"] >= TARGET_PRICE),
                color=CORAL, alpha=0.07)
ax.scatter([m["Date"].iloc[-1]], [CURR_PRICE], color=NAVY, s=40, zorder=5)
ax.annotate(f"${CURR_PRICE:,.2f}\n(Nov 27, 2026)", xy=(m["Date"].iloc[-1], CURR_PRICE),
            xytext=(-78, -28), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))
ax.set_title("Costco (COST) 2-Year Share Price Performance vs. S&P 500", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
clean_ax(ax)
finalize(fig, "chart_01_stock_price_performance.png", "COST 2-Year Stock Price Performance vs. S&P 500",
         "Yahoo Finance (yfinance) daily closes through Nov 27, 2026 (ex-$30 special dividend Nov 24); Internal Draft Model.",
         "Page 1 stock performance chart vs benchmark and $810 Target Price", 1)

# ---------------------------------------------------------------------------
# CHART 02: Total Consolidated Revenue & YoY Growth (FY22A-FY31E)
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
x = np.arange(len(YEARS))
colors = [NAVY] * 5 + [BLUE] * 5
bars = ax1.bar(x, tot_rev, color=colors, width=0.62, edgecolor="white", label="Total Revenue ($B)")
ax1.axvspan(4.5, 9.5, color="#F2F6FA", alpha=0.6, zorder=0)
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax1.text(2.0, max(tot_rev) * 1.07, "Historical Actuals", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.text(7.0, max(tot_rev) * 1.07, "Forecast [ASSUMPTION]", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
for xi, val in enumerate(tot_rev):
    ax1.text(xi, val + 6, f"${val:.0f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY if xi < 5 else BLUE)
ax2 = ax1.twinx()
ax2.plot(x[1:], rev_g[1:], color=CORAL, marker="o", lw=2.0, ms=5, label="YoY Revenue Growth (%)")
for xi in range(1, len(YEARS)):
    ax2.text(xi, rev_g[xi] + 0.55, f"{rev_g[xi]:.1f}%", ha="center", fontsize=7.5, color=CORAL, fontweight="bold")
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax1.set_ylabel("Total Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=CORAL)
ax1.set_ylim(0, max(tot_rev) * 1.18)
ax2.set_ylim(0, 15)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Costco Consolidated Revenue ($B) & YoY Growth Trajectory (FY22A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=8, frameon=True)
finalize(fig, "chart_02_revenue_and_growth.png", "Consolidated Revenue & YoY Growth (FY22A–FY31E)",
         "Costco FY2024 & FY2026 Form 10-Ks (filed Oct 7, 2026); Internal Draft Model [ASSUMPTION].",
         "Historical and projected revenue scale and deceleration curve", 2)

# ---------------------------------------------------------------------------
# CHART 03 (PRIORITY): Revenue by Merchandise Category & Membership Fees (Stacked Area)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.5))
ax.stackplot(
    x, cat_foods, cat_nonf, cat_fresh, cat_anc, cat_mem,
    labels=["Foods & Sundries", "Non-Foods", "Fresh Foods", "Ancillary & Other (Gas/Rx)", "Membership Fees"],
    colors=[NAVY, BLUE, TEAL, GOLD, CORAL], alpha=0.88
)
ax.axvline(4, color="white", ls="--", lw=1.4)
ax.text(4.08, 410, "Forecast →\n[ASSUMPTION]", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax.set_ylabel("Consolidated Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Disaggregated Revenue Mix by Category & Membership Fees (FY22A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8)
clean_ax(ax)
finalize(fig, "chart_03_revenue_by_product_stacked_area.png", "Disaggregated Revenue by Merchandise Category (Stacked Area)",
         "Costco FY2024 & FY2026 Form 10-Ks (Note 11); Internal Draft Model [ASSUMPTION].",
         "Core Priority Chart: Category mix across Foods, Non-Foods, Fresh, Ancillary & Fees", 3)

# ---------------------------------------------------------------------------
# CHART 04 (PRIORITY): Revenue by Geographic Segment (Stacked Bar)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.5))
ax.bar(x, geo_us, width=0.62, color=NAVY, label="United States (incl. PR)")
ax.bar(x, geo_can, width=0.62, bottom=geo_us, color=BLUE, label="Canada")
ax.bar(x, geo_intl, width=0.62, bottom=geo_us + geo_can, color=TEAL, label="Other International (12 Markets)")
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
for xi in range(len(YEARS)):
    intl_share = geo_intl[xi] / tot_rev[xi] * 100
    ax.text(xi, tot_rev[xi] + 5, f"${tot_rev[xi]:.0f}B\n({intl_share:.1f}% Int'l)", ha="center", va="bottom", fontsize=7.2, color=NAVY)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax.set_ylim(0, max(tot_rev) * 1.18)
ax.set_ylabel("Total Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Total Revenue by Geographic Reportable Segment (FY22A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", frameon=True, fontsize=8.5)
clean_ax(ax)
finalize(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geographic Segment (Stacked Bar)",
         "Costco FY2024 & FY2026 Form 10-Ks (Note 11); Internal Draft Model [ASSUMPTION].",
         "Core Priority Chart: U.S., Canada, and Other International expansion", 4)

# ---------------------------------------------------------------------------
# CHART 05: Membership Fee Annuity vs. Share of Consolidated Operating Income
# ---------------------------------------------------------------------------
fee_share_ebit = (mem_fees / ebit) * 100.0
fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
ax1.bar(x, mem_fees / 1000.0, width=0.58, color=[NAVY]*5 + [TEAL]*5, label="Membership Fee Revenue ($B)")
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
for xi, v in enumerate(mem_fees / 1000.0):
    ax1.text(xi, v + 0.15, f"${v:.2f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY if xi < 5 else TEAL)
ax2 = ax1.twinx()
ax2.plot(x, fee_share_ebit, color=GOLD, marker="s", lw=2.2, ms=5.5, label="Membership Fees % of Operating Income")
for xi, v in enumerate(fee_share_ebit):
    ax2.text(xi, v + 1.5, f"{v:.1f}%", ha="center", fontsize=7.5, color="#8C6200", fontweight="bold")
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax1.set_ylim(0, 11.0)
ax2.set_ylim(30, 70)
ax1.set_ylabel("Membership Fee Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("% of Consolidated EBIT", fontsize=9.5, fontweight="bold", color="#8C6200")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Membership Fee Annuity ($B) & Share of Consolidated Operating Income", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
finalize(fig, "chart_05_membership_fee_profit_anchor.png", "Membership Fee Revenue & % of Operating Income",
         "Costco FY2024 & FY2026 Form 10-Ks; Internal Draft Model [ASSUMPTION].",
         "Illustrates quasi-subscription earnings anchor (~50% of EBIT)", 5)

# ---------------------------------------------------------------------------
# CHART 06: Global Warehouse Fleet Expansion & Sales Density ($M/Club)
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
ax1.bar(x, wh_us, width=0.6, color=NAVY, label="U.S. & PR Clubs")
ax1.bar(x, wh_can, width=0.6, bottom=wh_us, color=BLUE, label="Canada Clubs")
ax1.bar(x, wh_intl, width=0.6, bottom=wh_us + wh_can, color=TEAL, label="Other Int'l Clubs")
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
for xi, t in enumerate(wh_tot):
    ax1.text(xi, t + 14, f"{int(t)}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x, sales_per_wh, color=CORAL, marker="o", lw=2.0, label="Avg Net Sales / Warehouse ($M)")
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax1.set_ylim(0, 1260)
ax2.set_ylim(220, 440)
ax1.set_ylabel("Ending Warehouses (Count)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Avg Net Sales / Warehouse ($M)", fontsize=9.5, fontweight="bold", color=CORAL)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax1.set_title("Global Warehouse Fleet Expansion & Average Sales Density (FY22A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=7.8, ncol=2)
finalize(fig, "chart_06_warehouse_expansion_footprint.png", "Global Warehouse Count & Sales per Warehouse",
         "Costco FY2024 & FY2026 Form 10-Ks (Item 2); Q4 FY26 Call FY27E guide (28 net); Internal Draft Model [ASSUMPTION].",
         "Unit expansion path toward 1,087 clubs and $389M/club density by FY31E", 6)

# ---------------------------------------------------------------------------
# CHART 07: Paid Members, Executive Members & Executive Penetration
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
w = 0.36
ax1.bar(x - w/2, paid_mem, width=w, color=NAVY, label="Total Paid Members (M)")
ax1.bar(x + w/2, exec_mem, width=w, color=TEAL, label="Executive Members (M)")
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax2 = ax1.twinx()
ax2.plot(x, exec_pct, color=GOLD, marker="D", lw=2.2, ms=5, label="Executive Penetration (%)")
for xi, p in enumerate(exec_pct):
    ax2.text(xi, p + 1.0, f"{p:.1f}%", ha="center", fontsize=7.5, color="#8C6200", fontweight="bold")
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax1.set_ylim(0, 125)
ax2.set_ylim(38, 64)
ax1.set_ylabel("Members (Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Executive Penetration (%)", fontsize=9.5, fontweight="bold", color="#8C6200")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Paid Member Base & Executive Tier Penetration Flywheel (FY22A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
finalize(fig, "chart_07_member_and_executive_growth.png", "Paid Members vs. Executive Penetration",
         "Costco FY2024 & FY2026 Form 10-Ks (Item 1); Internal Draft Model [ASSUMPTION].",
         "Executive tier crossed 50.3% of paid members and 75.2% of net sales in FY26", 7)

# ---------------------------------------------------------------------------
# CHART 08: FY2026A Geographic Segment Revenue Share vs. Operating Margin
# ---------------------------------------------------------------------------
segs = ["United States\n(647 Clubs)", "Canada\n(115 Clubs)", "Other International\n(177 Clubs)"]
seg_rev = [219.823, 40.561, 42.770]
seg_om = [7647/219823*100, 2107/40561*100, 1931/42770*100]
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 3.9))
ax1.bar(segs, seg_rev, color=[NAVY, BLUE, TEAL], width=0.55)
for i, v in enumerate(seg_rev):
    ax1.text(i, v + 5, f"${v:.1f}B\n({v/303.154*100:.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 265)
ax1.set_ylabel("FY2026A Revenue ($B)", fontsize=9, fontweight="bold")
ax1.set_title("FY2026A Revenue by Segment", fontsize=10.5, fontweight="bold", color=NAVY)
clean_ax(ax1)

ax2.bar(segs, seg_om, color=[NAVY, BLUE, TEAL], width=0.55)
ax2.axhline(3.85, color=CORAL, ls="--", lw=1.4, label="Consolidated Avg (3.85%)")
for i, v in enumerate(seg_om):
    ax2.text(i, v + 0.14, f"{v:.2f}%", ha="center", fontsize=9, fontweight="bold", color=NAVY)
ax2.set_ylim(0, 6.4)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax2.set_ylabel("FY2026A Operating Margin (%)", fontsize=9, fontweight="bold")
ax2.set_title("FY2026A Segment Operating Margin", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=8)
clean_ax(ax2)
fig.suptitle("International Segments Deliver Superior Profitability vs. Domestic Base (FY2026A)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
finalize(fig, "chart_08_segment_margin_comparison.png", "FY2026A Segment Revenue vs. Operating Margin",
         "Costco FY2026 Form 10-K (Note 11 — Segment Reporting, filed Oct 7, 2026).",
         "Highlights Canada (5.19%) and Other Int'l (4.51%) margin premium over U.S. (3.48%)", 8)

# ---------------------------------------------------------------------------
# CHART 09: Warehouse Real Estate Ownership Mix (FY2026A)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(7.6, 4.1))
labels_re = ["Own Land & Building\n(755 Clubs)", "Own Building / Land Lease\n(136 Clubs)", "Lease Land & Building\n(48 Clubs)"]
vals_re = [755, 136, 48]
wedges, texts, autotexts = ax.pie(
    vals_re, labels=labels_re, autopct="%1.1f%%", startangle=140,
    colors=[NAVY, TEAL, LIGHT_GREY], pctdistance=0.75,
    wedgeprops=dict(width=0.45, edgecolor="white", linewidth=2)
)
for t in autotexts:
    t.set_fontsize(9)
    t.set_fontweight("bold")
    t.set_color("white")
autotexts[-1].set_color(NAVY)
ax.text(0, 0, "939 Clubs\n94.9% Owned\nBuildings", ha="center", va="center", fontsize=11, fontweight="bold", color=NAVY)
ax.set_title("Costco Global Real Estate Fortress — Warehouse Ownership Mix (Aug 30, 2026)", fontsize=11.5, fontweight="bold", color=NAVY, pad=8)
finalize(fig, "chart_09_real_estate_ownership_mix.png", "Warehouse Real Estate Ownership Structure (FY2026A)",
         "Costco FY2026 Form 10-K (Item 2 — Properties, filed Oct 7, 2026).",
         "94.9% owned buildings insulate Costco from long-term retail rent inflation", 9)

# ---------------------------------------------------------------------------
# CHART 10: Margin Architecture (Total GM, Merch GM, SG&A %, GAAP EBIT %)
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.6, 4.1))
ax1.plot(x, tot_gm, color=NAVY, marker="o", lw=2.2, label="Total Gross Margin (incl. Fees)")
ax1.plot(x, merch_gm, color=BLUE, marker="s", lw=2.0, label="Merchandise Gross Margin")
ax1.plot(x, sga_pct, color=CORAL, marker="^", lw=2.0, ls="--", label="SG&A (% of Total Rev)")
ax1.axvline(4.5, color=SLATE, ls=":", lw=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS, fontsize=7.5, rotation=30)
ax1.set_ylim(7.5, 14.5)
ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax1.set_title("Gross Margin vs. SG&A Discipline", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.legend(loc="lower left", fontsize=7.5)
clean_ax(ax1)

ax2.plot(x, ebitda_m, color=TEAL, marker="o", lw=2.2, label="GAAP EBITDA Margin (%)")
ax2.plot(x, ebit_m, color=NAVY, marker="s", lw=2.2, label="GAAP Operating Margin (%)")
ax2.axvline(4.5, color=SLATE, ls=":", lw=1.0)
for xi in [0, 4, 9]:
    ax2.annotate(f"{ebit_m[xi]:.2f}%", (xi, ebit_m[xi]), textcoords="offset points", xytext=(0, -13), ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.annotate(f"{ebitda_m[xi]:.2f}%", (xi, ebitda_m[xi]), textcoords="offset points", xytext=(0, 7), ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax2.set_xticks(x)
ax2.set_xticklabels(SHORT_YRS, fontsize=7.5, rotation=30)
ax2.set_ylim(2.5, 6.2)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax2.set_title("Operating & EBITDA Margin Expansion", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=7.8)
clean_ax(ax2)
fig.suptitle("Scale Economies Shared: Disciplined Gross Margin Cap & Steady EBIT Expansion", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
finalize(fig, "chart_10_gross_and_operating_margins.png", "Gross, SG&A, EBIT & EBITDA Margins (FY22A–FY31E)",
         "Costco FY2024 & FY2026 Form 10-Ks; Internal Draft Model [ASSUMPTION].",
         "Shows +47 bps projected EBIT margin expansion to 4.33% by FY31E", 10)

# ---------------------------------------------------------------------------
# CHART 11: GAAP EBITDA ($B) & Diluted EPS ($) Trajectory
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
ax1.bar(x, ebitda, width=0.58, color=[NAVY]*5 + [BLUE]*5, label="GAAP EBITDA ($B; SBC Expensed)")
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
for xi, v in enumerate(ebitda):
    ax1.text(xi, v + 0.4, f"${v:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY if xi < 5 else BLUE)
ax2 = ax1.twinx()
ax2.plot(x, dil_eps, color=CORAL, marker="o", lw=2.2, ms=5.5, label="GAAP Diluted EPS ($)")
for xi in [0, 4, 5, 9]:
    ax2.text(xi, dil_eps[xi] + 1.1, f"${dil_eps[xi]:.2f}", ha="center", fontsize=8, fontweight="bold", color=CORAL)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax1.set_ylim(0, 27.5)
ax2.set_ylim(0, 40)
ax1.set_ylabel("GAAP EBITDA ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Diluted EPS (USD)", fontsize=9.5, fontweight="bold", color=CORAL)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("GAAP EBITDA ($B) & Diluted EPS ($) Compounding Path (FY22A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
finalize(fig, "chart_11_ebitda_and_eps_trajectory.png", "GAAP EBITDA & Diluted EPS Trajectory (FY22A–FY31E)",
         "Costco FY2024 & FY2026 Form 10-Ks; Internal Draft Model [ASSUMPTION].",
         "GAAP EPS compounds from $20.76 (FY26A) to $33.00 (FY31E, +9.7% CAGR)", 11)

# ---------------------------------------------------------------------------
# CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow ($B)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.4))
w = 0.27
ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
ax.bar(x, capex, width=w, color=CORAL, label="Capital Expenditures (CapEx)")
ax.bar(x + w, lfcf, width=w, color=TEAL, label="Levered Free Cash Flow (CFO - CapEx)")
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
for xi in [4, 5, 9]:
    ax.text(xi + w, lfcf[xi] + 0.4, f"${lfcf[xi]:.1f}B", ha="center", fontsize=7.5, fontweight="bold", color=TEAL)
ax.annotate("FY27E CapEx\nstep-up ~$7.5B", xy=(5, capex[5]), xytext=(4.8, 12.0),
            fontsize=8, color=CORAL, fontweight="bold", arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.0))
ax.set_xticks(x)
ax.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax.set_ylim(0, 26)
ax.set_ylabel("USD ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Cash Flow Generation vs. Owned-Warehouse CapEx Cycle (FY22A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2)
clean_ax(ax)
finalize(fig, "chart_12_fcf_and_capex_profile.png", "CFO, CapEx & Levered Free Cash Flow (FY22A–FY31E)",
         "Costco FY2024 & FY2026 Form 10-Ks; Q4 FY26 Call CapEx Guide; Internal Draft Model [ASSUMPTION].",
         "Captures FY27E $7.5B CapEx step-up and FCF scaling to $13.7B by FY31E", 12)

# ---------------------------------------------------------------------------
# CHART 13: Balance Sheet Fortress — Cash & ST Inv vs. Gross Debt & Special Divs
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.2, 4.3))
w = 0.36
ax.bar(x - w/2, cash_sti, width=w, color=TEAL, label="Cash & Short-Term Investments ($B)")
ax.bar(x + w/2, gross_debt, width=w, color=NAVY, label="Total Gross Debt incl. Fin. Leases ($B)")
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax.annotate("$15/sh Special Div\n(~$6.7B paid Jan '24)", xy=(2 - w/2, cash_sti[2]), xytext=(1.0, 23.0),
            fontsize=7.8, color=CORAL, fontweight="bold", arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.0))
ax.annotate("$30/sh Special Div\n(~$13.3B paid Dec '26)", xy=(5 - w/2, cash_sti[5]), xytext=(4.8, 25.0),
            fontsize=8.0, color=CORAL, fontweight="bold", arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.1))
ax.set_xticks(x)
ax.set_xticklabels(SHORT_YRS, fontsize=8.5)
ax.set_ylim(0, 39)
ax.set_ylabel("USD ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Net-Cash Balance Sheet & Special Dividend Capital Returns (FY22A–FY31E)", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2)
clean_ax(ax)
finalize(fig, "chart_13_cash_and_capital_returns.png", "Cash & ST Investments vs. Gross Debt & Special Dividends",
         "Costco FY2024 & FY2026 Form 10-Ks; Form 8-K (Nov 10, 2026); Internal Draft Model [ASSUMPTION].",
         "Visualizes Dec 4, 2026 $13.3B special dividend drawdown and subsequent cash rebuild", 13)

# ---------------------------------------------------------------------------
# CHART 14: Bear / Base / Bull Scenario Comparison Dashboard
# ---------------------------------------------------------------------------
sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
sc_rev31 = [ws_sc.cell(r, 4).value / 1000.0 for r in (67, 68, 69)]
sc_ebitda31 = [ws_sc.cell(r, 6).value / 1000.0 for r in (67, 68, 69)]
sc_price = [ws_vs.cell(r, 6).value for r in (25, 26, 27)]

fig, axes = plt.subplots(1, 3, figsize=(8.8, 3.9))
cols_sc = [CORAL, NAVY, TEAL]
for ax, vals, title, fmt_s, yl in [
    (axes[0], sc_rev31, "FY2031E Revenue ($B)", "${:.0f}B", (0, 560)),
    (axes[1], sc_ebitda31, "FY2031E EBITDA ($B)", "${:.1f}B", (0, 33)),
    (axes[2], sc_price, "Implied 12M Target ($)", "${:,.0f}", (0, 1300)),
]:
    ax.bar(sc_names, vals, color=cols_sc, width=0.55)
    for i, v in enumerate(vals):
        ax.text(i, v + yl[1]*0.025, fmt_s.format(v), ha="center", fontsize=8.5, fontweight="bold", color=cols_sc[i])
    ax.set_ylim(*yl)
    ax.set_title(title, fontsize=10, fontweight="bold", color=NAVY)
    ax.tick_params(axis="x", labelsize=8)
    clean_ax(ax)
axes[2].axhline(CURR_PRICE, color=SLATE, ls="--", lw=1.3, label=f"Current ${CURR_PRICE:,.0f}")
axes[2].legend(loc="upper left", fontsize=7.5)
fig.suptitle("Bear / Base / Bull Scenario Output Comparison [ASSUMPTION]", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
finalize(fig, "chart_14_scenario_comparison_bear_base_bull.png", "Bear / Base / Bull 5-Year Scenario Comparison",
         "Internal Draft Model (COST_Financial_Model_2026-11-28.xlsx, Scenarios & Valuation Summary tabs) [ASSUMPTION].",
         "Even Bull Case ($993) sits -9.6% below current $1,097.81 share price", 14)

# ---------------------------------------------------------------------------
# CHART 18: Peer Valuation Scatter — EV/LTM EBITDA vs. Operating Margin
# ---------------------------------------------------------------------------
p_tk, p_ev_eb, p_om, p_fpe = [], [], [], []
for r in range(6, 15):
    p_tk.append(ws_cp.cell(r, 2).value)
    p_ev_eb.append(ws_cp.cell(r, 13).value)
    p_om.append(ws_cp.cell(r, 11).value * 100.0)
    p_fpe.append(ws_cp.cell(r, 14).value)

fig, ax = plt.subplots(figsize=(8.2, 4.4))
for i in range(len(p_tk)):
    is_cost = (p_tk[i] == "COST")
    ax.scatter(p_om[i], p_ev_eb[i], s=160 if is_cost else 85,
               color=CORAL if is_cost else (TEAL if p_tk[i] in ("WMT", "BJ", "PSMT") else BLUE),
               edgecolor="black" if is_cost else "white", lw=1.4 if is_cost else 0.8, zorder=5 if is_cost else 3)
    dx, dy = (6, -4) if p_tk[i] not in ("BJ", "KR") else (6, 4)
    ax.annotate(f"{p_tk[i]} ({p_ev_eb[i]:.1f}x)", (p_om[i], p_ev_eb[i]),
                xytext=(dx, dy), textcoords="offset points",
                fontsize=8.5, fontweight="bold" if is_cost else "normal", color=CORAL if is_cost else NAVY)
med_eveb = ws_cp["M19"].value
ax.axhline(med_eveb, color=SLATE, ls="--", lw=1.2, label=f"Peer Median EV/EBITDA ({med_eveb:.1f}x)")
ax.set_xlabel("LTM Operating Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
ax.set_xlim(1.5, 15.0)
ax.set_ylim(4, 39)
ax.set_title("Peer Valuation Positioning: EV/EBITDA vs. Operating Margin (Nov 27, 2026)", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="upper right", fontsize=8.5)
clean_ax(ax)
finalize(fig, "chart_18_peer_ev_ebitda_vs_margin.png", "Peer Valuation Scatter: EV/EBITDA vs. Operating Margin",
         "Yahoo Finance (yfinance) Nov 27, 2026; COST FY2026 Form 10-K & Internal Draft Model.",
         "Illustrates Costco's extreme 34.0x EV/EBITDA outlier positioning vs. peers", 15)

# ---------------------------------------------------------------------------
# CHART 19: Peer Multiples Comparison Bar Chart (EV/EBITDA & Forward P/E)
# ---------------------------------------------------------------------------
order = np.argsort(p_fpe)[::-1]
tk_ord = [p_tk[i] for i in order]
fpe_ord = [p_fpe[i] for i in order]
eveb_ord = [p_ev_eb[i] for i in order]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
c_bars = [CORAL if t == "COST" else (TEAL if t in ("WMT", "BJ", "PSMT") else NAVY) for t in tk_ord]
y_pos = np.arange(len(tk_ord))
ax1.barh(y_pos, fpe_ord, color=c_bars, height=0.62)
ax1.invert_yaxis()
ax1.axvline(ws_cp["N19"].value, color=SLATE, ls="--", lw=1.2, label=f"Median ({ws_cp['N19'].value:.1f}x)")
for i, v in enumerate(fpe_ord):
    ax1.text(v + 0.8, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if tk_ord[i] == "COST" else "normal")
ax1.set_yticks(y_pos)
ax1.set_yticklabels(tk_ord, fontsize=8.5, fontweight="bold")
ax1.set_xlim(0, 58)
ax1.set_title("Forward P/E Multiple (x)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.legend(loc="lower right", fontsize=7.8)
clean_ax(ax1)

ax2.barh(y_pos, eveb_ord, color=c_bars, height=0.62)
ax2.invert_yaxis()
ax2.axvline(ws_cp["M19"].value, color=SLATE, ls="--", lw=1.2, label=f"Median ({ws_cp['M19'].value:.1f}x)")
for i, v in enumerate(eveb_ord):
    ax2.text(v + 0.6, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if tk_ord[i] == "COST" else "normal")
ax2.set_yticks(y_pos)
ax2.set_yticklabels(tk_ord, fontsize=8.5, fontweight="bold")
ax2.set_xlim(0, 41)
ax2.set_title("EV / LTM EBITDA Multiple (x)", fontsize=10.5, fontweight="bold", color=NAVY)
ax2.legend(loc="lower right", fontsize=7.8)
clean_ax(ax2)
fig.suptitle("Comparable Company Trading Multiples: Costco vs. Retail & Club Peers", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
finalize(fig, "chart_19_peer_multiples_benchmark.png", "Peer Multiples Benchmark: Forward P/E & EV/EBITDA",
         "Yahoo Finance (yfinance) Nov 27, 2026; Internal Draft Model (COST Forward P/E = FY27E EPS $22.09).",
         "Highlights 136% EV/EBITDA and 159% Forward P/E premium vs. peer medians", 16)

# ---------------------------------------------------------------------------
# CHART 28 (PRIORITY): DCF Sensitivity 5x5 Dual Heatmaps (Float formatting!)
# ---------------------------------------------------------------------------
wacc_lbls = [f"{ws_dcf.cell(r, 2).value*100:.2f}%" for r in range(81, 86)]
g_lbls = [f"{ws_dcf.cell(80, c).value*100:.2f}%" for c in range(3, 8)]
m_lbls = [f"{ws_dcf.cell(90, c).value:.1f}x" for c in range(3, 8)]

mat_perp = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(81, 86)])
mat_exit = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(91, 96)])

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.3))
sns.heatmap(mat_perp, annot=True, fmt=".2f", cmap="Blues", xticklabels=g_lbls, yticklabels=wacc_lbls,
            cbar=False, linewidths=0.8, linecolor="white", annot_kws={"size": 8.2}, ax=ax1)
# Add '$' prefix on annotations & highlight center cell
for txt in ax1.texts:
    txt.set_text(f"${txt.get_text()}")
ax1.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=CORAL, lw=2.4))
ax1.set_title("Perpetuity Growth DCF ($/sh)\nWACC vs. Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_xlabel("Terminal Growth Rate (g)", fontsize=9, fontweight="bold")
ax1.set_ylabel("WACC (%)", fontsize=9, fontweight="bold")

sns.heatmap(mat_exit, annot=True, fmt=".2f", cmap="RdYlGn", center=CURR_PRICE, vmin=750, vmax=1200,
            xticklabels=m_lbls, yticklabels=wacc_lbls, cbar=False, linewidths=0.8, linecolor="white",
            annot_kws={"size": 8.2}, ax=ax2)
for txt in ax2.texts:
    txt.set_text(f"${txt.get_text()}")
ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.4))
ax2.set_title("Exit Multiple DCF ($/sh)\nWACC vs. FY31E Exit EV/EBITDA", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_xlabel("FY2031E Exit EV/EBITDA Multiple", fontsize=9, fontweight="bold")
ax2.set_ylabel("")
fig.suptitle(f"DCF Sensitivity Analysis (Center Box = Base Case | Current Price: ${CURR_PRICE:,.2f})", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
finalize(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 2-Way 5x5 Heatmaps (Perpetuity & Exit Multiple)",
         "Internal Draft Model (COST_Financial_Model_2026-11-28.xlsx, DCF tab live SUMPRODUCT grids).",
         "Core Priority Chart: Float-formatted sensitivity matrices centered on Base WACC 9.11%", 17)

# ---------------------------------------------------------------------------
# CHART 32 (PRIORITY): Valuation Football Field
# ---------------------------------------------------------------------------
ff_rows = [
    ("DCF — Perpetuity Growth\n(9.11% WACC, 3.0%–3.5% g) [20%]",   ws_vs["B6"].value,  ws_vs["C6"].value,  ws_vs["D6"].value,  BLUE),
    ("DCF — Exit EV/EBITDA Multiple\n(24x–28x FY31E EBITDA) [40%]", ws_vs["B7"].value,  ws_vs["C7"].value,  ws_vs["D7"].value,  NAVY),
    ("Comps — Quality-Adj. EV/EBITDA\n(24.0x–29.0x FY27E) [20%]",   ws_vs["B8"].value,  ws_vs["C8"].value,  ws_vs["D8"].value,  TEAL),
    ("Comps — Quality-Adj. NTM P/E\n(34.0x–42.0x FY27E) [20%]",     ws_vs["B9"].value,  ws_vs["C9"].value,  ws_vs["D9"].value,  "#3B8EA5"),
    ("Cross-Check: Unadjusted Peers\n(14.4x–23.2x EV/EBITDA) [0%]", ws_vs["B10"].value, ws_vs["C10"].value, ws_vs["D10"].value, SLATE),
    ("Reference: 52-Week Range\n(Nov 2025 – Nov 2026) [0%]",        ws_vs["B11"].value, ws_vs["C11"].value, ws_vs["D11"].value, LIGHT_GREY),
]
fig, ax = plt.subplots(figsize=(8.6, 4.7))
y_ff = np.arange(len(ff_rows))
for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor="white")
    ax.scatter([mid], [i], color="white", edgecolor="black", s=45, zorder=5)
    ax.text(lo - 12, i, f"${lo:,.0f}", va="center", ha="right", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(hi + 12, i, f"${hi:,.0f}", va="center", ha="left", fontsize=8, fontweight="bold", color=NAVY)

ax.axvline(CURR_PRICE, color=CORAL, ls="--", lw=2.0, label=f"Current Price: ${CURR_PRICE:,.2f} (Nov 27, 2026)")
ax.axvline(TARGET_PRICE, color=GOLD, ls="-", lw=2.2, label=f"Blended 12M Target: ${TARGET_PRICE:,.0f} (-26.2% | SELL)")
ax.invert_yaxis()
ax.set_yticks(y_ff)
ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.2, fontweight="bold")
ax.set_xlim(250, 1260)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Share Price (USD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_title("Costco Wholesale (COST) — Valuation Football Field Summary", fontsize=12, fontweight="bold", color=NAVY, pad=10)
ax.legend(loc="lower left", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.5)
clean_ax(ax)
finalize(fig, "chart_32_valuation_football_field.png", "Valuation Football Field (Multi-Methodology Summary)",
         "Internal Draft Model (COST_Financial_Model_2026-11-28.xlsx, Valuation Summary tab); Yahoo Finance Nov 27, 2026.",
         "Core Priority Chart: Multi-methodology range vs $1,097.81 current price and $810 Target", 18)

# ---------------------------------------------------------------------------
# WRITE chart_index.txt
# ---------------------------------------------------------------------------
index_path = OUT_DIR / "chart_index.txt"
header = [
    "COSTCO WHOLESALE CORPORATION (NASDAQ: COST) — CHART INDEX",
    "Generated: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — INTERNAL ANALYST REVIEW ONLY",
    f"Total Charts Generated: {len(index_entries)}",
    "",
    "Disclosure-Driven Omissions (per No-Fabrication Rule):",
    "- Customer cohort / LTV-CAC retention curve: Costco discloses trailing U.S./Canada (92.3%) and worldwide (89.8%) renewal rates but does not disclose vintage-cohort retention curves or CAC in Form 10-K.",
    "- Precedent M&A transactions multiples chart: Omitted (0% weight) given $489B standalone mega-cap scale and absence of comparable warehouse-club M&A transactions.",
    "- Private funding rounds / cap table chart: N/A (public company since 1985 IPO).",
    "",
    "Chart Manifest:",
    "-" * 110,
]
index_path.write_text("\n".join(header + index_entries) + "\n", encoding="utf-8")
print(f"\nGenerated {len(index_entries)} charts and wrote {index_path}")
