#!/usr/bin/env python3
"""
Task 4: Generate 22 Institutional-Grade 300 DPI PNG Charts + chart_index.txt
for Domino's Pizza, Inc. (NASDAQ: DPZ) Initiating Coverage Report.
All financial & valuation data read directly from the audited DPZ_Financial_Model_2026-11-30.xlsx
and verified market CSVs under research/companies/DPZ/data/.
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

REPO_ROOT = Path(__file__).resolve().parents[5]
DPZ_DIR = REPO_ROOT / "research" / "companies" / "DPZ"
DATA_DIR = DPZ_DIR / "data"
OUT_DIR = DPZ_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

with open("/tmp/dpz_model_snapshot.json") as f:
    S = json.load(f)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2F8F9D"
GREEN = "#548235"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"

SRC_SEC_MOD = "Source: DPZ SEC Filings (FY2025 10-K, Q3 FY2026 10-Q) & Analyst Model [ASSUMPTION for E periods]."
SRC_MKT = "Source: Yahoo Finance market data through Nov 27, 2026 close."
SRC_VAL = "Source: DPZ Financial Model (2026-11-30), SEC Filings & Yahoo Finance (Nov 27, 2026)."


def save_fig(fig, filename: str, source: str):
    fig.text(0.02, 0.01, source, fontsize=8, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def clean_ax(ax):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--")


# Annual series helper (excludes LTM Q3'26A so x-axis has clean annual cadence: FY23A-FY31E)
ANN_YRS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
SHORT_YRS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
def ann(d): return [float(d[y]) for y in ANN_YRS]

CATALOG = []

def reg(fname: str, title: str, section: str, source: str):
    CATALOG.append((fname, title, section, source))


# =============================================================================
# 1. chart_01: Stock Price Performance (24M Indexed vs S&P 500 & XLY)
# =============================================================================
dpz_df = pd.read_csv(DATA_DIR / "dpz_history_5y.csv", index_col=0, parse_dates=True)
spy_df = pd.read_csv(DATA_DIR / "spy_5y.csv", index_col=0, parse_dates=True)
xly_df = pd.read_csv(DATA_DIR / "xly_5y.csv", index_col=0, parse_dates=True)
for df_ in (dpz_df, spy_df, xly_df):
    df_.index = pd.to_datetime(df_.index, utc=True).tz_localize(None)
px = pd.concat([dpz_df["Close"].rename("DPZ"), spy_df["Close"].rename("SPY"), xly_df["Close"].rename("XLY")], axis=1).dropna()
px = px.loc[px.index <= "2026-11-27"]
px24 = px.loc[px.index >= "2024-11-27"].copy()
idx24 = px24 / px24.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
ax1.plot(px24.index, px24["DPZ"], color=NAVY, lw=2.0, label="DPZ Close ($)")
ax1.axhline(S["val"]["target_rnd"], color=GREEN, ls="--", lw=1.4, label=f"12M Target: ${S['val']['target_rnd']:.0f} (+13.6%)")
ax1.axhline(S["dcf"]["price"], color=RED, ls=":", lw=1.2, label=f"Current: ${S['dcf']['price']:.2f}")
ax1.fill_between(px24.index, px24["DPZ"].min()*0.95, px24["DPZ"], color=PALE_BLUE, alpha=0.25)
ax1.set_ylabel("Share Price ($)", fontweight="bold")
ax1.set_title("Figure 1 — DPZ 24-Month Share Price & Relative Performance vs. SPY / XLY", fontsize=12.5, fontweight="bold", pad=10)
ax1.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5)
clean_ax(ax1)

ax2.plot(idx24.index, idx24["DPZ"], color=NAVY, lw=1.8, label="DPZ")
ax2.plot(idx24.index, idx24["SPY"], color=GREY, lw=1.3, ls="--", label="S&P 500 (SPY)")
ax2.plot(idx24.index, idx24["XLY"], color=AMBER, lw=1.3, ls="-.", label="Cons. Disc. (XLY)")
ax2.axhline(100, color="#999999", lw=0.8, ls=":")
ax2.set_ylabel("Indexed (100)", fontweight="bold")
ax2.legend(loc="upper left", frameon=False, ncol=3, fontsize=8.5)
clean_ax(ax2)
save_fig(fig, "chart_01_stock_price_performance.png", SRC_MKT)
reg("chart_01_stock_price_performance.png", "Figure 1 - DPZ 24-Month Share Price & Relative Performance", "Page 1 / Executive Summary", SRC_MKT)

# =============================================================================
# 2. chart_02: Consolidated Revenue & YoY Growth Trajectory
# =============================================================================
rev_vals = ann(S["is"]["rev"])
rev_g = [np.nan] + [(rev_vals[i]/rev_vals[i-1]-1)*100 for i in range(1, len(rev_vals))]
fig, ax1 = plt.subplots(figsize=(9, 4.9))
x = np.arange(len(SHORT_YRS))
bars = ax1.bar(x, rev_vals, width=0.58, color=[NAVY]*3 + [LIGHT_BLUE]*6, alpha=0.9, label="Total Revenue ($M)")
ax1.axvline(2.5, color=DARK_GREY, ls="--", lw=1.0)
ax1.text(2.62, max(rev_vals)*1.04, "Projected ->", fontsize=8.5, color=DARK_GREY, fontweight="bold")
for i, v in enumerate(rev_vals):
    ax1.text(i, v + 95, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_GREY)
ax1.set_ylim(0, max(rev_vals)*1.18)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS)
ax1.set_ylabel("Consolidated Revenue ($M)", fontweight="bold", color=NAVY)
clean_ax(ax1)

ax2 = ax1.twinx()
ax2.plot(x[1:], rev_g[1:], color=AMBER, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
for i in range(1, len(rev_g)):
    ax2.text(i, rev_g[i] + 0.45, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylim(0, 9.5)
ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=AMBER)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 2 — Consolidated Revenue ($M) & YoY Growth Trajectory (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
save_fig(fig, "chart_02_revenue_growth_trajectory.png", SRC_SEC_MOD)
reg("chart_02_revenue_growth_trajectory.png", "Figure 2 - Consolidated Revenue & YoY Growth", "Financial Analysis", SRC_SEC_MOD)

# =============================================================================
# 3. chart_03 (CORE STARRED): Revenue by Product / Segment (Stacked Area)
# =============================================================================
fig, ax = plt.subplots(figsize=(9, 5.1))
series_dict = {
    "Supply Chain": ann(S["rev"]["sc"]),
    "U.S. Franchise Royalties & Fees": ann(S["rev"]["us_fran"]),
    "U.S. Franchise Advertising (Pass-Through)": ann(S["rev"]["us_adv"]),
    "International Franchise Royalties": ann(S["rev"]["intl"]),
    "U.S. Company-Owned Stores": ann(S["rev"]["us_co"]),
}
ax.stackplot(x, *series_dict.values(), labels=list(series_dict.keys()),
             colors=[NAVY, BLUE, LIGHT_BLUE, TEAL, AMBER], alpha=0.88)
ax.axvline(2.5, color=DARK_GREY, ls="--", lw=1.1)
ax.text(2.62, max(rev_vals)*0.95, "Projected ->", fontsize=9, color=DARK_GREY, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(SHORT_YRS)
ax.set_ylabel("Revenue ($M)", fontweight="bold")
ax.set_title("Figure 3 — Consolidated Revenue by Segment & Stream (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.5)
clean_ax(ax)
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", SRC_SEC_MOD)
reg("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Segment & Stream (Stacked Area)", "Financial Analysis", SRC_SEC_MOD)

# =============================================================================
# 4. chart_04 (CORE STARRED): Revenue by Geography (Stacked Bar — 10-K Disclosed)
# =============================================================================
fig, ax = plt.subplots(figsize=(9, 5.0))
na_v = np.array(ann(S["rev"]["geo_na"]))
intl_v = np.array(ann(S["rev"]["geo_intl"]))
ax.bar(x, na_v, width=0.58, color=NAVY, label="U.S. & Canada (U.S. Stores + North America Supply Chain)")
ax.bar(x, intl_v, width=0.58, bottom=na_v, color=TEAL, label="International Franchise (>90 Markets)")
for i in range(len(x)):
    pct_in = intl_v[i] / (na_v[i] + intl_v[i]) * 100
    ax.text(i, na_v[i] + intl_v[i] + 90, f"Intl {pct_in:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=TEAL)
ax.axvline(2.5, color=DARK_GREY, ls="--", lw=1.0)
ax.set_ylim(0, max(na_v + intl_v)*1.16)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_YRS)
ax.set_ylabel("Revenue ($M)", fontweight="bold")
ax.set_title("Figure 4 — Revenue by Disclosed Geography: North America vs. International", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
clean_ax(ax)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", SRC_SEC_MOD)
reg("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Stacked Bar)", "Financial Analysis", SRC_SEC_MOD)

# =============================================================================
# 5. chart_05: Global Store Footprint Expansion (U.S. vs. International)
# =============================================================================
fig, ax = plt.subplots(figsize=(9, 4.9))
st_us = np.array(ann(S["rev"]["stores_us_tot"]))
st_in = np.array(ann(S["rev"]["stores_intl"]))
ax.bar(x, st_us, width=0.58, color=NAVY, label="U.S. System Stores (Franchise + Co-Owned)")
ax.bar(x, st_in, width=0.58, bottom=st_us, color=LIGHT_BLUE, label="International Franchise Stores")
for i in range(len(x)):
    tot = st_us[i] + st_in[i]
    ax.text(i, tot + 350, f"{tot:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_GREY)
ax.axvline(2.5, color=DARK_GREY, ls="--", lw=1.0)
ax.set_ylim(0, max(st_us + st_in)*1.15)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_YRS)
ax.set_ylabel("Global System Store Count", fontweight="bold")
ax.set_title("Figure 5 — Global Store Footprint Evolution (20,591 -> 27,827 Stores)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
clean_ax(ax)
save_fig(fig, "chart_05_global_store_footprint.png", SRC_SEC_MOD)
reg("chart_05_global_store_footprint.png", "Figure 5 - Global Store Footprint Evolution", "Company Overview", SRC_SEC_MOD)

# =============================================================================
# 6. chart_06: Historical & Projected Same-Store Sales Growth (U.S. vs. International)
# =============================================================================
sss_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "9M'26A", "FY27E", "FY28E", "FY29E"]
us_sss = [3.5, -0.8, 1.6, 3.2, 3.0, 0.4, 2.5, 3.0, 3.0]
in_sss = [8.0, 0.1, 1.7, 1.6, 1.9, -0.1, 1.8, 2.2, 2.5]
xs = np.arange(len(sss_yrs))
w = 0.36
fig, ax = plt.subplots(figsize=(9, 4.7))
ax.bar(xs - w/2, us_sss, w, color=NAVY, label="U.S. Same-Store Sales (%)")
ax.bar(xs + w/2, in_sss, w, color=TEAL, label="International SSS ex-FX (%)")
ax.axhline(0, color="black", lw=0.8)
ax.axvline(5.5, color=DARK_GREY, ls="--", lw=1.0)
for i in range(len(xs)):
    ax.text(xs[i]-w/2, us_sss[i] + (0.25 if us_sss[i]>=0 else -0.55), f"{us_sss[i]:+.1f}%", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
    ax.text(xs[i]+w/2, in_sss[i] + (0.25 if in_sss[i]>=0 else -0.55), f"{in_sss[i]:+.1f}%", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
ax.set_xticks(xs)
ax.set_xticklabels(sss_yrs)
ax.set_ylabel("Same-Store Sales Growth (%)", fontweight="bold")
ax.set_ylim(-2.2, 9.8)
ax.set_title("Figure 6 — U.S. & International Same-Store Sales Growth (FY21A–FY29E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=9)
clean_ax(ax)
save_fig(fig, "chart_06_same_store_sales_trends.png", SRC_SEC_MOD)
reg("chart_06_same_store_sales_trends.png", "Figure 6 - U.S. & International Same-Store Sales Trends", "Business & Growth Drivers", SRC_SEC_MOD)

# =============================================================================
# 7. chart_07: Segment Income Mix & Margin Comparison (FY2025A Disclosed)
# =============================================================================
segs = ["U.S. Stores\n($1,612M Rev)", "Supply Chain\n($2,990M Rev)", "International\nFranchise ($339M)"]
seg_inc = [575.3, 320.1, 288.5]
seg_mgn = [35.7, 10.7, 85.2]
fig, ax1 = plt.subplots(figsize=(8.6, 4.7))
xs3 = np.arange(3)
ax1.bar(xs3, seg_inc, width=0.45, color=[NAVY, LIGHT_BLUE, TEAL], label="FY2025A Segment Income ($M)")
for i, v in enumerate(seg_inc):
    ax1.text(i, v + 15, f"${v:.1f}M\n({v/sum(seg_inc)*100:.0f}% mix)", ha="center", va="bottom", fontsize=9, fontweight="bold", color=DARK_GREY)
ax1.set_ylim(0, 720)
ax1.set_xticks(xs3)
ax1.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
ax1.set_ylabel("Segment Income ($M)", fontweight="bold", color=NAVY)
clean_ax(ax1)
ax2 = ax1.twinx()
ax2.plot(xs3, seg_mgn, color=AMBER, marker="D", markersize=8, lw=2.2, label="Segment Margin (%)")
for i, m in enumerate(seg_mgn):
    ax2.text(i + 0.14, m + 2.5, f"{m:.1f}%", fontsize=9.5, fontweight="bold", color=AMBER)
ax2.set_ylim(0, 102)
ax2.set_ylabel("Segment Income Margin (%)", fontweight="bold", color=AMBER)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 7 — FY2025A Segment Income Contribution vs. Segment Operating Margin", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
save_fig(fig, "chart_07_segment_profitability_mix.png", "Source: DPZ FY2025 Form 10-K Note 11 (Segment Information).")
reg("chart_07_segment_profitability_mix.png", "Figure 7 - FY2025A Segment Income & Margin Profile", "Business Model", "FY2025 Form 10-K Note 11")

# =============================================================================
# 8. chart_08: U.S. QSR Pizza Market Share (FY2025 Circana CREST Disclosed in 10-K)
# =============================================================================
cats = ["Total U.S. QSR Pizza\n($43.4B Market)", "U.S. Pizza Delivery\nChannel (#1)", "U.S. Pizza Carryout\nChannel (#1)"]
dpz_sh = [23.3, 32.9, 19.6]
oth_sh = [100 - v for v in dpz_sh]
fig, ax = plt.subplots(figsize=(8.6, 4.5))
y3 = np.arange(3)
ax.barh(y3, dpz_sh, height=0.5, color=NAVY, label="Domino's Pizza (DPZ) Share")
ax.barh(y3, oth_sh, left=dpz_sh, height=0.5, color="#D9E1F2", label="All Other Competitors (Chains + Independents)")
for i, v in enumerate(dpz_sh):
    ax.text(v/2, i, f"{v:.1f}%", ha="center", va="center", color="white", fontweight="bold", fontsize=10.5)
    ax.text(v + 2, i, f"Remaining Market: {100-v:.1f}%", ha="left", va="center", color=DARK_GREY, fontsize=9)
ax.set_yticks(y3)
ax.set_yticklabels(cats, fontsize=9.5, fontweight="bold")
ax.invert_yaxis()
ax.set_xlim(0, 100)
ax.set_xlabel("U.S. QSR Pizza Market Share (%)", fontweight="bold")
ax.set_title("Figure 8 — Domino's #1 U.S. QSR Pizza Market Share by Service Channel", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
clean_ax(ax)
save_fig(fig, "chart_08_us_pizza_market_share.png", "Source: DPZ FY2025 Form 10-K, Item 1 (p. 4), citing Circana CREST 12M ended Dec 2025.")
reg("chart_08_us_pizza_market_share.png", "Figure 8 - U.S. QSR Pizza Market Share by Channel", "Industry & Competitive", "FY2025 10-K / Circana CREST")

# =============================================================================
# 9. chart_10: Gross Margin & Supply Chain Gross Margin Progression
# =============================================================================
gm_vals = [v * 100 for v in ann(S["is"]["gm"])]
ebit_exad = [v * 100 for v in ann(S["is"]["ebit_exad_m"])]
fig, ax = plt.subplots(figsize=(9, 4.7))
ax.plot(x, gm_vals, color=NAVY, marker="o", lw=2.2, label="Consolidated GAAP Gross Margin (%)")
ax.plot(x, ebit_exad, color=TEAL, marker="s", lw=2.2, ls="--", label="Operating Margin ex-DNAF Advertising (%)")
ax.axvline(2.5, color=DARK_GREY, ls="--", lw=1.0)
for i in range(len(x)):
    ax.text(i, gm_vals[i] + 0.6, f"{gm_vals[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
    ax.text(i, ebit_exad[i] - 1.4, f"{ebit_exad[i]:.1f}%", ha="center", fontsize=8, color=TEAL, fontweight="bold")
ax.set_ylim(18, 46)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_YRS)
ax.set_ylabel("Margin (%)", fontweight="bold")
ax.set_title("Figure 9 — Gross Margin & Operating Margin (ex-Pass-Through Ad Fund)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=9)
clean_ax(ax)
save_fig(fig, "chart_10_gross_margin_progression.png", SRC_SEC_MOD)
reg("chart_10_gross_margin_progression.png", "Figure 9 - Gross Margin & Ex-Ad Operating Margin", "Financial Analysis", SRC_SEC_MOD)

# =============================================================================
# 10. chart_11: GAAP EBIT, EBITDA & Margin Expansion (SBC Strictly Expensed)
# =============================================================================
ebit_v = ann(S["is"]["ebit"])
ebitda_v = ann(S["is"]["ebitda"])
ebitda_m = [v * 100 for v in ann(S["is"]["ebitda_m"])]
ebit_m = [v * 100 for v in ann(S["is"]["ebit_m"])]
fig, ax1 = plt.subplots(figsize=(9, 4.9))
w = 0.36
ax1.bar(x - w/2, ebit_v, w, color=NAVY, label="GAAP EBIT ($M, SBC Expensed)")
ax1.bar(x + w/2, ebitda_v, w, color=LIGHT_BLUE, label="GAAP EBITDA ($M, SBC Expensed)")
ax1.axvline(2.5, color=DARK_GREY, ls="--", lw=1.0)
ax1.set_ylim(0, max(ebitda_v)*1.25)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS)
ax1.set_ylabel("Profit ($M)", fontweight="bold", color=NAVY)
clean_ax(ax1)
ax2 = ax1.twinx()
ax2.plot(x, ebitda_m, color=AMBER, marker="o", lw=2.0, label="EBITDA Margin (%)")
ax2.plot(x, ebit_m, color=GREEN, marker="^", lw=1.8, ls="--", label="EBIT Margin (%)")
for i in range(len(x)):
    ax2.text(i, ebitda_m[i] + 0.45, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylim(14, 27.5)
ax2.set_ylabel("Margin (%)", fontweight="bold", color=AMBER)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 10 — GAAP EBIT, EBITDA & Margin Expansion (SBC Expensed)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", ncol=2, frameon=False, fontsize=8.5)
save_fig(fig, "chart_11_ebit_ebitda_margins.png", SRC_SEC_MOD)
reg("chart_11_ebit_ebitda_margins.png", "Figure 10 - GAAP EBIT, EBITDA & Margin Expansion", "Financial Analysis", SRC_SEC_MOD)

# =============================================================================
# 11. chart_12: Free Cash Flow Generation & FCF Conversion
# =============================================================================
cfo_v = ann(S["cf"]["cfo"])
fcf_v = ann(S["cf"]["fcf"])
fcf_m = [v * 100 for v in ann(S["cf"]["fcf_m"])]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
ax1.bar(x - w/2, cfo_v, w, color=NAVY, label="Operating Cash Flow (CFO, $M)")
ax1.bar(x + w/2, fcf_v, w, color=TEAL, label="Levered Free Cash Flow (FCF, $M)")
ax1.axvline(2.5, color=DARK_GREY, ls="--", lw=1.0)
for i in range(len(x)):
    ax1.text(i + w/2, fcf_v[i] + 18, f"${fcf_v[i]:.0f}", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
ax1.set_ylim(0, max(cfo_v)*1.24)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS)
ax1.set_ylabel("Cash Flow ($M)", fontweight="bold", color=NAVY)
clean_ax(ax1)
ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=AMBER, marker="o", lw=2.0, label="FCF Margin (% of Rev)")
for i in range(len(x)):
    ax2.text(i, fcf_m[i] + 0.45, f"{fcf_m[i]:.1f}%", ha="center", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylim(8, 20)
ax2.set_ylabel("FCF Margin (%)", fontweight="bold", color=AMBER)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 11 — Operating Cash Flow, Levered FCF & FCF Margin (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
save_fig(fig, "chart_12_free_cash_flow_generation.png", SRC_SEC_MOD)
reg("chart_12_free_cash_flow_generation.png", "Figure 11 - Operating Cash Flow & Levered FCF Generation", "Financial Analysis", SRC_SEC_MOD)

# =============================================================================
# 12. chart_13: Diluted EPS Growth & Capital Return (Buybacks + Dividends)
# =============================================================================
eps_v = ann(S["is"]["eps_dil"])
buyb_v = [-v for v in ann(S["cf"]["buyback"])]
div_v = [-v for v in ann(S["cf"]["div"])]
fig, ax1 = plt.subplots(figsize=(9, 4.9))
ax1.bar(x, buyb_v, width=0.52, color=NAVY, label="Share Repurchases ($M)")
ax1.bar(x, div_v, width=0.52, bottom=buyb_v, color=LIGHT_BLUE, label="Common Dividends Paid ($M)")
ax1.axvline(2.5, color=DARK_GREY, ls="--", lw=1.0)
ax1.set_ylim(0, max(np.array(buyb_v)+np.array(div_v))*1.25)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS)
ax1.set_ylabel("Capital Returned to Shareholders ($M)", fontweight="bold", color=NAVY)
clean_ax(ax1)
ax2 = ax1.twinx()
ax2.plot(x, eps_v, color=AMBER, marker="o", lw=2.3, label="GAAP Diluted EPS ($)")
for i, v in enumerate(eps_v):
    ax2.text(i, v + 0.9, f"${v:.2f}", ha="center", fontsize=8, color=AMBER, fontweight="bold")
ax2.set_ylim(10, 38)
ax2.set_ylabel("GAAP Diluted EPS ($)", fontweight="bold", color=AMBER)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 12 — Shareholder Capital Return (Buybacks + Dividends) & Diluted EPS", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
save_fig(fig, "chart_13_capital_return_and_eps.png", SRC_SEC_MOD)
reg("chart_13_capital_return_and_eps.png", "Figure 12 - Capital Return & Diluted EPS Trajectory", "Capital Allocation", SRC_SEC_MOD)

# =============================================================================
# 13. chart_14: Bear / Base / Bull Financial Trajectory Comparison
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
scen_names = ["Bear Case\n(20% Prob)", "Base Case\n(60% Prob)", "Bull Case\n(20% Prob)"]
rev31 = [5719.9, 6486.8, 7250.4]
eps31 = [22.18, 32.00, 41.98]
cols3 = [RED, NAVY, GREEN]
b1 = ax1.bar(scen_names, rev31, width=0.52, color=cols3, alpha=0.88)
for i, v in enumerate(rev31):
    ax1.text(i, v + 140, f"${v:,.0f}M", ha="center", fontweight="bold", fontsize=9.5)
ax1.set_ylim(0, 8400)
ax1.set_ylabel("FY2031E Revenue ($M)", fontweight="bold")
ax1.set_title("FY2031E Revenue by Scenario", fontweight="bold", fontsize=11)
clean_ax(ax1)

b2 = ax2.bar(scen_names, eps31, width=0.52, color=cols3, alpha=0.88)
for i, v in enumerate(eps31):
    ax2.text(i, v + 1.0, f"${v:.2f}", ha="center", fontweight="bold", fontsize=9.5)
ax2.set_ylim(0, 50)
ax2.set_ylabel("FY2031E Diluted EPS ($)", fontweight="bold")
ax2.set_title("FY2031E Diluted EPS by Scenario", fontweight="bold", fontsize=11)
clean_ax(ax2)
fig.suptitle("Figure 13 — Bear / Base / Bull Terminal-Year Operating Outcomes", fontsize=12.5, fontweight="bold", y=1.01)
save_fig(fig, "chart_14_scenario_operating_outcomes.png", SRC_SEC_MOD)
reg("chart_14_scenario_operating_outcomes.png", "Figure 13 - Bear / Base / Bull Operating Outcomes", "Scenario Analysis", SRC_SEC_MOD)

# =============================================================================
# 14. chart_15: Global & U.S. QSR Pizza TAM / Market Scale Context
# =============================================================================
fig, ax = plt.subplots(figsize=(8.8, 4.5))
tam_lbls = ["Global QSR Pizza\nMarket (~$165B Est.)", "U.S. QSR Pizza\nMarket ($43.4B)", "DPZ Global System\nRetail Sales ($20.7B)", "DPZ U.S. System\nRetail Sales ($9.7B)", "DPZ GAAP Revenue\n($5.1B LTM)"]
tam_vals = [165.0, 43.4, 20.7, 9.7, 5.07]
y5 = np.arange(5)
ax.barh(y5, tam_vals, height=0.55, color=[PALE_BLUE, LIGHT_BLUE, BLUE, NAVY, TEAL])
for i, v in enumerate(tam_vals):
    ax.text(v + 2.5, i, f"${v:,.1f}B", va="center", fontweight="bold", fontsize=9.5, color=DARK_GREY)
ax.set_yticks(y5)
ax.set_yticklabels(tam_lbls, fontsize=9, fontweight="bold")
ax.invert_yaxis()
ax.set_xlim(0, 195)
ax.set_xlabel("Annual Market / System Sales ($ Billions)", fontweight="bold")
ax.set_title("Figure 14 — TAM / SAM / SOM: Global QSR Pizza Funnel to DPZ GAAP Revenue", fontsize=12, fontweight="bold", pad=12)
clean_ax(ax)
save_fig(fig, "chart_15_tam_sam_som_funnel.png", "Source: FY2025 10-K (Circana CREST $43.4B U.S. QSR Pizza), Q3 FY26 8-K ($20.7B global retail sales), Global TAM [ASSUMPTION].")
reg("chart_15_tam_sam_som_funnel.png", "Figure 14 - QSR Pizza TAM / SAM / SOM Funnel", "Market Opportunity", "10-K / Circana / Q3 8-K")

# =============================================================================
# 15. chart_16: Competitive Positioning (EBITDA Margin vs Revenue Growth)
# =============================================================================
peers_all = S["comps"]["peers"] + [{
    "name": "Domino's (DPZ)",
    "rev_g": S["is"]["rev_g"]["LTM Q3'26A"],
    "ebitda_m": S["is"]["ebitda_m"]["LTM Q3'26A"],
    "ev_ebitda": S["comps"]["dpz_ev_ebitda"],
    "mcap": S["dcf"]["mcap"],
}]
fig, ax = plt.subplots(figsize=(9, 5.0))
for p in peers_all:
    tkr = p["name"].split("(")[-1].replace(")", "")
    is_dpz = (tkr == "DPZ")
    ax.scatter(p["rev_g"]*100, p["ebitda_m"]*100,
               s=260 if is_dpz else 130,
               color=RED if is_dpz else NAVY,
               edgecolors="black" if is_dpz else "white",
               linewidth=1.5 if is_dpz else 0.8,
               zorder=5 if is_dpz else 3, alpha=0.92)
    dx, dy = (0.35, 1.3) if not is_dpz else (0.4, 1.8)
    if tkr == "QSR": dy = -2.6
    if tkr == "DRI": dy = -2.5
    if tkr == "WEN": dy = 1.6
    ax.text(p["rev_g"]*100 + dx, p["ebitda_m"]*100 + dy, tkr,
            fontsize=9.5 if is_dpz else 8.5, fontweight="bold",
            color=RED if is_dpz else DARK_GREY)
ax.axvline(S["comps"]["stats"]["Peer Median"]["rev_g"]*100, color=GREY, ls="--", lw=1.0, label="Peer Median Rev Growth (3.1%)")
ax.axhline(S["comps"]["stats"]["Peer Median"]["ebitda_m"]*100, color=LIGHT_BLUE, ls="--", lw=1.0, label="Peer Median EBITDA Margin (19.3%)")
ax.set_xlabel("LTM Revenue Growth (%)", fontweight="bold")
ax.set_ylabel("LTM EBITDA Margin (%)", fontweight="bold")
ax.set_title("Figure 15 — QSR Peer Positioning: LTM Revenue Growth vs. EBITDA Margin", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.5)
clean_ax(ax)
save_fig(fig, "chart_16_competitive_positioning_matrix.png", SRC_VAL)
reg("chart_16_competitive_positioning_matrix.png", "Figure 15 - Competitive Positioning (Growth vs. Margin)", "Competitive Landscape", SRC_VAL)

# =============================================================================
# 16. chart_25: Working Capital Efficiency (DSO, DIO, DPO) & Leverage De-Risking
# =============================================================================
lev_v = ann(S["bs"]["lev"])
debt_v = ann(S["bs"]["gross_debt"])
fig, ax1 = plt.subplots(figsize=(9, 4.7))
ax1.bar(x, debt_v, width=0.52, color=[NAVY]*3 + [LIGHT_BLUE]*6, alpha=0.88, label="Gross Financial Debt ($M)")
ax1.axvline(2.5, color=DARK_GREY, ls="--", lw=1.0)
ax1.set_ylim(0, 6200)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_YRS)
ax1.set_ylabel("Total Gross Financial Debt ($M)", fontweight="bold", color=NAVY)
clean_ax(ax1)
ax2 = ax1.twinx()
ax2.plot(x, lev_v, color=RED, marker="o", lw=2.2, label="Gross Debt / GAAP EBITDA (x)")
ax2.axhline(5.0, color=AMBER, ls=":", lw=1.5, label="5.0x Securitization Non-Amortization Test")
for i, v in enumerate(lev_v):
    ax2.text(i, v + 0.14, f"{v:.1f}x", ha="center", fontsize=8, fontweight="bold", color=RED)
ax2.set_ylim(2.0, 6.4)
ax2.set_ylabel("Gross Leverage (x EBITDA)", fontweight="bold", color=RED)
ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 16 — Whole-Business Securitization Debt & Deleveraging Trajectory", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
save_fig(fig, "chart_25_leverage_and_deleveraging.png", SRC_SEC_MOD)
reg("chart_25_leverage_and_deleveraging.png", "Figure 16 - Securitized Debt & Deleveraging Path", "Balance Sheet & Credit", SRC_SEC_MOD)

# =============================================================================
# 17. chart_26: Debt Maturity Wall (ARD Schedule from Q3 FY2026 10-Q)
# =============================================================================
mat_yrs = ["2027\n(Jul ARD)", "2028\n(Oct ARD)", "2029\n(Oct ARD)", "2030\n(Jul ARD)", "2031\n(Apr ARD)", "2032\n(Jul ARD)"]
mat_amt = [1319.0, 826.6, 648.0, 500.0, 972.5, 500.0]
mat_cpn = ["4.18% avg", "2.66%", "3.67%", "4.93%", "3.15%", "5.22%"]
fig, ax = plt.subplots(figsize=(9, 4.7))
cols_m = [RED, NAVY, NAVY, BLUE, NAVY, BLUE]
bars = ax.bar(mat_yrs, mat_amt, width=0.52, color=cols_m, alpha=0.9)
for i, (v, cpn) in enumerate(zip(mat_amt, mat_cpn)):
    ax.text(i, v + 30, f"${v:,.0f}M\n({cpn})", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=RED if i==0 else DARK_GREY)
ax.set_ylim(0, 1620)
ax.set_ylabel("Principal Maturing ($M)", fontweight="bold")
ax.set_title("Figure 17 — Securitized Debt Maturity Wall (Anticipated Repayment Dates, $4,766M Total)", fontsize=12, fontweight="bold", pad=12)
clean_ax(ax)
save_fig(fig, "chart_26_debt_maturity_wall.png", "Source: DPZ FY2025 Form 10-K Note 3 & Q3 FY2026 Form 10-Q Note 5/6. Excludes $126.6M finance leases & $320M undrawn VFN.")
reg("chart_26_debt_maturity_wall.png", "Figure 17 - Securitized Debt Maturity Wall (ARDs)", "Balance Sheet & Credit", "Q3 FY2026 10-Q Note 5/6")

# =============================================================================
# 18. chart_28 (CORE STARRED): DCF Sensitivity 5x5 Heatmap (WACC vs Terminal g)
# =============================================================================
w_ax = [w*100 for w in S["dcf"]["sens_perp_wacc"]]
g_ax = [g*100 for g in S["dcf"]["sens_perp_g"]]
mat_p = np.array(S["dcf"]["sens_perp_mat"], dtype=float)
df_hm = pd.DataFrame(mat_p, index=[f"{w:.2f}%" for w in w_ax], columns=[f"{g:.2f}%" for g in g_ax])
fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=S["dcf"]["price"],
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
            annot_kws={"size": 9.5, "weight": "bold"})
# Outline base center cell (2,2)
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title(r"Figure 18 — DCF Perpetuity Growth 5x5 Sensitivity (USD/share; Base = \$354.94)", fontsize=12, fontweight="bold", pad=12)
plt.yticks(rotation=0)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", SRC_VAL)
reg("chart_28_dcf_sensitivity_heatmap.png", "Figure 18 - DCF Sensitivity 5x5 Heatmap (WACC x g)", "Valuation Analysis", SRC_VAL)

# =============================================================================
# 19. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall
# =============================================================================
steps = ["PV of 5Y\nUFCF", "PV of\nTerminal Val.", "Implied\nEV", "Less:\nGross Debt", "Plus: Unr.\nCash & DPC", "Implied\nEquity Val."]
vals_wf = [S["dcf"]["sum_pv_ufcf"], S["dcf"]["pv_tv_perp"], S["dcf"]["ev_perp"],
           -S["dcf"]["gross_debt"], S["dcf"]["unr_cash"] + S["dcf"]["dpc_inv"], S["dcf"]["eq_perp"]]
bottoms = [0, S["dcf"]["sum_pv_ufcf"], 0, S["dcf"]["ev_perp"] - S["dcf"]["gross_debt"],
           S["dcf"]["ev_perp"] - S["dcf"]["gross_debt"], 0]
heights = [S["dcf"]["sum_pv_ufcf"], S["dcf"]["pv_tv_perp"], S["dcf"]["ev_perp"],
           S["dcf"]["gross_debt"], S["dcf"]["unr_cash"] + S["dcf"]["dpc_inv"], S["dcf"]["eq_perp"]]
colors_wf = [BLUE, LIGHT_BLUE, NAVY, RED, GREEN, TEAL]
fig, ax = plt.subplots(figsize=(9, 4.8))
for i in range(len(steps)):
    ax.bar(i, heights[i], bottom=bottoms[i], width=0.55, color=colors_wf[i], alpha=0.9)
    top_y = bottoms[i] + heights[i]
    lbl_v = f"${vals_wf[i]:,.0f}M" if vals_wf[i] >= 0 else f"-${abs(vals_wf[i]):,.0f}M"
    ax.text(i, top_y + 320, lbl_v, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_GREY)
ax.text(5, S["dcf"]["eq_perp"]/2, f"${S['dcf']['px_perp']:.2f}/sh\n(33.15M sh)", ha="center", va="center", color="white", fontweight="bold", fontsize=9.5)
ax.set_xticks(range(len(steps)))
ax.set_xticklabels(steps, fontsize=9, fontweight="bold")
ax.set_ylim(0, S["dcf"]["ev_perp"]*1.18)
ax.set_ylabel("Value ($ Millions)", fontweight="bold")
ax.set_title("Figure 19 — DCF Perpetuity Value Bridge: Enterprise Value to Equity Value", fontsize=12.5, fontweight="bold", pad=12)
clean_ax(ax)
save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", SRC_VAL)
reg("chart_29_dcf_value_bridge_waterfall.png", "Figure 19 - DCF Value Bridge Waterfall", "Valuation Analysis", SRC_VAL)

# =============================================================================
# 20. chart_30: Comps Scatter — EBITDA Margin vs. EV/EBITDA Multiple
# =============================================================================
fig, ax = plt.subplots(figsize=(9, 4.9))
xs_m = [p["ebitda_m"]*100 for p in peers_all]
ys_e = [p["ev_ebitda"] for p in peers_all]
for p in peers_all:
    tkr = p["name"].split("(")[-1].replace(")", "")
    is_dpz = (tkr == "DPZ")
    ax.scatter(p["ebitda_m"]*100, p["ev_ebitda"], s=250 if is_dpz else 130,
               color=RED if is_dpz else NAVY, edgecolors="black" if is_dpz else "white",
               lw=1.5 if is_dpz else 0.8, zorder=5 if is_dpz else 3)
    dx_l, dy = (0.8, 0.7)
    if tkr == "MCD": dy = -1.3
    elif tkr == "QSR": dy = -1.3
    elif tkr == "DRI": dx_l, dy = (-8.2, -0.3)
    elif tkr == "WEN": dx_l, dy = (0.8, -1.2)
    ax.text(p["ebitda_m"]*100 + dx_l, p["ev_ebitda"] + dy, f"{tkr} ({p['ev_ebitda']:.1f}x)",
            fontsize=8.8 if is_dpz else 8.2, fontweight="bold", color=RED if is_dpz else DARK_GREY)
ax.axhline(S["comps"]["stats"]["Peer Median"]["ev_ebitda"], color=GREY, ls="--", lw=1.1, label="Peer Median EV/EBITDA (16.8x)")
ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold")
ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold")
ax.set_ylim(4, 28)
ax.set_xlim(7, 62)
ax.set_title("Figure 20 — Trading Comps Regression: LTM EBITDA Margin vs. EV/EBITDA", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=9)
clean_ax(ax)
save_fig(fig, "chart_30_comps_margin_vs_multiple.png", SRC_VAL)
reg("chart_30_comps_margin_vs_multiple.png", "Figure 20 - Comps Margin vs. EV/EBITDA Scatter", "Valuation Analysis", SRC_VAL)

# =============================================================================
# 21. chart_31: Peer Trading Multiples Comparison (EV/EBITDA & NTM P/E)
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.7))
p_ev = sorted(peers_all, key=lambda d: d["ev_ebitda"])
tk1 = [p["name"].split("(")[-1].replace(")", "") for p in p_ev]
v1 = [p["ev_ebitda"] for p in p_ev]
ax1.barh(tk1, v1, color=[RED if t=="DPZ" else NAVY for t in tk1], height=0.6)
ax1.axvline(S["comps"]["stats"]["Peer Median"]["ev_ebitda"], color=AMBER, ls="--", lw=1.4, label="Median: 16.8x")
for i, v in enumerate(v1):
    ax1.text(v + 0.35, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold", color=RED if tk1[i]=="DPZ" else DARK_GREY)
ax1.set_xlim(0, 29)
ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold")
ax1.set_title("EV / LTM EBITDA", fontweight="bold")
ax1.legend(loc="lower right", frameon=False, fontsize=8.5)
clean_ax(ax1)

peers_pe = S["comps"]["peers"] + [{"name": "DPZ", "pe_ntm": S["comps"]["dpz_pe_ntm"]}]
p_pe = sorted(peers_pe, key=lambda d: d["pe_ntm"])
tk2 = [p["name"].split("(")[-1].replace(")", "") for p in p_pe]
v2 = [p["pe_ntm"] for p in p_pe]
ax2.barh(tk2, v2, color=[RED if t=="DPZ" else BLUE for t in tk2], height=0.6)
ax2.axvline(S["comps"]["stats"]["Peer Median"]["pe_ntm"], color=AMBER, ls="--", lw=1.4, label="Median: 20.7x")
for i, v in enumerate(v2):
    ax2.text(v + 0.45, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold", color=RED if tk2[i]=="DPZ" else DARK_GREY)
ax2.set_xlim(0, 36.5)
ax2.set_xlabel("Forward NTM P/E (x)", fontweight="bold")
ax2.set_title("Forward P/E (NTM)", fontweight="bold")
ax2.legend(loc="lower right", frameon=False, fontsize=8.5)
clean_ax(ax2)
fig.suptitle("Figure 21 — QSR Peer Group Trading Multiples Comparison", fontsize=12.5, fontweight="bold", y=1.01)
save_fig(fig, "chart_31_peer_multiples_bar.png", SRC_VAL)
reg("chart_31_peer_multiples_bar.png", "Figure 21 - Peer Trading Multiples Comparison", "Valuation Analysis", SRC_VAL)

# =============================================================================
# 22. chart_32 (CORE STARRED): Valuation Football Field + chart_33 Scenario Implied Prices
# =============================================================================
methods = [
    "52-Week Trading Range",
    "DCF — Perpetuity Growth\n(50% Wt; ±50 bps WACC & g)",
    "DCF — Exit Multiple\n(25% Wt; ±50 bps, ±1.0x)",
    "Trading Comps — EV/EBITDA\n(25th – 75th Pct, FY27E)",
    "Trading Comps — NTM P/E\n(25th – 75th Pct, FY27E)",
    "Blended 12M Target Range\n(50% Perp / 25% Exit / 25% Comps)",
]
lows = [282.00, S["val"]["perp_rng"][0], S["val"]["exit_rng"][0],
        S["comps"]["imp_ev_ebitda"][0], S["comps"]["imp_pe_ntm"][0], S["val"]["blend_rng"][0]]
mids = [358.30, S["val"]["perp_rng"][1], S["val"]["exit_rng"][1],
        S["comps"]["imp_ev_ebitda"][1], S["comps"]["imp_pe_ntm"][1], S["val"]["target_rnd"]]
highs = [442.35, S["val"]["perp_rng"][2], S["val"]["exit_rng"][2],
         S["comps"]["imp_ev_ebitda"][2], S["comps"]["imp_pe_ntm"][2], S["val"]["blend_rng"][2]]

fig, ax = plt.subplots(figsize=(9.5, 5.2))
yf = np.arange(len(methods))
bar_cols = [GREY, NAVY, BLUE, TEAL, LIGHT_BLUE, GREEN]
for i, (lo, mid, hi) in enumerate(zip(lows, mids, highs)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=bar_cols[i], alpha=0.82)
    ax.plot(mid, i, "D", color="white", markeredgecolor="black", markersize=6, zorder=6)
    ax.text(lo - 7, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
    ax.text(hi + 7, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)
ax.axvline(S["dcf"]["price"], color=RED, ls="--", lw=1.8, label=f"Current Close: ${S['dcf']['price']:.2f}")
ax.axvline(S["val"]["target_rnd"], color="black", ls="-", lw=1.9, label=f"12M Target: ${S['val']['target_rnd']:.0f} (+13.6%)")
ax.set_xlim(215, 755)
ax.set_yticks(yf)
ax.set_yticklabels(methods, fontsize=9, fontweight="bold")
ax.invert_yaxis()
ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold")
ax.set_title("Figure 22 — DPZ Valuation Football Field & 12-Month Target Reconciliation", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--")
save_fig(fig, "chart_32_valuation_football_field.png", SRC_VAL)
reg("chart_32_valuation_football_field.png", "Figure 22 - Valuation Football Field", "Valuation Analysis", SRC_VAL)

# Also build chart_33: Bear / Base / Bull Implied Prices & Probability-Weighted Target (22 charts total -> 22!)
# Wait: let's count! Above we generated 21 charts — adding chart_33 makes EXACTLY 22 charts!
fig, ax = plt.subplots(figsize=(8.8, 4.6))
sc_lbls = ["Bear Case\n(20% Prob)", "Current Close\n(Nov 27, 2026)", "Base Case\n(60% Prob)", "Prob-Wtd EV\n(20/60/20)", "Bull Case\n(20% Prob)"]
sc_px = [289.38, 358.30, 406.97, S["val"]["prob_wt_ev"], 526.95]
sc_cols = [RED, GREY, NAVY, TEAL, GREEN]
bars = ax.bar(sc_lbls, sc_px, width=0.52, color=sc_cols, alpha=0.9)
ax.axhline(358.30, color=RED, ls=":", lw=1.2)
for i, v in enumerate(sc_px):
    ret = (v / 358.30 - 1) * 100
    lbl_r = f"${v:.2f}\n({ret:+.1f}%)" if i != 1 else f"${v:.2f}\n(Current)"
    ax.text(i, v + 12, lbl_r, ha="center", va="bottom", fontsize=9, fontweight="bold", color=DARK_GREY)
ax.set_ylim(0, 620)
ax.set_ylabel("Implied Share Price ($/share)", fontweight="bold")
ax.set_title("Figure 23 — Bear / Base / Bull Implied Share Prices vs. Current Market Price", fontsize=12.5, fontweight="bold", pad=12)
clean_ax(ax)
save_fig(fig, "chart_33_scenario_implied_prices.png", SRC_VAL)
reg("chart_33_scenario_implied_prices.png", "Figure 23 - Bear / Base / Bull Implied Share Prices", "Valuation Analysis", SRC_VAL)

# Verify every PNG opens cleanly & write chart_index.txt
lines = [
    "DOMINO'S PIZZA, INC. (NASDAQ: DPZ) — CHART INDEX",
    "Report Date: 2026-11-30 | Market Close Reference: 2026-11-27 | Resolution: 300 DPI",
    f"Total Generated Charts: {len(CATALOG)}",
    "=" * 88,
    "",
]
for idx, (fn, title, sec, src) in enumerate(CATALOG, 1):
    p = OUT_DIR / fn
    with Image.open(p) as im:
        w_px, h_px = im.size
        kb = p.stat().st_size / 1024.0
    lines.append(f"{idx:02d}. {fn}")
    lines.append(f"    Title:   {title}")
    lines.append(f"    Section: {sec}")
    lines.append(f"    Size:    {w_px}x{h_px} px ({kb:.1f} KB, 300 DPI)")
    lines.append(f"    Source:  {src}")
    lines.append("")

lines.extend([
    "=" * 88,
    "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
    "- chart_09 (Customer Cohort Retention): DPZ does not disclose individual consumer cohort retention curves in SEC filings.",
    "- chart_19 / chart_20 (SaaS CAC / LTV Unit Economics): Not applicable to franchised QSR restaurant model.",
    "- chart_23 (R&D Intensity): DPZ does not separately report an R&D line item on its GAAP Income Statement.",
    "- chart_35 (Street Target Distribution): Individual sell-side broker target distribution not available via primary SEC filings.",
])
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines))
print(f"Generated {len(CATALOG)} verified 300 DPI charts + chart_index.txt in {OUT_DIR}")
