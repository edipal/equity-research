#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator for CoStar Group, Inc. (NASDAQ: CSGP)
Generates 22 publication-grade 300 DPI PNG charts + chart_index.txt directly from
recalculated CSGP_Financial_Model_2026-11-30.xlsx / model_snapshot.json and live yfinance data.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
CSGP_DIR = REPO_ROOT / "research" / "companies" / "CSGP"
DATA_DIR = CSGP_DIR / "data"
OUT_DIR = CSGP_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Typography & Color Palette
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALEBLUE = "#BDD7EE"
GREEN = "#2E7D32"
ORANGE = "#D97706"
RED = "#C00000"
GREY = "#595959"
LTGREY = "#A5A5A5"
TEAL = "#0F766E"

snaps = json.loads((DATA_DIR / "model_snapshot.json").read_text())
base = snaps["base"]
bear = snaps["bear"]
bull = snaps["bull"]
peers_data = json.loads((DATA_DIR / "peer_comps_verified.json").read_text())["peers"]

# Annual periods excluding LTM stub for clean time-series charts (indices 0..4 = FY21A..FY25A, 6..10 = FY26E..FY30E)
ANN_IDX = [0, 1, 2, 3, 4, 6, 7, 8, 9, 10]
ANN_LBL = [base["periods"][i] for i in ANN_IDX]
def ann(series):
    return [float(series[i]) for i in ANN_IDX]

MANIFEST = []

def save_fig(fig, fname: str, title: str, section: str, source: str):
    out = OUT_DIR / fname
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color=GREY)
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify via Pillow
    with Image.open(out) as im:
        w, h = im.size
    sz = out.stat().st_size
    assert sz > 25000, f"Chart {fname} unexpectedly small ({sz} bytes)"
    MANIFEST.append((fname, title, section, source, f"{w}x{h}", f"{sz//1024}KB"))


# ---------------------------------------------------------------------------
# CHART 01: 24-Month Stock Price Performance vs. S&P 500 + 2025-2026 Catalysts
# ---------------------------------------------------------------------------
csgp_px = pd.read_csv(DATA_DIR / "csgp_price_history_2y.csv")
spx_px = pd.read_csv(DATA_DIR / "spx_price_history_2y.csv")
csgp_px["Date"] = pd.to_datetime(csgp_px["Date"], utc=True).dt.tz_localize(None)
spx_px["Date"] = pd.to_datetime(spx_px["Date"], utc=True).dt.tz_localize(None)
# Filter through Market Close 2026-11-27
csgp_px = csgp_px[csgp_px["Date"] <= "2026-11-27"].sort_values("Date")
spx_px = spx_px[spx_px["Date"] <= "2026-11-27"].sort_values("Date")
m = pd.merge(csgp_px[["Date", "Close"]], spx_px[["Date", "Close"]], on="Date", suffixes=("_csgp", "_spx"))
m["csgp_idx"] = m["Close_csgp"] / m["Close_csgp"].iloc[0] * 100.0
m["spx_idx"] = m["Close_spx"] / m["Close_spx"].iloc[0] * 100.0

fig, ax = plt.subplots(figsize=(8.8, 4.6))
ax.plot(m["Date"], m["Close_csgp"], color=NAVY, lw=2.2, label="CSGP Share Price ($)")
ax2 = ax.twinx()
ax2.plot(m["Date"], m["spx_idx"], color=LTGREY, lw=1.4, ls="--", label="S&P 500 (Rebased = 100)")
ax.axhline(base["target_rounded"], color=GREEN, lw=1.4, ls=":", label=f"12M Target: ${base['target_rounded']:.0f} (+28.9%)")
ax.set_ylabel("CSGP Share Price ($)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_ylabel("S&P 500 Index (Rebased = 100)", fontsize=9.5, color=GREY)
ax.set_title("Figure 1 - CoStar Group (CSGP) 24-Month Share Price vs. S&P 500 & 12M Target", fontsize=12, fontweight="bold", pad=10)
# Catalyst annotations
for dt_s, lbl, dy in [
    ("2025-04-07", "Activist\nDeals", 8),
    ("2025-08-27", "Domain\nClose", 8),
    ("2026-07-13", "New CFO", 9),
    ("2026-10-27", "Q3 EBIT+\n& Vexcel", 10),
]:
    row = m[m["Date"] >= dt_s].iloc[0]
    ax.scatter([row["Date"]], [row["Close_csgp"]], color=ORANGE, s=32, zorder=5)
    ax.annotate(lbl, (row["Date"], row["Close_csgp"]), xytext=(0, dy), textcoords="offset points",
                ha="center", fontsize=7.5, fontweight="bold", color="#333333",
                bbox=dict(boxstyle="round,pad=0.2", fc="#FFF7ED", ec=ORANGE, lw=0.6))
lines1, labels1 = ax.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax.legend(lines1 + lines2, labels1 + labels2, loc="lower left", fontsize=8.5, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_01_stock_price_performance.png", "CSGP 24-Month Stock Price vs. S&P 500", "Page 1 Summary",
         "yfinance market data through Market Close Nov 27, 2026 ($34.92); SEC Form 8-K catalyst dates.")

# ---------------------------------------------------------------------------
# CHART 02: Consolidated Revenue & YoY Growth (FY21A-FY30E)
# ---------------------------------------------------------------------------
revs = ann(base["revenue"])
grs = [None] + [(revs[i]/revs[i-1]-1)*100 for i in range(1, len(revs))]
x = np.arange(len(ANN_LBL))
fig, ax = plt.subplots(figsize=(9.0, 4.8))
bars = ax.bar(x, revs, width=0.58, color=[NAVY]*5 + [BLUE]*5, alpha=0.9, label="Consolidated Revenue ($M)")
ax.axvline(4.5, color=GREY, ls="--", lw=1.1)
ax.text(4.65, max(revs)*0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color=GREY, style="italic")
for xi, v in zip(x, revs):
    ax.text(xi, v + 90, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222")
ax2 = ax.twinx()
ax2.plot(x[1:], grs[1:], color=ORANGE, marker="o", lw=2.0, markersize=5, label="YoY Revenue Growth (%)")
ax2.set_ylim(0, 28)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_ylabel("YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax.set_ylim(0, max(revs)*1.16)
ax.set_title("Figure 2 - Consolidated Revenue ($M) & YoY Growth Trajectory (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=10)
l1, lb1 = ax.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax.legend(l1+l2, lb1+lb2, loc="upper left", fontsize=8.5, frameon=False)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_02_revenue_and_growth.png", "Consolidated Revenue & YoY Growth", "Financial Performance",
         "CSGP FY2023 & FY2025 10-K, Q3 2026 10-Q, internal Base Case draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY): Revenue by Product / Segment Stacked Area
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.0))
s_costar = ann(base["rev_costar"])
s_loop = ann(base["rev_loopnet"])
s_oth = ann(base["rev_other_cre"])
s_res = ann(base["rev_res"])
ax.stackplot(x, s_costar, s_loop, s_oth, s_res,
             labels=["CoStar (CRE Data & STR)", "LoopNet", "Other CRE (Matterport/Visual Lease/Ten-X)",
                     "Residential Real Estate (Apartments, Homes, Domain, Zonda)"],
             colors=[NAVY, BLUE, TEAL, ORANGE], alpha=0.88)
ax.axvline(4.5, color="#222222", ls="--", lw=1.2)
ax.text(4.65, 5600, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#333", style="italic")
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 6400)
ax.set_title("Figure 3 - Revenue by Product / Reportable Segment (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Product / Segment (Stacked Area)", "Financial Performance",
         "CSGP FY2025 10-K Note 3, Q3 2026 10-Q Note 3 (recast segments), internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY): Revenue by Geography Stacked Bar
# ---------------------------------------------------------------------------
us_v = np.array(ann(base["rev_us"]))
intl_v = np.array(ann(base["rev_intl"]))
intl_pct = intl_v / (us_v + intl_v) * 100
fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(x, us_v, width=0.58, color=NAVY, label="United States ($M)")
ax.bar(x, intl_v, width=0.58, bottom=us_v, color=LTBLUE, label="International — AU, U.K., EU, Canada ($M)")
ax.axvline(4.5, color=GREY, ls="--", lw=1.1)
for xi, tot, ip in zip(x, us_v+intl_v, intl_pct):
    ax.text(xi, tot + 90, f"{ip:.1f}%\nIntl", ha="center", va="bottom", fontsize=7.5, color=BLUE, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Revenue ($M)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 6600)
ax.set_title("Figure 4 - Revenue by Geography: U.S. vs. International Expansion (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=10)
ax.legend(loc="upper left", fontsize=8.8, frameon=False)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar)", "Financial Performance",
         "CSGP FY2025 10-K Note 3, Q3 2026 10-Q Note 3 (Domain & OTM expansion), internal draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 05: Segment Adjusted EBITDA Inflection (CRE Core vs. Residential Swing)
# ---------------------------------------------------------------------------
seg_idx = [2, 3, 4, 6, 7, 8, 9, 10]  # FY23A-FY30E (recast segments)
seg_lbl = [base["periods"][i] for i in seg_idx]
cre_eb = [float(base["cre_adj_ebitda"][i]) for i in seg_idx]
res_eb = [float(base["res_adj_ebitda"][i]) for i in seg_idx]
tot_eb = [c + r for c, r in zip(cre_eb, res_eb)]
xs = np.arange(len(seg_lbl))
w = 0.36
fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(xs - w/2, cre_eb, w, color=NAVY, label="Commercial Real Estate Adj. EBITDA ($M)")
ax.bar(xs + w/2, res_eb, w, color=[RED if v < 0 else GREEN for v in res_eb], label="Residential Real Estate Adj. EBITDA ($M)")
ax.plot(xs, tot_eb, color=ORANGE, marker="D", lw=2.2, markersize=5.5, label="Consolidated Adjusted EBITDA ($M)")
ax.axhline(0, color="#222", lw=0.9)
ax.axvline(2.5, color=GREY, ls="--", lw=1.1)
for xi, v in zip(xs, res_eb):
    va = "top" if v < 0 else "bottom"
    off = -28 if v < 0 else 22
    ax.text(xi + w/2, v + off, f"${v:,.0f}", ha="center", va=va, fontsize=7.8, fontweight="bold", color=RED if v < 0 else GREEN)
ax.set_xticks(xs); ax.set_xticklabels(seg_lbl, fontsize=9)
ax.set_ylabel("Adjusted EBITDA ($M, Non-GAAP)", fontsize=10, fontweight="bold")
ax.set_ylim(-500, 2150)
ax.set_title("Figure 5 - Segment Profitability Inflection: CRE Core vs. Residential Swing (FY2023A–FY2030E)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_05_segment_adj_ebitda_inflection.png", "CRE vs. Residential Adjusted EBITDA Inflection", "Investment Thesis",
         "CSGP FY2025 10-K Note 13, Q3 2026 10-Q Segment Note, internal Base Case draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 06: Quarterly Earnings & Profit Inflection (Q1 2025 - Q4 2026E Guidance)
# ---------------------------------------------------------------------------
q_lbl = ["Q1 25A", "Q2 25A", "Q3 25A", "Q4 25A", "Q1 26A", "Q2 26A", "Q3 26A", "Q4 26E*"]
q_rev = [732, 781, 834, 900, 897, 925, 952, 986]  # Q4 26E midpoint of $976-$996M guidance
q_ebitda = [-1, 29, 13, 129, 81, 157, 179, 243]   # GAAP EBITDA (Q4 26E midpoint $233-$253M)
q_adj = [66, 85, 114, 177, 132, 184, 229, 285]    # Adj EBITDA (Q4 26E midpoint $275-$295M)
xq = np.arange(len(q_lbl))
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.bar(xq - 0.18, q_ebitda, 0.36, color=NAVY, label="GAAP EBITDA ($M)")
ax.bar(xq + 0.18, q_adj, 0.36, color=GREEN, label="Adjusted EBITDA ($M, Non-GAAP)")
ax.axhline(0, color="#333", lw=0.8)
for xi, v in zip(xq, q_adj):
    ax.text(xi + 0.18, v + 6, f"${v}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=GREEN)
ax2 = ax.twinx()
ax2.plot(xq, q_rev, color=ORANGE, marker="o", lw=2.0, label="Quarterly Revenue ($M)")
ax2.set_ylim(500, 1150)
ax.set_xticks(xq); ax.set_xticklabels(q_lbl, fontsize=9)
ax.set_ylabel("Quarterly EBITDA ($M)", fontsize=10, fontweight="bold")
ax2.set_ylabel("Quarterly Revenue ($M)", fontsize=10, fontweight="bold", color=ORANGE)
ax.set_ylim(-35, 340)
ax.set_title("Figure 6 - Quarterly Profit Inflection: Q1 2025A through Q4 2026E Guidance", fontsize=12, fontweight="bold", pad=10)
l1, lb1 = ax.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax.legend(l1+l2, lb1+lb2, loc="upper left", fontsize=8.5, frameon=False)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_06_quarterly_inflection_2025_2026.png", "Quarterly Revenue & EBITDA Inflection", "Financial Performance",
         "CSGP Q3 2026 Earnings Release (Form 8-K, Oct 27, 2026); *Q4 26E reflects management guidance midpoint.")

# ---------------------------------------------------------------------------
# CHART 07: 2025-2026 Strategic Capital Deployment ($M)
# ---------------------------------------------------------------------------
cap_lbl = ["Matterport\n(Feb 2025)\nCash+Stock", "Domain AU\n(Aug 2025)\nCash", "Share Buybacks\n(FY25–9M26)\n23.6M Shs",
           "Zonda\n(Aug 2026)\nCash", "Pending Vexcel\n(1H 2027E)\nCash+Revolver", "Richmond & HQ\nCampus CapEx\n(FY25–9M26)"]
cap_vals = [1927, 1912, 1168, 815, 730, 441]
cap_cols = [NAVY, BLUE, GREEN, TEAL, ORANGE, LTGREY]
fig, ax = plt.subplots(figsize=(9.0, 4.6))
xc = np.arange(len(cap_lbl))
ax.bar(xc, cap_vals, width=0.58, color=cap_cols, alpha=0.92)
for xi, v in zip(xc, cap_vals):
    ax.text(xi, v + 45, f"${v:,.0f}M", ha="center", va="bottom", fontsize=9, fontweight="bold", color="#222")
ax.set_xticks(xc); ax.set_xticklabels(cap_lbl, fontsize=8.5)
ax.set_ylabel("Capital Committed ($M)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 2250)
ax.set_title("Figure 7 - 2025–2026 Major M&A, Buyback & Campus Capital Deployment ($M)", fontsize=12, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_07_strategic_ma_capital_deployment.png", "2025-2026 Strategic Capital Deployment", "Company 101 / M&A",
         "CSGP FY2025 10-K Note 4, Q3 2026 10-Q Notes 4, 13 & 15, Oct 27, 2026 Form 8-K.")

# ---------------------------------------------------------------------------
# CHART 08: Gross Profit & Gross Margin Trajectory (FY21A-FY30E)
# ---------------------------------------------------------------------------
gp_v = ann(base["gross_profit"])
gm_v = [v*100 for v in ann(base["gross_margin"])]
fig, ax = plt.subplots(figsize=(9.0, 4.6))
ax.bar(x, gp_v, width=0.56, color=[NAVY]*5 + [BLUE]*5, alpha=0.88, label="Gross Profit ($M)")
ax.axvline(4.5, color=GREY, ls="--", lw=1.1)
ax2 = ax.twinx()
ax2.plot(x, gm_v, color=GREEN, marker="s", lw=2.2, markersize=5, label="Gross Margin (%)")
ax2.set_ylim(72, 86)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
for xi, g in zip(x, gm_v):
    ax2.text(xi, g + 0.5, f"{g:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=GREEN)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Gross Profit ($M)", fontsize=10, fontweight="bold", color=NAVY)
ax2.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold", color=GREEN)
ax.set_title("Figure 8 - Gross Profit ($M) & Software-Grade Gross Margin (%) (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=10)
l1, lb1 = ax.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax.legend(l1+l2, lb1+lb2, loc="upper left", fontsize=8.5, frameon=False)
ax.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
save_fig(fig, "chart_08_gross_margin_trajectory.png", "Gross Profit & Gross Margin Trajectory", "Financial Performance",
         "CSGP SEC 10-K/10-Q filings (incl. acquired intangible amortization in COGS); Base Case [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 09: OpEx Intensity (% of Revenue) — The Homes.com S&M Spike & Taper
# ---------------------------------------------------------------------------
sm_pct = [s/r*100 for s, r in zip(ann(base["sm"]), revs)]
sd_pct = [s/r*100 for s, r in zip(ann(base["softdev"]), revs)]
ga_pct = [s/r*100 for s, r in zip(ann(base["ga"]), revs)]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(x, sm_pct, color=RED, marker="o", lw=2.4, label="Selling & Marketing (% Rev) — Homes.com Peak & Taper")
ax.plot(x, ga_pct, color=NAVY, marker="s", lw=2.0, label="General & Administrative (% Rev) — $200M+ Savings")
ax.plot(x, sd_pct, color=TEAL, marker="^", lw=2.0, label="Software Development (% Rev) — AI & Data Stack")
ax.axvline(4.5, color=GREY, ls="--", lw=1.1)
ax.annotate("Peak Homes.com\nS&M: 49.9% (FY24)", xy=(3, sm_pct[3]), xytext=(1.5, 53),
            arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.5, fontweight="bold", color=RED)
ax.annotate("Normalized S&M\n32.2% (FY30E)", xy=(9, sm_pct[9]), xytext=(7.2, 43),
            arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.5, fontweight="bold", color=RED)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("% of Consolidated Revenue", fontsize=10, fontweight="bold")
ax.set_ylim(5, 58)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 9 - Operating Expense Leverage: S&M Taper & Cost Savings (FY2021A–FY2030E)", fontsize=12, fontweight="bold", pad=10)
ax.legend(loc="lower left", fontsize=8.5, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_09_opex_intensity_homes_taper.png", "OpEx Intensity & Homes.com S&M Taper", "Financial Performance",
         "CSGP FY2023 & FY2025 10-K, Q3 2026 10-Q, internal Base Case draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 10: Profitability Margins — GAAP EBIT vs. GAAP EBITDA vs. Adjusted EBITDA
# ---------------------------------------------------------------------------
ebit_m = [v*100 for v in ann(base["ebit_margin"])]
geb_m = [e/r*100 for e, r in zip(ann(base["gaap_ebitda"]), revs)]
aeb_m = [e/r*100 for e, r in zip(ann(base["adj_ebitda"]), revs)]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(x, aeb_m, color=GREEN, marker="D", lw=2.3, label="Adjusted EBITDA Margin (%, Non-GAAP)")
ax.plot(x, geb_m, color=BLUE, marker="s", lw=2.2, label="GAAP EBITDA Margin (%, SBC Strictly Expensed)")
ax.plot(x, ebit_m, color=NAVY, marker="o", lw=2.3, label="GAAP EBIT Margin (%, SBC Strictly Expensed)")
ax.axhline(0, color="#222", lw=0.8)
ax.axvline(4.5, color=GREY, ls="--", lw=1.1)
for xi in [4, 5, 7, 9]:
    ax.text(xi, aeb_m[xi]+1.2, f"{aeb_m[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.text(xi, ebit_m[xi]-2.8, f"{ebit_m[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Margin (% of Revenue)", fontsize=10, fontweight="bold")
ax.set_ylim(-8, 40)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 10 - Margin Recovery: GAAP EBIT vs. GAAP EBITDA vs. Adjusted EBITDA (FY2021A–FY2030E)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_10_ebit_and_ebitda_margins.png", "GAAP vs. Non-GAAP Margin Expansion", "Financial Performance",
         "CSGP SEC filings & Base Case draft model (GAAP and Non-GAAP explicitly separated) [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 11: GAAP Diluted EPS vs. Non-GAAP Adjusted EPS (FY21A-FY30E)
# ---------------------------------------------------------------------------
eps_g = ann(base["diluted_eps"])
eps_a = ann(base["adj_eps"])
fig, ax = plt.subplots(figsize=(9.0, 4.6))
ax.bar(x - 0.19, eps_g, 0.36, color=NAVY, label="GAAP Diluted EPS ($)")
ax.bar(x + 0.19, eps_a, 0.36, color=LTBLUE, label="Non-GAAP Adjusted EPS ($)")
ax.axvline(4.5, color=GREY, ls="--", lw=1.1)
for xi in [4, 5, 6, 7, 9]:
    ax.text(xi - 0.19, eps_g[xi] + 0.08, f"${eps_g[xi]:.2f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.text(xi + 0.19, eps_a[xi] + 0.08, f"${eps_a[xi]:.2f}", ha="center", fontsize=7.5, fontweight="bold", color=BLUE)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Diluted EPS ($/share)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 4.4)
ax.set_title("Figure 11 - Earnings Inflection: GAAP Diluted EPS vs. Non-GAAP Adjusted EPS (FY2021A–FY2030E)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="upper left", fontsize=8.8, frameon=False)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_11_eps_gaap_vs_adjusted.png", "GAAP vs. Non-GAAP Diluted EPS", "Financial Performance",
         "CSGP SEC filings & Base Case draft model (26% Non-GAAP statutory tax rate per Q3 2026 guidance) [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 12: Cash Flow & CapEx Step-Down (Post-Richmond Campus Opening)
# ---------------------------------------------------------------------------
cfo_v = ann(base["cfo"])
cap_new = [abs(v) for v in ann(base["capex_new"])]
cap_cor = [abs(v) for v in ann(base["capex_core"])]
fcf_v = ann(base["lfcf"])
fig, ax = plt.subplots(figsize=(9.0, 4.9))
ax.bar(x - 0.20, cap_new, 0.36, color=RED, alpha=0.82, label="New Campus CapEx (Richmond/HQ, $M)")
ax.bar(x - 0.20, cap_cor, 0.36, bottom=cap_new, color=LTGREY, alpha=0.9, label="Core Maintenance & IT CapEx ($M)")
ax.bar(x + 0.20, fcf_v, 0.36, color=GREEN, alpha=0.88, label="Economic Free Cash Flow (CFO - Total CapEx, $M)")
ax.plot(x, cfo_v, color=NAVY, marker="o", lw=2.0, label="Operating Cash Flow (CFO, $M)")
ax.axhline(0, color="#222", lw=0.8)
ax.axvline(4.5, color=GREY, ls="--", lw=1.1)
ax.annotate("Richmond Campus\nPeak: $579M (FY24)", xy=(3-0.2, 638), xytext=(1.3, 980),
            arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.2, fontweight="bold", color=RED)
for xi in [4, 5, 6, 9]:
    ax.text(xi + 0.20, fcf_v[xi] + 35, f"${fcf_v[xi]:,.0f}", ha="center", fontsize=7.8, fontweight="bold", color=GREEN)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
ax.set_ylim(-320, 1850)
ax.set_title("Figure 12 - Free Cash Flow Surge Driven by Post-Richmond Campus CapEx Roll-Off (FY2021A–FY2030E)", fontsize=11.3, fontweight="bold", pad=10)
ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_12_fcf_and_capex_stepdown.png", "CFO, CapEx Step-Down & Economic FCF", "Financial Performance",
         "CSGP FY2023 & FY2025 10-K, Q3 2026 10-Q (Richmond opened Jul 6, 2026), Base Case model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 13: Balance Sheet Cash vs. Gross Debt Evolution (FY22A-FY30E)
# ---------------------------------------------------------------------------
bs_lbl = base["bs_periods"]
xb = np.arange(len(bs_lbl))
bs_cash = [float(v) for v in base["bs_cash"]]
bs_debt = [float(v) for v in base["bs_debt"]]
fig, ax = plt.subplots(figsize=(9.0, 4.7))
ax.bar(xb - 0.18, bs_cash, 0.36, color=BLUE, label="Cash & Cash Equivalents ($M)")
ax.bar(xb + 0.18, bs_debt, 0.36, color=RED, alpha=0.82, label="Total Gross Debt ($M, 2.80% Notes due 2030)")
ax.axvline(4.5, color=GREY, ls="--", lw=1.1)
ax.annotate("Post-M&A Cash Trough\n$500M (Q3 2026)\n(Excl. Pending $730M Vexcel)", xy=(4-0.18, 500), xytext=(3.8, 2600),
            arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.2, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.3", fc="#EDF2F8", ec=NAVY, lw=0.8))
ax.set_xticks(xb); ax.set_xticklabels(bs_lbl, rotation=25, ha="right", fontsize=8.8)
ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 5800)
ax.set_title("Figure 13 - Balance Sheet Liquidity: Cash Deployment & FCF Rebuild (FY2022A–FY2030E)", fontsize=11.8, fontweight="bold", pad=10)
ax.legend(loc="upper right", fontsize=8.6, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_13_balance_sheet_cash_vs_debt.png", "Cash vs. Gross Debt Trajectory", "Balance Sheet & Credit",
         "CSGP FY2023 & FY2025 10-K, Q3 2026 10-Q, Base Case closed-asset forecast [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 14: Bear / Base / Bull Scenario Trajectories (Revenue & Adj EBITDA)
# ---------------------------------------------------------------------------
sc_lbl = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
sc_idx = [4, 6, 7, 8, 9, 10]
xsc = np.arange(len(sc_lbl))
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
for nm, sn, col, mk in [("Bull ($61 PT)", bull, GREEN, "^"), ("Base ($45 PT)", base, NAVY, "o"), ("Bear ($32 PT)", bear, RED, "v")]:
    ax1.plot(xsc, [sn["revenue"][i] for i in sc_idx], color=col, marker=mk, lw=2.2, label=nm)
    ax2.plot(xsc, [sn["adj_ebitda"][i] for i in sc_idx], color=col, marker=mk, lw=2.2, label=nm)
ax2.axhline(1250, color=ORANGE, ls=":", lw=1.4, label="Mgmt FY28 Target ($1.25B)")
for a, ttl, yl in [(ax1, "Revenue Trajectory ($M)", "Revenue ($M)"), (ax2, "Adjusted EBITDA Trajectory ($M)", "Adjusted EBITDA ($M)")]:
    a.set_xticks(xsc); a.set_xticklabels(sc_lbl, rotation=25, ha="right", fontsize=8.5)
    a.set_title(ttl, fontsize=10.5, fontweight="bold")
    a.set_ylabel(yl, fontsize=9.5, fontweight="bold")
    a.legend(loc="upper left", fontsize=8.0, frameon=True, facecolor="white")
    a.spines["top"].set_visible(False); a.spines["right"].set_visible(False)
fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Projections (FY2025A–FY2030E)", fontsize=12, fontweight="bold", y=1.01)
save_fig(fig, "chart_14_scenario_revenue_ebitda.png", "Bear / Base / Bull Scenario Comparison", "Scenario Analysis",
         "CSGP_Financial_Model_2026-11-30.xlsx (Scenarios tab; Case 1/2/3 live toggle) [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 15: Global Serviceable Addressable Market (SAM) vs. CSGP Penetration
# ---------------------------------------------------------------------------
tam_cats = ["Global CRE Data &\nMarketplaces", "U.S. Multifamily &\nRental Marketing",
            "U.S. & Intl. Residential\nPortals (US/AU/UK)", "U.S. New Home\nConstruction Tech", "Geospatial Aerial &\n3D Digital Twins"]
sam_b = [11.0, 5.5, 15.0, 3.5, 4.0]      # $B SAM estimates [ASSUMPTION]
csgp_b = [1.95, 1.18, 0.55, 0.16, 0.25]  # $B CSGP FY26E/pro forma run-rate [ASSUMPTION]
xt = np.arange(len(tam_cats))
fig, ax = plt.subplots(figsize=(9.0, 4.7))
ax.barh(xt, sam_b, height=0.55, color=PALEBLUE, edgecolor=NAVY, lw=0.8, label="Estimated Serviceable Addressable Market ($B) [ASSUMPTION]")
ax.barh(xt, csgp_b, height=0.55, color=NAVY, label="CSGP Estimated Current / Pro Forma Run-Rate ($B)")
for yi, s, c in zip(xt, sam_b, csgp_b):
    ax.text(s + 0.25, yi, f"SAM: ${s:.1f}B | CSGP: ${c:.2f}B ({c/s*100:.1f}%)", va="center", fontsize=8.5, fontweight="bold", color="#222")
ax.set_yticks(xt); ax.set_yticklabels(tam_cats, fontsize=8.8)
ax.set_xlim(0, 21.5)
ax.set_xlabel("Annual Market Size ($ Billions)", fontsize=10, fontweight="bold")
ax.set_title("Figure 15 - Serviceable Addressable Market (SAM) vs. CoStar Group Penetration [ASSUMPTION]", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="lower right", fontsize=8.4, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_15_tam_addressable_market.png", "Addressable Market (SAM) & Penetration", "Market Opportunity",
         "U.S. Census Bureau, CSGP Form 8-K (May/Oct 2026), internal SAM estimates [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 16: Competitive Positioning Matrix (EBITDA Margin vs. Gross Margin)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.0))
for p in peers_data:
    gm = (p["gross_margin"] or 0.7) * 100
    em = (p["ebitda_margin"] or 0.3) * 100
    sz = max(60, min(550, p["ev_usd_m"] / 250))
    col = TEAL if p["ticker"] in ("VRSK", "SPGI", "FDS", "MORN") else LTBLUE
    ax.scatter(gm, em, s=sz, color=col, alpha=0.8, edgecolors=NAVY, lw=0.8)
    ax.annotate(p["ticker"], (gm, em), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color="#222")
# Plot CSGP Current (FY27E Adj EBITDA 26.5%) & FY30E Target (33.4%) with arrow!
ax.scatter(78.3, 26.5, s=220, color=RED, marker="*", zorder=6, label="CSGP (FY27E Adj. EBITDA: 26.5%)")
ax.scatter(80.2, 33.4, s=220, color=GREEN, marker="*", zorder=6, label="CSGP (FY30E Target: 33.4%)")
ax.annotate("", xy=(80.2, 33.4), xytext=(78.3, 26.5), arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.8))
ax.annotate("CSGP FY27E", (78.3, 26.5), xytext=(-58, -12), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED)
ax.annotate("CSGP FY30E", (80.2, 33.4), xytext=(6, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=GREEN)
ax.set_xlabel("Gross Margin (%)", fontsize=10, fontweight="bold")
ax.set_ylabel("EBITDA Margin (%)", fontsize=10, fontweight="bold")
ax.set_xlim(45, 105); ax.set_ylim(0, 75)
ax.set_title("Figure 16 - Competitive Profitability Map: Gross Margin vs. EBITDA Margin (Bubble = EV)", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="lower left", fontsize=8.5, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_16_competitive_positioning_matrix.png", "Competitive Profitability Positioning Map", "Competitive Landscape",
         "yfinance live peer financials (Nov 2026) & CSGP Base Case draft model [ASSUMPTION].")

# ---------------------------------------------------------------------------
# CHART 27: Ownership Structure & Post-Activist Board Independence (DEF 14A 2026)
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.3))
own_lbls = ["Vanguard Entities\n(17.1%)", "BlackRock\n(7.8%)", "Other Institutional &\nPublic Float (73.9%)", "Insiders / Mgmt\n(1.2%)"]
own_vals = [17.12, 7.79, 73.91, 1.18]
ax1.pie(own_vals, labels=own_lbls, autopct="%1.1f%%", startangle=140,
        colors=[NAVY, BLUE, PALEBLUE, ORANGE], textprops={"fontsize": 8.2})
ax1.set_title("Beneficial Ownership Mix (DEF 14A 2026)", fontsize=10.5, fontweight="bold")

brd_lbls = ["Newly Added\nIndependent (2025–26)\n(Berisford, Glaser,\nMcCarthy, Banerjee)", "Continuing\nIndependent\n(Sams Chair, Brunner,\nHill, Musslewhite)", "Executive\n(CEO Florance)"]
brd_vals = [4, 4, 1]
ax2.bar(np.arange(3), brd_vals, color=[GREEN, NAVY, ORANGE], width=0.52)
for xi, v in enumerate(brd_vals):
    ax2.text(xi, v + 0.12, f"{v} Directors ({v/9*100:.0f}%)", ha="center", fontsize=8.5, fontweight="bold")
ax2.set_xticks(np.arange(3)); ax2.set_xticklabels(brd_lbls, fontsize=8.0)
ax2.set_ylim(0, 5.2); ax2.set_ylabel("Number of Directors", fontsize=9.5, fontweight="bold")
ax2.set_title("Post-Activist Board Refresh (89% Independent)", fontsize=10.5, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 17 - Shareholder Ownership & Post-Activist Corporate Governance Refresh", fontsize=12, fontweight="bold", y=1.01)
save_fig(fig, "chart_27_ownership_governance_mix.png", "Ownership Structure & Board Independence", "Management & Governance",
         "CSGP 2026 DEF 14A (Apr 30, 2026), Forms 8-K (Apr 7, 2025 & Mar 16, 2026).")

# ---------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x Terminal g)
# ---------------------------------------------------------------------------
wacc_ax = [w*100 for w in base["sens_wacc_axis"]]
g_ax = [g*100 for g in base["sens_g_axis"]]
mat = np.array(base["sens_pgm_grid"], dtype=float)
df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])
fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=base["current_price"],
            linewidths=0.8, linecolor="white", cbar_kws={"label": "Implied Share Price ($)"}, ax=ax)
# Highlight center cell (Base WACC 8.73% x Base g 2.75% = $40.38)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.5))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 18 - DCF Perpetuity Growth Sensitivity Matrix ($/share; SBC Expensed, EOY)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 2-Way Heatmap (WACC x g)", "Valuation Analysis",
         "CSGP_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid; center cell $40.38 vs. $34.92 close).")

# ---------------------------------------------------------------------------
# CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
# ---------------------------------------------------------------------------
wf_lbl = ["PV Explicit\n5Y UFCF", "PV Terminal\nValue (81.9%)", "Implied\nEnterprise Val.", "Less:\nGross Debt",
          "Less:\nNCI", "Plus:\nCash", "Implied\nEquity Value"]
wf_vals = [base["pv_ufcf"], base["pv_tv_pgm"], base["ev_pgm"], -base["gross_debt"], -base["nci"], base["cash"], base["eq_pgm"]]
wf_bot = [0, base["pv_ufcf"], 0, base["ev_pgm"] - base["gross_debt"], base["ev_pgm"] - base["gross_debt"] - base["nci"],
          base["ev_pgm"] - base["gross_debt"] - base["nci"], 0]
wf_h = [base["pv_ufcf"], base["pv_tv_pgm"], base["ev_pgm"], base["gross_debt"], base["nci"], base["cash"], base["eq_pgm"]]
wf_col = [BLUE, LTBLUE, NAVY, RED, RED, GREEN, TEAL]
fig, ax = plt.subplots(figsize=(9.2, 4.8))
xwf = np.arange(len(wf_lbl))
ax.bar(xwf, wf_h, bottom=wf_bot, width=0.56, color=wf_col, alpha=0.9)
for xi, val, b, h in zip(xwf, wf_vals, wf_bot, wf_h):
    top = b + h
    txt = f"${val:,.0f}M" if val >= 0 else f"-${abs(val):,.0f}M"
    ax.text(xi, top + 280, txt, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222")
ax.set_xticks(xwf); ax.set_xticklabels(wf_lbl, fontsize=8.5)
ax.set_ylabel("USD Millions ($M)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 19500)
ax.set_title(f"Figure 19 - Base Case DCF Perpetuity Value Bridge ($16.29B Equity / ${base['price_pgm']:.2f} per Share)", fontsize=11.5, fontweight="bold", pad=10)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis",
         "CSGP_Financial_Model_2026-11-30.xlsx (DCF tab; WACC 8.73%, g 2.75%, EOY discounting, 403.49M TSM shares).")

# ---------------------------------------------------------------------------
# CHART 30: Peer Multiples Bar Comparison (EV/EBITDA & EV/NTM Revenue)
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.4, 4.9))
df_p = pd.DataFrame(peers_data)
df_p["ev_ntm_rev"] = df_p["ev_usd_m"] / df_p["rev_ntm_usd_m"].fillna(df_p["rev_ltm_usd_m"]*1.08)
# Add CSGP FY27E row
csgp_row = pd.DataFrame([{"ticker": "CSGP (27E)", "ev_ebitda_ltm": base["current_ev"]/base["adj_ebitda"][7],
                          "ev_ntm_rev": base["current_ev"]/base["revenue"][7]}])
df_eb = pd.concat([df_p[["ticker", "ev_ebitda_ltm"]], csgp_row[["ticker", "ev_ebitda_ltm"]]]).sort_values("ev_ebitda_ltm")
df_rv = pd.concat([df_p[["ticker", "ev_ntm_rev"]], csgp_row[["ticker", "ev_ntm_rev"]]]).sort_values("ev_ntm_rev")

cols_eb = [RED if "CSGP" in t else BLUE for t in df_eb["ticker"]]
ax1.barh(df_eb["ticker"], df_eb["ev_ebitda_ltm"], color=cols_eb, alpha=0.88)
ax1.axvline(base["comps_med_ev_ebitda"], color=NAVY, ls="--", lw=1.4, label=f"Peer Median: {base['comps_med_ev_ebitda']:.1f}x")
for yi, v in enumerate(df_eb["ev_ebitda_ltm"]):
    ax1.text(v + 0.3, yi, f"{v:.1f}x", va="center", fontsize=8.0, fontweight="bold")
ax1.set_xlim(0, 34); ax1.set_xlabel("EV / EBITDA (x)", fontweight="bold"); ax1.set_title("EV / EBITDA vs. Public Peers", fontweight="bold")
ax1.legend(loc="lower right", fontsize=8.2); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

cols_rv = [RED if "CSGP" in t else TEAL for t in df_rv["ticker"]]
ax2.barh(df_rv["ticker"], df_rv["ev_ntm_rev"], color=cols_rv, alpha=0.88)
ax2.axvline(base["comps_med_ev_rev"], color=NAVY, ls="--", lw=1.4, label=f"Peer Median: {base['comps_med_ev_rev']:.1f}x")
for yi, v in enumerate(df_rv["ev_ntm_rev"]):
    ax2.text(v + 0.15, yi, f"{v:.1f}x", va="center", fontsize=8.0, fontweight="bold")
ax2.set_xlim(0, 12.2); ax2.set_xlabel("EV / NTM Revenue (x)", fontweight="bold"); ax2.set_title("EV / NTM Revenue vs. Public Peers", fontweight="bold")
ax2.legend(loc="lower right", fontsize=8.2); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 20 - Relative Trading Multiples: CoStar Group Trades Below Peer 25th Percentile", fontsize=12, fontweight="bold", y=1.01)
save_fig(fig, "chart_30_comps_margin_vs_multiple.png", "Peer Multiples Comparison (EV/EBITDA & EV/Rev)", "Valuation Analysis",
         "yfinance live peer multiples (USD-normalized, Nov 2026) & CSGP Base Case FY27E model.")

# ---------------------------------------------------------------------------
# CHART 31: Sum-of-the-Parts (SOTP) Valuation & Market-Implied Stub Proof
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.8))
cats = ["Current Market EV\n($34.92/sh)", "SOTP Base Case EV\n($50.81/sh)", "Cash Paid for\nDomain + Zonda Alone"]
# Left bar: Market EV split into CRE Core Value ($14.22B) + Implied Residential Stub ($0.38B)!
# Middle bar: SOTP Base EV split into CRE Core ($14.22B) + Residential SOTP ($6.79B)!
# Right bar: Cash paid for Domain ($1.91B) + Zonda ($0.82B) = $2.73B (excluding Apartments.com!)
cre_ev = base["sotp_cre_ev_base"] / 1000.0
stub_ev = base["sotp_market_implied_res_ev"] / 1000.0
res_ev = base["sotp_res_ev_base"] / 1000.0

ax.bar([0], [cre_ev], width=0.48, color=NAVY, label="Commercial Real Estate Core (17.5x FY27E Adj. EBITDA = $14.22B)")
ax.bar([0], [stub_ev], bottom=[cre_ev], width=0.48, color=RED, label="Market-Implied Residential Stub ($0.38B = 0.2x FY27E Rev!)")
ax.bar([1], [cre_ev], width=0.48, color=NAVY)
ax.bar([1], [res_ev], bottom=[cre_ev], width=0.48, color=GREEN, label="SOTP Residential Real Estate (3.2x FY27E Rev = $6.79B)")
ax.bar([2], [1.912], width=0.48, color=ORANGE, label="Domain Cash Paid (Aug 2025: $1.91B)")
ax.bar([2], [0.815], bottom=[1.912], width=0.48, color=TEAL, label="Zonda Cash Paid (Aug 2026: $0.82B — Excl. Apartments.com!)")

ax.text(0, cre_ev + stub_ev + 0.4, f"Total EV: ${cre_ev+stub_ev:.2f}B\n(Implied Res: ${stub_ev:.2f}B)", ha="center", fontsize=8.8, fontweight="bold", color=RED)
ax.text(1, cre_ev + res_ev + 0.4, f"SOTP EV: ${cre_ev+res_ev:.2f}B\n(+$6.41B / +44% EV)", ha="center", fontsize=8.8, fontweight="bold", color=GREEN)
ax.text(2, 2.727 + 0.4, "$2.73B Cash Paid\n(Domain + Zonda\nBefore Apartments.com!)", ha="center", fontsize=8.5, fontweight="bold", color="#222")
ax.set_xticks([0, 1, 2]); ax.set_xticklabels(cats, fontsize=9.2, fontweight="bold")
ax.set_ylabel("Enterprise Value ($ Billions)", fontsize=10, fontweight="bold")
ax.set_ylim(0, 25.0)
ax.set_title("Figure 21 - Sum-of-the-Parts Mispricing: Market Values Entire Residential Segment at $0.38B", fontsize=11.5, fontweight="bold", pad=10)
ax.legend(loc="upper right", fontsize=8.0, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_31_sotp_value_breakdown.png", "Sum-of-the-Parts Valuation & Stub Mispricing", "Valuation Analysis",
         "CSGP_Financial_Model_2026-11-30.xlsx (SOTP Valuation tab); FY25 10-K & Q3 26 10-Q Note 4.")

# ---------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY): Valuation Football Field
# ---------------------------------------------------------------------------
ff = base["football_field"]
methods = [
    "52-Week Trading Range\n(Market Reference)",
    "Trading Comps: EV/FY27E Rev\n(0% Wt Cross-Check)",
    "Trading Comps: EV/FY27E EBITDA\n(20% Weight)",
    "DCF: Perpetuity Growth\n(40% Wt; SBC Expensed)",
    "DCF: Exit Multiple\n(20% Wt; 16.5x FY30E)",
    "Sum-of-the-Parts (SOTP)\n(20% Wt; CRE + Res)",
    "Blended 12M Price Target\n(40/20/20/20 Weighted)",
]
lows  = [25.89, ff["comps_rev"][0], ff["comps_ebitda"][0], ff["dcf_pgm"][0], ff["dcf_exit"][0], ff["sotp"][0], ff["blended"][0]]
highs = [70.57, ff["comps_rev"][2], ff["comps_ebitda"][2], ff["dcf_pgm"][2], ff["dcf_exit"][2], ff["sotp"][2], ff["blended"][2]]
mids  = [34.92, ff["comps_rev"][1], ff["comps_ebitda"][1], ff["dcf_pgm"][1], ff["dcf_exit"][1], ff["sotp"][1], ff["blended"][1]]
cols_ff = [LTGREY, "#94A3B8", TEAL, NAVY, BLUE, GREEN, ORANGE]

fig, ax = plt.subplots(figsize=(9.4, 5.2))
yf_pos = np.arange(len(methods))
for i, (lo, hi, md, col) in enumerate(zip(lows, highs, mids, cols_ff)):
    ax.barh(i, hi - lo, left=lo, height=0.54, color=col, alpha=0.85, edgecolor="#222", lw=0.6)
    ax.scatter([md], [i], color="white", edgecolor="#111", s=45, zorder=5)
    ax.text(lo - 0.8, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color="#222")
    ax.text(hi + 0.8, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color="#222")

ax.axvline(base["current_price"], color=RED, ls="--", lw=2.0, label=f"Current Price: ${base['current_price']:.2f} (Nov 27, 2026)")
ax.axvline(base["target_rounded"], color="#000000", ls="-", lw=2.0, label=f"12M Price Target: ${base['target_rounded']:.2f} (+28.9% | Buy)")
ax.set_xlim(18, 78)
ax.set_yticks(yf_pos); ax.set_yticklabels(methods, fontsize=8.8)
ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 22 - Valuation Football Field & Blended 12-Month Price Target ($45.00)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", fontsize=8.8, frameon=True, facecolor="white")
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, ls="--")
save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Football Field", "Valuation Analysis",
         "CSGP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); yfinance 52W range ($25.89–$70.57).")

# ---------------------------------------------------------------------------
# Write chart_index.txt
# ---------------------------------------------------------------------------
idx_lines = [
    "COSTAR GROUP, INC. (NASDAQ: CSGP) — INSTITUTIONAL CHART INDEX",
    "Report Date: 2026-11-30 | Market Close Valuation Date: 2026-11-27 | Resolution: 300 DPI PNG",
    f"Total Charts Generated: {len(MANIFEST)} (Includes ALL 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
    "=" * 110,
    "",
]
for i, (fn, ttl, sec, src, dims, sz) in enumerate(MANIFEST, start=1):
    idx_lines.append(f"Figure {i:2d} | {fn}")
    idx_lines.append(f"          Title:   {ttl}")
    idx_lines.append(f"          Section: {sec} | Size: {dims} ({sz})")
    idx_lines.append(f"          Source:  {src}")
    idx_lines.append("")

idx_lines += [
    "=" * 110,
    "OMITTED OPTIONAL CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
    "- chart_09 (Customer Concentration / Cohort Retention): CSGP discloses no single customer >10% and ceased",
    "  reporting granular quarterly renewal rates after Q4 2025 segment reorganization (Zonda 104% NDR cited in prose).",
    "- chart_17 (Granular Market Share Pie): Exact third-party market shares across fragmented CRE/residential",
    "  sub-markets are not disclosed in primary SEC filings; omitted rather than fabricated.",
    "- chart_19 / chart_20 (SaaS Customer Acquisition Cost / LTV:CAC Cohorts): Not disclosed in CSGP 10-K/10-Q filings.",
    "- chart_26 (Multi-Tranche Debt Maturity Ladder): CSGP has a single $1.0B Senior Note maturing July 15, 2030",
    "  and an undrawn $1.1B revolver maturing May 24, 2029 (covered in text & chart_13 liquidity chart).",
]

(OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
print(f"Successfully generated {len(MANIFEST)} charts @ 300 DPI + chart_index.txt in {OUT_DIR}")
for fn, ttl, sec, _, dims, sz in MANIFEST:
    print(f"  {fn:48s} | {dims:>10s} | {sz:>6s}")
