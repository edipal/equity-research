#!/usr/bin/env python3
"""
Task 4: Publication-Grade 300 DPI Chart Generator for NVIDIA Corporation (NASDAQ: NVDA)
Reads verified cached values directly from NVDA_Financial_Model_2026-11-28.xlsx (data_only=True)
and primary SEC / S&P Global Market Intelligence datasets as of 2026-11-28.
Saves 18 PNG charts + chart_index.txt in research/companies/NVDA/reports/charts/.
"""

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

MODEL_PATH = Path("research/companies/NVDA/models/NVDA_Financial_Model_2026-11-28.xlsx")
OUT_DIR = Path("research/companies/NVDA/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
NV_GREEN = "#76B900"
ORANGE = "#ED7D31"
RED = "#C00000"
GRAY = "#7F7F7F"
DARK = "#262626"
BG_SOFT = "#F7F9FC"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.alpha"] = 0.35

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

# Extract annual series (Cols B, C, D, F, G, H, I, J, K = FY24A, FY25A, FY26A, FY27E..FY32E — skipping LTM col E for clean annual trend!)
ANN_COLS = [2, 3, 4, 6, 7, 8, 9, 10, 11]
ANN_LABELS = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "FY32E"]
LAST_ACT_IDX = 2  # FY26A

def read_row(ws, row, cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

rev_tot = np.array(read_row(ws_is, 5, ANN_COLS)) / 1000.0  # $B
rev_dc = np.array(read_row(ws_rev, 6, ANN_COLS)) / 1000.0
rev_edge = np.array(read_row(ws_rev, 9, ANN_COLS)) / 1000.0
rev_yoy = [None] + [(rev_tot[i] / rev_tot[i - 1] - 1) * 100 for i in range(1, len(rev_tot))]

geo_us = np.array(read_row(ws_rev, 27, ANN_COLS)) / 1000.0
geo_tw = np.array(read_row(ws_rev, 28, ANN_COLS)) / 1000.0
geo_cn = np.array(read_row(ws_rev, 29, ANN_COLS)) / 1000.0
geo_ot = np.array(read_row(ws_rev, 30, ANN_COLS)) / 1000.0

gm_pct = np.array(read_row(ws_is, 9, ANN_COLS)) * 100.0
opm_pct = np.array(read_row(ws_is, 16, ANN_COLS)) * 100.0
ebitda_pct = np.array(read_row(ws_is, 37, ANN_COLS)) * 100.0
rd_pct = np.array(read_row(ws_is, 11, ANN_COLS)) * 100.0
sga_pct = np.array(read_row(ws_is, 13, ANN_COLS)) * 100.0

ebitda_b = np.array(read_row(ws_is, 36, ANN_COLS)) / 1000.0
eps_dil = np.array(read_row(ws_is, 31, ANN_COLS))
fcf_b = np.array(read_row(ws_cf, 20, ANN_COLS)) / 1000.0
buybacks_b = -np.array(read_row(ws_cf, 27, ANN_COLS)) / 1000.0
dividends_b = -np.array(read_row(ws_cf, 28, ANN_COLS)) / 1000.0

dso = np.array(read_row(ws_bs, 36, ANN_COLS))
dio = np.array(read_row(ws_bs, 37, ANN_COLS))
dpo = np.array(read_row(ws_bs, 38, ANN_COLS))
ccc = dso + dio - dpo

current_px = float(ws_wacc["B6"].value)
target_px = float(ws_val["B15"].value)

charts_meta = []

def save_fig(fig, fname, title, section, source):
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    charts_meta.append((fname, title, section, source))


# ---------------------------------------------------------------------------
# CHART 01: Stock Price Performance (24M Monthly NVDA vs. SPY + Nov 2026 Event Callouts)
# Verified Digrin monthly adjusted prices (Nov 2024–Oct 2026) + S&P Global Nov 27, 2026 close
# ---------------------------------------------------------------------------
dates_24m = [
    "Nov 24", "Dec 24", "Jan 25", "Feb 25", "Mar 25", "Apr 25", "May 25", "Jun 25",
    "Jul 25", "Aug 25", "Sep 25", "Oct 25", "Nov 25", "Dec 25", "Jan 26", "Feb 26",
    "Mar 26", "Apr 26", "May 26", "Jun 26", "Jul 26", "Aug 26", "Sep 26", "Oct 26",
    "Nov 20*", "Nov 27"
]
nvda_px = [
    138.25, 134.29, 120.07, 124.92, 108.38, 108.92, 135.13, 157.99,
    177.87, 174.18, 186.58, 202.49, 177.00, 186.50, 191.13, 177.19,
    174.40, 199.57, 211.14, 200.09, 200.75, 220.78, 228.38, 204.64,
    125.53, 150.49
]
spy_px = [
    602.55, 586.08, 601.82, 594.18, 559.39, 554.54, 589.39, 617.85,
    632.08, 645.05, 666.18, 682.06, 683.39, 681.92, 691.97, 685.99,
    650.34, 718.66, 756.48, 746.77, 747.03, 767.05, 762.63, 755.72,
    689.81, 728.32
]
nvda_idx = np.array(nvda_px)
spy_rebased = np.array(spy_px) / spy_px[0] * nvda_px[0]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(dates_24m))
ax.plot(x, nvda_idx, color=NAVY, linewidth=2.4, marker="o", markersize=3.5, label="NVDA Share Price ($)")
ax.plot(x, spy_rebased, color=GRAY, linewidth=1.6, linestyle="--", label="S&P 500 (SPY, Rebased to NVDA)")
ax.axhline(target_px, color=GREEN, linestyle=":", linewidth=1.6, label=f"12M Price Target: ${target_px:.0f}")
ax.fill_between(x, nvda_idx, spy_rebased, where=(nvda_idx >= spy_rebased), color=LTBLUE, alpha=0.12)
ax.annotate("52W High: $243.37\n(Oct 6, 2026)", xy=(22.3, 228.38), xytext=(15.5, 232),
            arrowprops=dict(arrowstyle="->", color=DARK, lw=1.0), fontsize=8.5, fontweight="bold", color=DARK)
ax.annotate("CEO Exit Low\n$125.53 (Nov 20)\nIntraday $124.50", xy=(24, 125.53), xytext=(17.2, 114),
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.1), fontsize=8.2, fontweight="bold", color=RED)
ax.annotate(f"Nov 27 Close\n${current_px:.2f}", xy=(25, 150.49), xytext=(21.5, 156),
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.1), fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(x[::2])
ax.set_xticklabels([dates_24m[i] for i in range(0, len(dates_24m), 2)], rotation=35, ha="right", fontsize=8.5)
ax.set_ylabel("Share Price (USD)", fontsize=10.5, fontweight="bold")
ax.set_ylim(95, 260)
ax.set_title("Figure 1 - NVIDIA (NVDA) 24-Month Stock Price Performance vs. S&P 500 (Nov 2024 – Nov 2026)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_01_stock_price_performance.png", "Figure 1 - NVDA 24M Stock Price Performance vs. S&P 500", "Page 1 Summary",
         "S&P Global Market Intelligence / Stock Analysis & Digrin monthly closes through Nov 27, 2026 (*Nov 20 CEO-absence close shown).")


# ---------------------------------------------------------------------------
# CHART 02: Total Consolidated Revenue & YoY Growth (FY24A–FY32E)
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ANN_LABELS))
bar_colors = [NAVY]*3 + [BLUE]*6
bars = ax1.bar(x, rev_tot, width=0.58, color=bar_colors, alpha=0.9, label="Total Revenue ($B)")
ax1.axvline(LAST_ACT_IDX + 0.5, color=GRAY, linestyle="--", linewidth=1.1)
ax1.text(LAST_ACT_IDX + 0.65, rev_tot.max()*0.96, "Projected [ASSUMPTION] →", fontsize=8.5, color=GRAY, fontweight="bold")
for i, v in enumerate(rev_tot):
    ax1.text(i, v + 14, f"${v:.0f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
ax1.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, rev_tot.max()*1.18)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)

ax2 = ax1.twinx()
valid_x = x[1:]
valid_g = [rev_yoy[i] for i in range(1, len(rev_yoy))]
ax2.plot(valid_x, valid_g, color=ORANGE, linewidth=2.2, marker="o", markersize=5.5, label="YoY Growth (%)")
for xi, gv in zip(valid_x, valid_g):
    ax2.text(xi, gv + 5, f"{gv:.0f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=ORANGE)
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, max(valid_g)*1.28)
ax2.grid(False)
ax1.set_title("Figure 2 - Consolidated Revenue & YoY Growth Trajectory (FY2024A–FY2032E, Base Case)", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_02_revenue_growth.png", "Figure 2 - Consolidated Revenue & YoY Growth (FY24A–FY32E)", "Financial Performance",
         "NVIDIA FY2026 Form 10-K, Q3 FY2027 Form 8-K, internal draft model [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY ⭐): Revenue by Market Platform Stacked Area
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ANN_LABELS))
ax.stackplot(x, rev_dc, rev_edge, labels=["Data Center (Hyperscale + ACIE)", "Edge Computing (Gaming, ProViz, Auto, Robotics)"],
             colors=[NAVY, NV_GREEN], alpha=0.88)
ax.axvline(LAST_ACT_IDX, color="#404040", linestyle="--", linewidth=1.2)
ax.text(LAST_ACT_IDX + 0.15, rev_tot.max()*0.93, "Projected [ASSUMPTION] →", fontsize=8.8, color="#404040", fontweight="bold")
for i in [0, 2, 3, 4, 8]:
    dc_share = rev_dc[i] / rev_tot[i] * 100
    ax.annotate(f"${rev_tot[i]:.0f}B\n({dc_share:.0f}% DC)", xy=(i, rev_tot[i]), xytext=(i, rev_tot[i] + 22),
                ha="center", fontsize=8.3, fontweight="bold", color=DARK)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, rev_tot.max()*1.18)
ax.set_title("Figure 3 - Revenue by Market Platform: Data Center vs. Edge Computing (FY2024A–FY2032E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9.0)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Market Platform Stacked Area", "Financial Performance",
         "NVIDIA FY2026 10-K Note 16 (recast to FY27 platform basis), Q3 FY27 Form 8-K, internal draft model [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY ⭐): Revenue by Geography Stacked Bar
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ANN_LABELS))
w = 0.60
ax.bar(x, geo_us, w, label="United States", color=NAVY)
ax.bar(x, geo_tw, w, bottom=geo_us, label="Taiwan (incl. ODM pass-through to US/EU)", color=BLUE)
ax.bar(x, geo_cn, w, bottom=geo_us + geo_tw, label="China (incl. Hong Kong)", color=ORANGE)
ax.bar(x, geo_ot, w, bottom=geo_us + geo_tw + geo_cn, label="Other (Europe, APAC, Sovereign)", color=GREEN)
ax.axvline(LAST_ACT_IDX + 0.5, color=GRAY, linestyle="--", linewidth=1.1)
ax.text(LAST_ACT_IDX + 0.65, rev_tot.max()*0.95, "Projected [ASSUMPTION] →", fontsize=8.5, color=GRAY, fontweight="bold")
for i, v in enumerate(rev_tot):
    us_sh = geo_us[i] / v * 100
    ax.text(i, v + 12, f"${v:.0f}B\n({us_sh:.0f}% US)", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, rev_tot.max()*1.20)
ax.set_title("Figure 4 - Revenue by Geography (Direct Customer Headquarters Basis, FY2024A–FY2032E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography Stacked Bar", "Financial Performance",
         "NVIDIA FY2026 10-K Note 16 (76% of FY26 Taiwan DC attributed to US/EU end customers), Q3 FY27 8-K, internal model [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 05: Data Center Sub-Platform Mix (Hyperscale vs ACIE, LTM–FY32E) & FY24-FY26 Compute/Net
# ---------------------------------------------------------------------------
dc_cols_sub = [5, 6, 7, 8, 9, 10, 11]  # LTM, FY27E..FY32E
dc_sub_lbls = ["LTM Q3\nFY27", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "FY32E"]
hs_b = np.array(read_row(ws_rev, 17, dc_cols_sub)) / 1000.0
acie_b = np.array(read_row(ws_rev, 18, dc_cols_sub)) / 1000.0

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6), gridspec_kw={"width_ratios": [1.5, 1.0]})
x1 = np.arange(len(dc_sub_lbls))
ax1.bar(x1, hs_b, width=0.58, color=NAVY, label="Hyperscale")
ax1.bar(x1, acie_b, width=0.58, bottom=hs_b, color=LTBLUE, label="ACIE (Neoclouds, Labs, Sovereign, Ent.)")
for i in range(len(x1)):
    tot = hs_b[i] + acie_b[i]
    pct_acie = acie_b[i] / tot * 100
    ax1.text(i, tot + 12, f"${tot:.0f}B\n({pct_acie:.0f}% ACIE)", ha="center", va="bottom", fontsize=7.5, fontweight="bold")
ax1.set_xticks(x1)
ax1.set_xticklabels(dc_sub_lbls, fontsize=8.5)
ax1.set_ylabel("Data Center Revenue ($B)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, (hs_b + acie_b).max()*1.22)
ax1.set_title("Data Center: Hyperscale vs. ACIE Mix", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

# Right panel: FY24A–FY26A Compute vs Networking actuals (from 10-K Note 16)
yrs_h = ["FY24A", "FY25A", "FY26A"]
comp_h = np.array([38.95, 102.20, 162.36])
net_h = np.array([8.58, 12.99, 31.38])
x2 = np.arange(3)
ax2.bar(x2, comp_h, width=0.52, color=NAVY, label="DC Compute")
ax2.bar(x2, net_h, width=0.52, bottom=comp_h, color=NV_GREEN, label="DC Networking")
for i in range(3):
    ax2.text(i, comp_h[i] + net_h[i] + 4, f"${comp_h[i]+net_h[i]:.1f}B\n(Net: ${net_h[i]:.1f}B)", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
ax2.set_xticks(x2)
ax2.set_xticklabels(yrs_h, fontsize=9)
ax2.set_ylim(0, 235)
ax2.set_title("Historical Compute vs. Networking (+142% FY26)", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 5 - Data Center Revenue Architecture: Hyperscale/ACIE Expansion & Networking Attach", fontsize=12, fontweight="bold", y=1.01)
plt.tight_layout(rect=(0, 0.04, 1, 0.97))
save_fig(fig, "chart_05_datacenter_mix_hyperscale_acie.png", "Figure 5 - Data Center Hyperscale vs. ACIE & Networking Mix", "Company 101 & Segments",
         "NVIDIA FY2026 Form 10-K Note 16, Q2 FY27 10-Q, Q3 FY27 Form 8-K, internal draft model [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 06: Quarterly Revenue Ramp (Q1 FY26 – Q4 FY27E Guidance)
# Verified exact SEC quarterly actuals + Q4 FY27E $130B guide
# ---------------------------------------------------------------------------
q_lbls = ["Q1 FY26", "Q2 FY26", "Q3 FY26", "Q4 FY26", "Q1 FY27", "Q2 FY27", "Q3 FY27", "Q4 FY27E\n(Guide)"]
q_tot = np.array([44.06, 46.74, 57.01, 68.13, 81.62, 96.22, 115.84, 130.00])
q_dc  = np.array([39.11, 41.10, 51.21, 62.32, 75.25, 89.02, 107.64, 119.80])
q_edg = q_tot - q_dc

fig, ax = plt.subplots(figsize=(9.0, 4.8))
xq = np.arange(len(q_lbls))
ax.bar(xq, q_dc, width=0.58, color=[NAVY]*7 + [BLUE], label="Data Center ($B)")
ax.bar(xq, q_edg, width=0.58, bottom=q_dc, color=[NV_GREEN]*7 + ["#A9D18E"], label="Edge Computing ($B)")
for i, v in enumerate(q_tot):
    ax.text(i, v + 2.5, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK)
ax.axvline(6.5, color=GRAY, linestyle="--", linewidth=1.1)
ax.annotate("Vera Rubin NVL72\nLaunch Quarter\n(+103% YoY)", xy=(6, 115.84), xytext=(3.8, 118),
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.1), fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(xq)
ax.set_xticklabels(q_lbls, fontsize=9)
ax.set_ylabel("Quarterly Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 152)
ax.set_title("Figure 6 - Quarterly Revenue Acceleration: Q1 FY2026A through Q4 FY2027E Guidance", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_06_quarterly_revenue_trajectory.png", "Figure 6 - Quarterly Revenue Ramp (Q1 FY26–Q4 FY27E)", "Financial Performance",
         "NVIDIA Q1–Q3 FY27 SEC filings (10-Qs, Q3 8-K filed Nov 17, 2026); Q4 FY27E midpoint $130.0B ±3% (14-week quarter).")


# ---------------------------------------------------------------------------
# CHART 08: GAAP Gross Margin, EBITDA Margin & Operating Margin Trajectory
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(ANN_LABELS))
ax.plot(x, gm_pct, color=NAVY, linewidth=2.4, marker="o", markersize=6, label="GAAP Gross Margin (%)")
ax.plot(x, ebitda_pct, color=BLUE, linewidth=2.0, marker="s", markersize=5.5, linestyle="-.", label="GAAP EBITDA Margin (%)")
ax.plot(x, opm_pct, color=NV_GREEN, linewidth=2.2, marker="^", markersize=6, label="GAAP Operating (EBIT) Margin (%)")
ax.axvline(LAST_ACT_IDX, color=GRAY, linestyle="--", linewidth=1.1)
ax.text(LAST_ACT_IDX + 0.15, 78.0, "Projected (-600 bps GM compression) [ASSUMPTION] →", fontsize=8.5, color=GRAY, fontweight="bold")
for i in range(len(x)):
    ax.text(i, gm_pct[i] + 1.1, f"{gm_pct[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.text(i, opm_pct[i] - 2.8, f"{opm_pct[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=GREEN)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
ax.set_ylim(45, 82)
ax.set_title("Figure 7 - GAAP Profitability Profile: Gross, EBITDA & Operating Margins (FY2024A–FY2032E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_08_gross_margin_trajectory.png", "Figure 7 - GAAP Gross, EBITDA & Operating Margins", "Financial Performance",
         "NVIDIA FY2026 10-K, Q3 FY27 8-K, internal draft model (SBC expensed in GAAP EBIT/EBITDA) [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 10: Operating Expense Intensity (R&D and SG&A % of Revenue)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.6))
x = np.arange(len(ANN_LABELS))
w = 0.52
ax.bar(x, rd_pct, w, color=NAVY, label="R&D (% of Revenue, incl. SBC)")
ax.bar(x, sga_pct, w, bottom=rd_pct, color=ORANGE, label="SG&A (% of Revenue, incl. SBC)")
ax.axvline(LAST_ACT_IDX + 0.5, color=GRAY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    tot_op = rd_pct[i] + sga_pct[i]
    ax.text(i, tot_op + 0.4, f"{tot_op:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylabel("Operating Expenses (% of Revenue)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 22.5)
ax.set_title("Figure 8 - GAAP Operating Expense Intensity: R&D & SG&A as % of Revenue (FY2024A–FY2032E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_10_opex_intensity.png", "Figure 8 - GAAP Operating Expense Intensity (R&D & SG&A)", "Financial Performance",
         "NVIDIA FY2026 10-K, Q3 FY27 8-K, internal draft model [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 11: GAAP EBITDA ($B) & Diluted EPS ($) Growth
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(ANN_LABELS))
ax1.bar(x, ebitda_b, width=0.55, color=[NAVY]*3 + [BLUE]*6, alpha=0.88, label="GAAP EBITDA ($B)")
ax1.axvline(LAST_ACT_IDX + 0.5, color=GRAY, linestyle="--", linewidth=1.1)
for i, v in enumerate(ebitda_b):
    ax1.text(i, v + 8, f"${v:.0f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
ax1.set_ylabel("GAAP EBITDA ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, ebitda_b.max()*1.22)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)

ax2 = ax1.twinx()
ax2.plot(x, eps_dil, color=NV_GREEN, linewidth=2.4, marker="D", markersize=5.5, label="GAAP Diluted EPS ($)")
for i, e in enumerate(eps_dil):
    ax2.text(i, e + 0.6, f"${e:.2f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=GREEN)
ax2.set_ylabel("GAAP Diluted EPS ($/share)", fontsize=10.5, fontweight="bold", color=GREEN)
ax2.set_ylim(0, eps_dil.max()*1.22)
ax2.grid(False)
ax1.set_title("Figure 9 - GAAP EBITDA ($B) & Diluted EPS ($) Expansion (FY2024A–FY2032E)", fontsize=12, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_11_ebitda_and_eps.png", "Figure 9 - GAAP EBITDA & Diluted EPS Growth", "Financial Performance",
         "NVIDIA FY2026 10-K, Q3 FY27 8-K, internal draft model (SBC expensed) [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 12: Free Cash Flow Generation & Capital Return (Buybacks + Dividends)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(ANN_LABELS))
w = 0.36
ax.bar(x - w/2, fcf_b, w, color=NAVY, label="Levered Free Cash Flow ($B)")
ax.bar(x + w/2, buybacks_b, w, color=NV_GREEN, label="Share Repurchases ($B)")
ax.bar(x + w/2, dividends_b, w, bottom=buybacks_b, color=ORANGE, label="Cash Dividends ($B)")
ax.axvline(LAST_ACT_IDX + 0.5, color=GRAY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(i - w/2, fcf_b[i] + 7, f"${fcf_b[i]:.0f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
    cap_r = buybacks_b[i] + dividends_b[i]
    ax.text(i + w/2, cap_r + 7, f"${cap_r:.0f}B", ha="center", va="bottom", fontsize=7.4, color=GREEN)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylabel("USD ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, fcf_b.max()*1.18)
ax.set_title("Figure 10 - Levered Free Cash Flow Generation vs. Shareholder Capital Returns (FY2024A–FY2032E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_12_fcf_and_capital_return.png", "Figure 10 - Free Cash Flow & Capital Return", "Financial Performance",
         "NVIDIA FY2026 10-K, Q3 FY27 8-K ($227.3B buyback auth remaining; $1.00/sh annualized dividend), internal model [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 14: Bear / Base / Bull Scenario Revenue & Valuation Comparison
# Exact audited numbers from Scenarios Case=1, 2, 3
# ---------------------------------------------------------------------------
yrs_s = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E", "FY32E"]
rev_bear = [215.9, 419.8, 482.5, 457.3, 480.2, 499.4, 514.4]
rev_base = [215.9, 423.7, 584.8, 691.3, 767.8, 823.0, 865.8]
rev_bull = [215.9, 427.6, 660.6, 846.2, 1002.5, 1124.6, 1217.4]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6), gridspec_kw={"width_ratios": [1.5, 1.0]})
xs = np.arange(len(yrs_s))
ax1.plot(xs, rev_bull, color=GREEN, linewidth=2.3, marker="^", label="Bull Case ($1,217B FY32E | 23.3% CAGR)")
ax1.plot(xs, rev_base, color=NAVY, linewidth=2.6, marker="o", label="Base Case ($866B FY32E | 15.4% CAGR)")
ax1.plot(xs, rev_bear, color=RED, linewidth=2.2, marker="v", linestyle="--", label="Bear Case ($514B FY32E | 4.1% CAGR)")
ax1.fill_between(xs, rev_bear, rev_bull, color=LTBLUE, alpha=0.12)
ax1.set_xticks(xs)
ax1.set_xticklabels(yrs_s, fontsize=8.8)
ax1.set_ylabel("Revenue ($ Billions)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, 1380)
ax1.set_title("Revenue Trajectory Across Scenarios", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

# Right panel: Blended Scenario Target Prices vs Current
scen_names = ["Bear Case\n(25% prob.)", "Base Case\n(55% prob.)", "Bull Case\n(20% prob.)", "Prob.-Wtd.\nExpected"]
scen_px = [115.46, 193.49, 272.48, 189.78]
scen_cols = [RED, NAVY, GREEN, BLUE]
xb = np.arange(len(scen_names))
ax2.bar(xb, scen_px, width=0.55, color=scen_cols, alpha=0.88)
ax2.axhline(current_px, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Current: ${current_px:.2f}")
for i, p in enumerate(scen_px):
    ret = (p / current_px - 1) * 100
    ax2.text(i, p + 6, f"${p:.0f}\n({ret:+.0f}%)", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
ax2.set_xticks(xb)
ax2.set_xticklabels(scen_names, fontsize=8.3)
ax2.set_ylabel("Implied Value ($/share)", fontsize=10, fontweight="bold")
ax2.set_ylim(0, 320)
ax2.set_title("Implied Scenario Targets vs. Current Price", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 11 - Bear / Base / Bull Scenario Analysis: Revenue Pathways & Implied Equity Values", fontsize=12, fontweight="bold", y=1.01)
plt.tight_layout(rect=(0, 0.04, 1, 0.97))
save_fig(fig, "chart_14_scenario_comparison.png", "Figure 11 - Bear / Base / Bull Scenario Comparison", "Scenario Analysis",
         "Internal draft financial model (Scenarios & Valuation Summary tabs; Case=1/2/3 verified via LibreOffice) [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 15: Balance Sheet Evolution — Cash, Marketable Debt, Equity Investments & Gross Debt
# ---------------------------------------------------------------------------
bs_lbls = ["FY24A\n(Jan 24)", "FY25A\n(Jan 25)", "FY26A\n(Jan 26)", "Q3 FY27A\n(Oct 26)"]
bs_cash_debt = [7.28 + 18.70, 8.59 + 34.62, 10.61 + 39.07, 29.09 + 24.42]  # Cash + Marketable Debt
bs_eq_port = [1.55, 3.39, 12.89 + 22.25, 44.22 + 65.53]  # Public + Private Equity Securities
bs_gross_debt = [9.71, 8.46, 8.47, 32.37]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
xb = np.arange(len(bs_lbls))
w = 0.26
ax.bar(xb - w, bs_cash_debt, w, color=NAVY, label="Cash & Marketable Debt ($B)")
ax.bar(xb, bs_eq_port, w, color=NV_GREEN, label="Strategic Equity Securities (Public + Private, $B)")
ax.bar(xb + w, bs_gross_debt, w, color=RED, label="Total Gross Debt (Excl. Op. Leases, $B)")
for i in range(len(xb)):
    ax.text(i - w, bs_cash_debt[i] + 2, f"${bs_cash_debt[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.text(i, bs_eq_port[i] + 2, f"${bs_eq_port[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=GREEN)
    ax.text(i + w, bs_gross_debt[i] + 2, f"${bs_gross_debt[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=RED)
ax.set_xticks(xb)
ax.set_xticklabels(bs_lbls, fontsize=9.5)
ax.set_ylabel("Balance Sheet Carrying Value ($B)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 128)
ax.set_title("Figure 12 - Balance Sheet Transformation: Liquidity, $109.7B AI Equity Portfolio & Debt (FY24A–Q3 FY27A)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_15_balance_sheet_cash_vs_debt.png", "Figure 12 - Balance Sheet Cash, Equity Portfolio & Debt", "Balance Sheet & Liquidity",
         "NVIDIA FY2026 Form 10-K & Q3 FY2027 Form 8-K (Oct 25, 2026); includes June 2026 $25.0B senior notes issuance.")


# ---------------------------------------------------------------------------
# CHART 16: Strategic Commitments ($518B) & Off-Balance-Sheet Guarantees ($118B) — Exact Q3 FY27 Form 8-K Ex 99.2!
# ---------------------------------------------------------------------------
comm_yrs = ["Rem. FY27", "FY28", "FY29", "FY30", "FY31", "FY32+"]
c_supply = np.array([69, 203, 92, 10, 8, 8])
c_cloud_dc = np.array([2, 8, 9, 10, 8, 65])  # Cloud ($28B) + Uncommenced DC leases ($74B)
c_eq_cap = np.array([11, 11, 2, 2, 0, 0])    # Equity ($20B) + CapEx ($6B)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6), gridspec_kw={"width_ratios": [1.45, 1.0]})
xc = np.arange(len(comm_yrs))
ax1.bar(xc, c_supply, width=0.58, color=NAVY, label="Supply & Capacity ($390B)")
ax1.bar(xc, c_cloud_dc, width=0.58, bottom=c_supply, color=BLUE, label="Cloud & DC Leases ($102B)")
ax1.bar(xc, c_eq_cap, width=0.58, bottom=c_supply + c_cloud_dc, color=ORANGE, label="Equity Inv. & CapEx ($26B)")
for i in range(len(xc)):
    tot = c_supply[i] + c_cloud_dc[i] + c_eq_cap[i]
    ax1.text(i, tot + 4, f"${tot}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
ax1.set_xticks(xc)
ax1.set_xticklabels(comm_yrs, fontsize=8.8)
ax1.set_ylabel("Commitments ($ Billions)", fontsize=10, fontweight="bold")
ax1.set_ylim(0, 255)
ax1.set_title("Future Commitments Schedule ($518B Total)", fontsize=11, fontweight="bold")
ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.0)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

# Right panel: Guarantees ($118B) + Neocloud Agreements ($32B)
g_lbls = ["SB Energy / OpenAI\nOhio 4.25GW\n(Phased FY29+)", "Neocloud\nAgreements\n(Contingent)", "Power & Systems\nCredit Support", "Neocloud Land,\nPower & Shell"]
g_vals = [105.0, 32.0, 9.5, 3.5]
g_cols = [RED, ORANGE, BLUE, LTBLUE]
yg = np.arange(len(g_lbls))
ax2.barh(yg, g_vals, height=0.55, color=g_cols, alpha=0.88)
for i, v in enumerate(g_vals):
    ax2.text(v + 2, i, f"${v:.1f}B", va="center", ha="left", fontsize=8.8, fontweight="bold")
ax2.set_yticks(yg)
ax2.set_yticklabels(g_lbls, fontsize=8.3)
ax2.invert_yaxis()
ax2.set_xlabel("Max Gross Exposure ($ Billions)", fontsize=9.8, fontweight="bold")
ax2.set_xlim(0, 128)
ax2.set_title("Credit Guarantees ($118B) & Neocloud ($32B)", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 13 - Ecosystem Commitments ($518B) & Contingent Guarantees ($118B) as of Q3 FY2027A", fontsize=12, fontweight="bold", y=1.01)
plt.tight_layout(rect=(0, 0.04, 1, 0.97))
save_fig(fig, "chart_16_commitments_and_guarantees.png", "Figure 13 - Commitments ($518B) & Credit Guarantees ($118B)", "Risk & Balance Sheet Analysis",
         "NVIDIA Q3 FY2027 Form 8-K Ex. 99.2 CFO Commentary (as of Oct 25, 2026); zero guarantee payments made to date.")


# ---------------------------------------------------------------------------
# CHART 25: Working Capital Cycle (DSO, DIO, DPO, CCC)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.6))
x = np.arange(len(ANN_LABELS))
ax.plot(x, dio, color=NAVY, linewidth=2.2, marker="o", label="DIO (Inventory Days)")
ax.plot(x, ccc, color=RED, linewidth=2.2, marker="s", linestyle="--", label="Cash Conversion Cycle (DSO+DIO-DPO)")
ax.plot(x, dso, color=BLUE, linewidth=2.0, marker="^", label="DSO (Receivables Days)")
ax.plot(x, dpo, color=NV_GREEN, linewidth=2.0, marker="D", label="DPO (Payables Days)")
ax.axvline(LAST_ACT_IDX, color=GRAY, linestyle="--", linewidth=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
ax.set_ylabel("Days", fontsize=10.5, fontweight="bold")
ax.set_ylim(30, 150)
ax.set_title("Figure 14 - Working Capital Efficiency: DSO, DIO, DPO & Cash Conversion Cycle (FY2024A–FY2032E)", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_25_working_capital_cycle.png", "Figure 14 - Working Capital Cycle (DSO/DIO/DPO/CCC)", "Financial Performance",
         "NVIDIA FY2026 10-K, Q3 FY27 8-K, internal draft model [ASSUMPTION].")


# ---------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY ⭐): DCF Sensitivity 5x5 Heatmap (Float-safe fmt='.2f'!)
# ---------------------------------------------------------------------------
wacc_ax = [float(ws_dcf.cell(r, 1).value) * 100.0 for r in range(45, 50)]
g_ax = [float(ws_dcf.cell(44, c).value) * 100.0 for c in range(2, 7)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(2, 7)] for r in range(45, 50)], dtype=float)

df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in g_ax])
fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(
    df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=current_px,
    cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
    annot_kws={"fontsize": 10, "fontweight": "bold"}, ax=ax
)
# Highlight center cell (Base Case 12.00% / 3.25% = $173.87)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=11, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=11, fontweight="bold")
ax.set_title("Figure 15 - DCF Perpetuity Growth Sensitivity: Implied Share Price ($/sh, Base Highlighted)", fontsize=11.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Figure 15 - DCF Sensitivity 5x5 Heatmap ($/share)", "Valuation Analysis",
         "Internal draft DCF model (DCF tab live SUMPRODUCT grid; centered on 12.00% WACC & 3.25% g = $173.87; current $150.49).")


# ---------------------------------------------------------------------------
# CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($/share)
# ---------------------------------------------------------------------------
sh = float(ws_wacc["B7"].value)
pv_fcf_sh = float(ws_dcf["B28"].value) / sh
pv_tv_sh  = float(ws_dcf["B30"].value) / sh
ev_sh     = float(ws_dcf["B31"].value) / sh
cash_sh   = float(ws_dcf["B33"].value) / sh
inv_sh    = float(ws_dcf["B34"].value) / sh
debt_sh   = float(ws_dcf["B35"].value) / sh  # already negative
eq_sh     = float(ws_dcf["B39"].value)

wf_lbls = ["PV of 5Y\nUFCFs", "PV of\nTerminal Val.", "Implied EV\n(/sh)", "+ Cash &\nMkt Sec.", "+ Non-Mkt\nInv. (80%)", "- Gross\nDebt", "Implied\nEquity / sh"]
wf_vals = [pv_fcf_sh, pv_tv_sh, ev_sh, cash_sh, inv_sh, debt_sh, eq_sh]
wf_bots = [0, pv_fcf_sh, 0, ev_sh, ev_sh + cash_sh, ev_sh + cash_sh + inv_sh + debt_sh, 0]
wf_heights = [pv_fcf_sh, pv_tv_sh, ev_sh, cash_sh, inv_sh, abs(debt_sh), eq_sh]
wf_cols = [BLUE, NAVY, LTBLUE, NV_GREEN, GREEN, RED, NAVY]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
xw = np.arange(len(wf_lbls))
ax.bar(xw, wf_heights, bottom=wf_bots, width=0.55, color=wf_cols, alpha=0.90)
for i, (v, b, h) in enumerate(zip(wf_vals, wf_bots, wf_heights)):
    top = b + h
    lbl_s = f"${v:.2f}" if v >= 0 else f"-${abs(v):.2f}"
    ax.text(i, top + 3.5, lbl_s, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK)
ax.axhline(current_px, color=ORANGE, linestyle="--", linewidth=1.6, label=f"Current Price: ${current_px:.2f}")
ax.set_xticks(xw)
ax.set_xticklabels(wf_lbls, fontsize=8.8)
ax.set_ylabel("Value Per Diluted Share ($)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, eq_sh * 1.18)
ax.set_title("Figure 16 - Base Case DCF Perpetuity Value Bridge: Enterprise Value to Equity Value Per Share", fontsize=11.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_29_dcf_value_bridge.png", "Figure 16 - DCF Value Bridge Waterfall ($/share)", "Valuation Analysis",
         "Internal draft DCF model (Q3 FY27A BS bridge; 24,186M diluted shares; WACC 12.00%, g 3.25%; TV = 68.3% of EV).")


# ---------------------------------------------------------------------------
# CHART 30: Peer Comparable Valuation — NTM P/E vs. 3Y Growth & LTM EV/EBITDA Bars
# ---------------------------------------------------------------------------
peer_tkrs = [ws_comp.cell(r, 2).value for r in range(5, 12)] + ["NVDA"]
peer_pe   = [float(ws_comp.cell(r, 13).value) for r in range(5, 12)] + [float(ws_comp.cell(19, 13).value)]
peer_eb   = [float(ws_comp.cell(r, 12).value) for r in range(5, 12)] + [float(ws_comp.cell(19, 12).value)]
peer_cagr = [float(ws_comp.cell(r, 14).value)*100 for r in range(5, 12)] + [float(ws_comp.cell(19, 14).value)*100]
med_pe = float(ws_comp.cell(15, 13).value)
med_eb = float(ws_comp.cell(15, 12).value)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))

# Left: Scatter (3Y Growth vs NTM P/E, excluding ARM outlier at 66.7x or showing it clearly)
for t, g, pe in zip(peer_tkrs, peer_cagr, peer_pe):
    is_nv = (t == "NVDA")
    ax1.scatter(g, pe, s=160 if is_nv else 90, color=NV_GREEN if is_nv else NAVY,
                edgecolors=DARK if is_nv else "white", linewidth=1.5 if is_nv else 0.8, zorder=5 if is_nv else 3)
    off_y = 2.0 if t not in ("NVDA", "TSM") else -3.8
    ax1.annotate(f"{t}\n({pe:.1f}x)", xy=(g, pe), xytext=(g + 1.2, pe + off_y),
                 fontsize=8.2, fontweight="bold" if is_nv else "normal", color=GREEN if is_nv else DARK)
ax1.axhline(med_pe, color=GRAY, linestyle="--", linewidth=1.2, label=f"Peer Median NTM P/E: {med_pe:.1f}x")
ax1.set_xlabel("3-Year Expected Revenue CAGR (%)", fontsize=10, fontweight="bold")
ax1.set_ylabel("NTM P/E Multiple (x)", fontsize=10, fontweight="bold")
ax1.set_xlim(5, 75)
ax1.set_ylim(0, 74)
ax1.set_title("Growth vs. Valuation (NTM P/E)", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

# Right: Horizontal Bar of EV/LTM EBITDA (cap ARM display annotation cleanly)
order = np.argsort(peer_eb)
t_ord = [peer_tkrs[i] for i in order]
eb_ord = [peer_eb[i] for i in order]
cols_ord = [NV_GREEN if t == "NVDA" else NAVY for t in t_ord]
y2 = np.arange(len(t_ord))
# Cap visual bar for ARM at 85x with explicit label "159.7x (off-scale)" so all other peers remain crisp & legible!
eb_plot = [min(v, 80.0) for v in eb_ord]
ax2.barh(y2, eb_plot, height=0.58, color=cols_ord, alpha=0.88)
ax2.axvline(med_eb, color=RED, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_eb:.1f}x")
for i, (v, vp) in enumerate(zip(eb_ord, eb_plot)):
    lbl = f"{v:.1f}x" if v <= 80 else f"{v:.1f}x*"
    ax2.text(vp + 1.5, i, lbl, va="center", ha="left", fontsize=8.4, fontweight="bold" if t_ord[i] == "NVDA" else "normal")
ax2.set_yticks(y2)
ax2.set_yticklabels(t_ord, fontsize=9, fontweight="bold")
ax2.set_xlabel("EV / LTM EBITDA (x)", fontsize=10, fontweight="bold")
ax2.set_xlim(0, 96)
ax2.set_title("EV / LTM EBITDA Comparison (*ARM 159.7x)", fontsize=11, fontweight="bold")
ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 17 - AI Semiconductor Peer Benchmarking: NVDA Trades at Steep Discount to Growth & Margins", fontsize=11.5, fontweight="bold", y=1.01)
plt.tight_layout(rect=(0, 0.04, 1, 0.97))
save_fig(fig, "chart_30_peer_comps_scatter_and_bars.png", "Figure 17 - Peer Multiples & Growth Benchmarking", "Valuation Analysis",
         "S&P Global Market Intelligence / Stock Analysis as of Nov 27–28, 2026; NVDA NTM P/E 11.8x on model FY28E GAAP EPS ($12.70).")


# ---------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY ⭐): Valuation Football Field
# ---------------------------------------------------------------------------
ff_methods = [
    "DCF — Perpetuity Growth\n(40% wt | WACC ±50bps, g ±50bps)",
    "DCF — Exit EV/EBITDA\n(20% wt | 12.0x–14.0x FY32E)",
    "Trading Comps — EV/NTM EBITDA\n(20% wt | 10.5x–14.5x FY28E)",
    "Trading Comps — NTM P/E\n(20% wt | 14.0x–18.6x FY28E)",
    "Bear / Base / Bull\nBlended Scenarios",
    "52-Week Trading Range\n(Reference Only — 0% wt)",
]
ff_lows = [
    float(ws_val["B6"].value),
    float(ws_val["B7"].value),
    float(ws_val["B8"].value),
    float(ws_val["B9"].value),
    float(ws_val["F23"].value),
    float(ws_val["B10"].value),
]
ff_bases = [
    float(ws_val["C6"].value),
    float(ws_val["C7"].value),
    float(ws_val["C8"].value),
    float(ws_val["C9"].value),
    float(ws_val["C11"].value),
    current_px,
]
ff_highs = [
    float(ws_val["D6"].value),
    float(ws_val["D7"].value),
    float(ws_val["D8"].value),
    float(ws_val["D9"].value),
    float(ws_val["F25"].value),
    float(ws_val["D10"].value),
]
ff_cols = [NAVY, BLUE, NV_GREEN, GREEN, LTBLUE, GRAY]

fig, ax = plt.subplots(figsize=(9.5, 5.4))
yf = np.arange(len(ff_methods))
for i, (lo, bs, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.82)
    ax.plot(bs, i, "o", color="white", markeredgecolor=DARK, markersize=6.5, markeredgewidth=1.4, zorder=6)
    ax.text(lo - 3.5, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
    ax.text(hi + 3.5, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)

ax.axvline(current_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price (Nov 27): ${current_px:.2f}")
ax.axvline(target_px, color=DARK, linestyle="-", linewidth=2.2, label=f"12M Target Price (BUY): ${target_px:.0f} (+28.2%)")
ax.axvline(242.43, color=ORANGE, linestyle=":", linewidth=1.6, label="Street Consensus Avg: $242.43 (+61.1%)")

ax.set_yticks(yf)
ax.set_yticklabels(ff_methods, fontsize=8.8)
ax.invert_yaxis()
ax.set_xlim(85, 305)
ax.set_xlabel("Implied Share Price (USD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 18 - NVIDIA (NVDA) Valuation Football Field & 12-Month Target Price Summary", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.5)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--")
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_32_valuation_football_field.png", "Figure 18 - Valuation Football Field", "Valuation Analysis",
         "Internal draft valuation model (Valuation Summary tab); Street consensus per S&P Global Market Intelligence (Nov 24, 2026).")


# ---------------------------------------------------------------------------
# EXTRA CHARTS (Completing 18 High-Value Visuals: Competitor Revenue Scale & Ownership/Comp)
# ---------------------------------------------------------------------------
# CHART 17: AI Semiconductor Peer Revenue & EBITDA Margin Scale (LTM)
fig, ax1 = plt.subplots(figsize=(9.2, 4.7))
tkrs_s = ["NVDA", "TSM", "MU", "AVGO", "INTC", "AMD", "QCOM", "MRVL", "ARM"]
revs_s = [361.81, 155.16, 133.19, 89.10, 59.89, 45.44, 43.12, 9.45, 5.46]
ebm_s  = [67.2, 72.8, 81.7, 58.7, 32.0, 24.5, 24.6, 30.2, 20.7]
xs_c = np.arange(len(tkrs_s))
ax1.bar(xs_c, revs_s, width=0.56, color=[NV_GREEN] + [NAVY]*8, alpha=0.90, label="LTM Revenue ($B)")
for i, v in enumerate(revs_s):
    ax1.text(i, v + 6, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold")
ax1.set_ylabel("LTM Revenue ($ Billions)", fontsize=10, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 420)
ax1.set_xticks(xs_c)
ax1.set_xticklabels(tkrs_s, fontsize=9.5, fontweight="bold")

ax2 = ax1.twinx()
ax2.plot(xs_c, ebm_s, color=ORANGE, linewidth=2.0, marker="o", markersize=6, label="LTM EBITDA Margin (%)")
ax2.set_ylabel("LTM EBITDA Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 95)
ax2.grid(False)
ax1.set_title("Figure 19 - Semiconductor Industry Scale & Profitability: LTM Revenue vs. EBITDA Margin", fontsize=11.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
ax1.spines["top"].set_visible(False)
ax2.spines["top"].set_visible(False)
plt.tight_layout(rect=(0, 0.04, 1, 1))
save_fig(fig, "chart_17_semiconductor_scale_and_margins.png", "Figure 19 - Semiconductor Peer Scale & EBITDA Margins", "Competitive Landscape",
         "S&P Global Market Intelligence / Stock Analysis as of Nov 27–28, 2026; NVDA LTM Q3 FY27 actuals.")

# CHART 27: Ownership & Institutional Governance Profile (2026 DEF 14A)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
own_lbls = ["BlackRock\n(7.43%)", "Vanguard\n(7.31%)", "Jensen Huang\n(3.58%)", "Other Insiders\n(0.36%)", "Other Institutions\n(55.62%)", "Retail / Other\n(25.70%)"]
own_vals = [7.43, 7.31, 3.58, 0.36, 55.62, 25.70]
own_cols = [NAVY, BLUE, NV_GREEN, GREEN, LTBLUE, GRAY]
ax1.barh(np.arange(len(own_lbls)), own_vals, color=own_cols, height=0.58)
for i, v in enumerate(own_vals):
    ax1.text(v + 0.8, i, f"{v:.2f}%", va="center", fontsize=8.5, fontweight="bold")
ax1.set_yticks(np.arange(len(own_lbls)))
ax1.set_yticklabels([l.split("\n")[0] for l in own_lbls], fontsize=8.8)
ax1.invert_yaxis()
ax1.set_xlabel("% of Shares Outstanding", fontsize=9.8, fontweight="bold")
ax1.set_xlim(0, 68)
ax1.set_title("Beneficial Ownership Breakdown (DEF 14A)", fontsize=10.8, fontweight="bold")
ax1.spines["top"].set_visible(False)
ax1.spines["right"].set_visible(False)

# Right: Senior Notes Debt Maturity Schedule (Q2 FY27 10-Q Note 9, excl. repaid 2026 notes!)
mat_yrs = ["2028", "2029", "2030", "2031", "2033", "2036", "2040", "2046", "2050", "2056", "2060"]
mat_amt = [4.75, 3.50, 1.50, 5.25, 3.50, 4.00, 1.00, 3.00, 2.00, 3.50, 0.50]  # Total $32.5B face!
xm = np.arange(len(mat_yrs))
ax2.bar(xm, mat_amt, width=0.60, color=NAVY, alpha=0.88)
for i, v in enumerate(mat_amt):
    ax2.text(i, v + 0.12, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.2, fontweight="bold")
ax2.set_xticks(xm)
ax2.set_xticklabels(mat_yrs, rotation=35, ha="right", fontsize=8.0)
ax2.set_ylabel("Principal Maturing ($B)", fontsize=9.8, fontweight="bold")
ax2.set_ylim(0, 6.4)
ax2.set_title("Senior Notes Maturity Ladder ($32.5B Face)", fontsize=10.8, fontweight="bold")
ax2.spines["top"].set_visible(False)
ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 20 - Governance & Capital Structure: Ownership Distribution & Long-Dated Debt Ladder", fontsize=11.5, fontweight="bold", y=1.01)
plt.tight_layout(rect=(0, 0.04, 1, 0.97))
save_fig(fig, "chart_27_ownership_and_debt_maturity.png", "Figure 20 - Beneficial Ownership & Debt Maturity Schedule", "Governance & Balance Sheet",
         "NVIDIA 2026 DEF 14A (as of Mar 23, 2026), S&P Global institutional %, & Q2 FY27 10-Q Note 9 Debt Schedule (post-Q3 2026 repayment).")


# ---------------------------------------------------------------------------
# Verify all PNGs & Write chart_index.txt
# ---------------------------------------------------------------------------
idx_lines = [
    "NVIDIA CORPORATION (NASDAQ: NVDA) — INITIATING COVERAGE CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 90,
    "",
    f"GENERATED CHARTS ({len(charts_meta)} Publication-Grade 300 DPI PNGs):",
    "-" * 90,
]
for i, (fn, ttl, sec, src) in enumerate(charts_meta, 1):
    p = OUT_DIR / fn
    with Image.open(p) as im:
        w_px, h_px = im.size
    sz_kb = p.stat().st_size / 1024.0
    idx_lines.append(f"{i:02d}. {fn} ({w_px}x{h_px} px, {sz_kb:.1f} KB)")
    idx_lines.append(f"    Title:   {ttl}")
    idx_lines.append(f"    Section: {sec}")
    idx_lines.append(f"    Source:  {src}")
    idx_lines.append("")

idx_lines.extend([
    "=" * 90,
    "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
    "-" * 90,
    "- Customer Cohort Retention / ARR Bridge / LTV-CAC (chart_19/20): Omitted because NVIDIA is",
    "  predominantly a semiconductor/systems hardware platform and does not disclose SaaS ARR",
    "  cohorts, NRR, or CAC in SEC filings.",
    "- Precedent M&A Transaction Multiples: Omitted because NVIDIA's $3.63T market capitalization",
    "  precludes strategic takeover comparables (assigned 0% valuation weight).",
    "- Exact Customer-Level Revenue Shares by Name: Omitted because SEC filings anonymize direct",
    "  customers (disclosing only anonymized percentages: 14%/11%/11% in Q3 FY27).",
])

(OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines), encoding="utf-8")
print(f"Successfully generated and verified {len(charts_meta)} charts in {OUT_DIR} + chart_index.txt")
for fn, _, _, _ in charts_meta:
    sz = (OUT_DIR / fn).stat().st_size / 1024
    print(f"  OK: {fn:48s} ({sz:6.1f} KB)")
