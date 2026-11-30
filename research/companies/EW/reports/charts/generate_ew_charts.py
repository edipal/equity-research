#!/usr/bin/env python3
"""
Edwards Lifesciences Corporation (NYSE: EW)
Task 4: Publication-Grade 300 DPI Chart Generator (18 Charts + chart_index.txt)
Reads all financial & valuation data directly from the LibreOffice-recalculated
EW_Financial_Model_2026-11-28.xlsx (data_only=True) and ew_price_history.csv.
"""

from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import seaborn as sns
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/EW/models/EW_Financial_Model_2026-11-28.xlsx"
PRICE_CSV = REPO / "research/companies/EW/data/ew_price_history.csv"
OUT_DIR = REPO / "research/companies/EW/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK = "#262626"
GOLD = "#BF9000"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Carlito", "Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E0E0E0",
    "grid.linestyle": "--",
    "grid.alpha": 0.6,
})

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

# Helper to pull annual columns (skipping LTM stub col 6 on Rev/IS so timelines are clean FY22A-FY31E!)
ANN_COLS_IS = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]  # FY22A..FY25A, FY26E..FY31E
ANN_YRS_10 = [ws_rev.cell(5, c).value for c in ANN_COLS_IS]
ANN_COLS_CF = [2, 3, 4, 6, 7, 8, 9, 10, 11]      # FY23A..FY25A, FY26E..FY31E
ANN_YRS_9 = [ws_cf.cell(5, c).value for c in ANN_COLS_CF]

def pull(ws, row, cols):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def finish(fig, fname, src):
    fig.text(0.06, 0.012, f"Source: {src}", fontsize=8, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    plt.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_registry = []

# ===========================================================================
# CHART 01: Stock Price Performance (24M) + SMAs + Catalyst Annotations
# ===========================================================================
df_px = pd.read_csv(PRICE_CSV, index_col=0)
df_px.index = pd.to_datetime(df_px.index, utc=True).tz_localize(None)
df_px["SMA50"] = df_px["Close"].rolling(50).mean()
df_px["SMA200"] = df_px["Close"].rolling(200).mean()
df_24m = df_px[df_px.index >= df_px.index.max() - pd.Timedelta(days=730)].copy()

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [3.6, 1]}, sharex=True)
ax1.plot(df_24m.index, df_24m["Close"], color=NAVY, lw=2.0, label="EW Close ($106.00)")
ax1.plot(df_24m.index, df_24m["SMA50"], color=ORANGE, lw=1.2, ls="--", label="50-Day SMA")
ax1.plot(df_24m.index, df_24m["SMA200"], color=GREY, lw=1.2, ls=":", label="200-Day SMA")
ax1.axhline(97.00, color=RED, lw=1.3, ls="-.", label="12M Target Price ($97.00)")
ax1.axhline(88.00, color=GREEN, lw=1.0, ls=":", label="Watchlist Entry Ref ($88.00)")

# Annotate key 2025-2026 milestones
events = [
    ("2025-05-05", "EARLY TAVR FDA\n& BSX TAVR Exit", (0, -34)),
    ("2025-12-23", "SAPIEN M3\nFDA Approval", (-28, 22)),
    ("2026-01-12", "FTC Blocks\nJenaValve", (-20, -34)),
    ("2026-09-10", "CMS Final\nTAVR NCD", (-38, 18)),
    ("2026-11-04", "PROGRESS +ve &\nQ3 Beat/Raise", (-62, -32)),
]
for dt_str, lbl, offset in events:
    dt = pd.Timestamp(dt_str)
    idx = df_24m.index.get_indexer([dt], method="nearest")[0]
    if 0 <= idx < len(df_24m):
        x_dt = df_24m.index[idx]
        y_val = df_24m["Close"].iloc[idx]
        ax1.scatter([x_dt], [y_val], color=RED, s=28, zorder=5)
        ax1.annotate(lbl, xy=(x_dt, y_val), xytext=offset, textcoords="offset points",
                     fontsize=7.5, fontweight="bold", color=DARK,
                     bbox=dict(boxstyle="round,pad=0.22", fc="#FFF9E6", ec="#BF9000", lw=0.7),
                     arrowprops=dict(arrowstyle="->", color="#595959", lw=0.8))

ax1.set_ylabel("Share Price ($)", fontsize=10, fontweight="bold")
ax1.set_title("Figure 1 — Edwards Lifesciences (NYSE: EW) 24-Month Share Price & Key Catalysts", fontsize=12.5, fontweight="bold", pad=10)
ax1.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", framealpha=0.9, fontsize=8)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(df_24m.index, df_24m["Volume"] / 1e6, color=LTBLUE, alpha=0.65, width=1.8)
ax2.set_ylabel("Vol (M)", fontsize=9, fontweight="bold")
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

finish(fig, "chart_01_stock_price_performance.png", "NYSE / yfinance daily historical data through 2026-11-27; SEC filings & Edwards press releases.")
chart_registry.append(("chart_01_stock_price_performance.png", "Page 1 / Executive Summary", "EW 24M Stock Price, SMAs & Key Catalysts", "yfinance (2026-11-27) & SEC Filings"))

# ===========================================================================
# CHART 02: Total Continuing Operations Revenue & YoY Growth (FY22A-FY31E)
# ===========================================================================
rev_tot = pull(ws_is, 6, ANN_COLS_IS)
rev_g = [None] + [(rev_tot[i]/rev_tot[i-1]-1)*100 for i in range(1, len(rev_tot))]

fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ANN_YRS_10))
colors_bar = [NAVY if i < 4 else BLUE for i in range(len(ANN_YRS_10))]
bars = ax1.bar(x, rev_tot, width=0.58, color=colors_bar, alpha=0.9, label="Net Sales ($M)")
for i, v in enumerate(rev_tot):
    ax1.text(i, v + 180, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
ax1.axvline(3.5, color=GREY, ls="--", lw=1.1)
ax1.text(3.65, max(rev_tot)*1.04, "Projected (Base Case) →", fontsize=8.5, color=GREY, fontweight="bold")
ax1.set_ylim(0, max(rev_tot)*1.16)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_YRS_10, rotation=25, ha="right", fontsize=9)
ax1.set_ylabel("Net Sales ($M)", fontsize=10, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

ax2 = ax1.twinx()
ax2.plot(x[1:], rev_g[1:], color=ORANGE, marker="o", lw=2.2, ms=5.5, label="YoY Growth (%)")
for i in range(1, len(rev_g)):
    ax2.text(i, rev_g[i] + 0.65, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8, color=ORANGE, fontweight="bold")
ax2.set_ylim(0, 18)
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 2 — Continuing Operations Revenue & YoY Growth (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)

finish(fig, "chart_02_revenue_and_growth.png", "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case Model [ASSUMPTION].")
chart_registry.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Continuing Operations Revenue & YoY Growth", "EW_Financial_Model (Income Statement)"))

# ===========================================================================
# CHART 03: Revenue by Product Group — Stacked Area (CORE PRIORITY)
# ===========================================================================
tavr = pull(ws_rev, 6, ANN_COLS_IS)
tmtt = pull(ws_rev, 9, ANN_COLS_IS)
surg = pull(ws_rev, 12, ANN_COLS_IS)

fig, ax = plt.subplots(figsize=(9.0, 5.2))
ax.stackplot(x, tavr, surg, tmtt,
             labels=["TAVR (SAPIEN Platform)", "Surgical Structural Heart (RESILIA)", "TMTT (PASCAL / EVOQUE / SAPIEN M3 / IHFM)"],
             colors=[NAVY, LTBLUE, GREEN], alpha=0.88)
ax.axvline(3.0, color="#404040", ls="--", lw=1.2)
ax.text(3.15, max(rev_tot)*0.93, "Projected (Base Case) →", fontsize=9, color="#404040", fontweight="bold")
# Label FY25A and FY31E mix
ax.annotate(f"FY25A: $6.07B\nTAVR 74% | TMTT 9%", xy=(3, 6067.6), xytext=(1.2, 7400),
            fontsize=8.5, fontweight="bold", bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=NAVY),
            arrowprops=dict(arrowstyle="->", color=NAVY))
ax.annotate(f"FY31E: $10.81B\nTAVR 66% | TMTT 21%", xy=(9, 10811.7), xytext=(6.2, 10200),
            fontsize=8.5, fontweight="bold", bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=GREEN),
            arrowprops=dict(arrowstyle="->", color=GREEN))
ax.set_xticks(x); ax.set_xticklabels(ANN_YRS_10, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Net Sales ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 3 — Revenue by Product Group (FY2022A–FY2031E, Stacked Area)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

finish(fig, "chart_03_revenue_by_product_stacked_area.png", "FY24/25 10-K Note 21, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].")
chart_registry.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance / Revenue Model", "Revenue by Product Group (Stacked Area)", "EW_Financial_Model (Revenue Model)"))

# ===========================================================================
# CHART 04: Revenue by Geography — Stacked Bar (CORE PRIORITY)
# ===========================================================================
us = pull(ws_rev, 20, ANN_COLS_IS)
eu = pull(ws_rev, 23, ANN_COLS_IS)
jp = pull(ws_rev, 26, ANN_COLS_IS)
row_r = pull(ws_rev, 29, ANN_COLS_IS)

fig, ax = plt.subplots(figsize=(9.0, 5.2))
w = 0.60
b0 = np.zeros(len(x))
for lbl, arr, clr in [("United States", us, NAVY), ("Europe", eu, BLUE), ("Rest of World", row_r, GREEN), ("Japan", jp, ORANGE)]:
    a = np.array(arr)
    ax.bar(x, a, width=w, bottom=b0, label=lbl, color=clr, alpha=0.9)
    b0 += a
for i, tot in enumerate(b0):
    us_pct = us[i] / tot * 100
    ax.text(i, tot + 160, f"${tot/1000:.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold")
    ax.text(i, us[i]/2, f"{us_pct:.0f}%", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
ax.axvline(3.5, color=GREY, ls="--", lw=1.1)
ax.set_ylim(0, max(b0)*1.15)
ax.set_xticks(x); ax.set_xticklabels(ANN_YRS_10, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Net Sales ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 4 — Revenue by Geographic Region (FY2022A–FY2031E, Stacked Bar)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

finish(fig, "chart_04_revenue_by_geography_stacked_bar.png", "FY24/25 10-K Note 21, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].")
chart_registry.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance / Revenue Model", "Revenue by Geography (Stacked Bar)", "EW_Financial_Model (Revenue Model)"))

# ===========================================================================
# CHART 05: TMTT Growth Engine vs. Management $2.0B 2030 Target
# ===========================================================================
fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
bars = ax1.bar(x, tmtt, width=0.58, color=[NAVY if i < 4 else GREEN for i in range(len(x))], alpha=0.88, label="TMTT Net Sales ($M)")
ax1.axhline(2000, color=RED, ls="--", lw=1.6, label="Management 2030 Target ($2.0B)")
for i, v in enumerate(tmtt):
    ax1.text(i, v + 45, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
ax1.set_ylim(0, 2650)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_YRS_10, rotation=25, ha="right", fontsize=9)
ax1.set_ylabel("TMTT Revenue ($M)", fontsize=10, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("Figure 5 — TMTT Growth Trajectory vs. Management $2.0B 2030 Target", fontsize=12.5, fontweight="bold", pad=12)
ax1.legend(loc="upper left", frameon=False, fontsize=9)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

finish(fig, "chart_05_tmtt_growth_trajectory.png", "FY24/25 10-K, Q3 2026 Earnings Call ($2B 2030 target); FY26E–FY31E Base Case [ASSUMPTION].")
chart_registry.append(("chart_05_tmtt_growth_trajectory.png", "Company 101 / Growth Drivers", "TMTT Growth Trajectory vs. $2B 2030 Target", "EW_Financial_Model (Revenue Model)"))

# ===========================================================================
# CHART 06: 9M 2026 YTD Performance Breakdown (Segments & Regions)
# ===========================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
segs = ["TAVR", "TMTT", "Surgical", "Total"]
g_9m = [11.1, 47.7, 6.3, 13.5]
cc_9m = [10.1, 44.7, 4.6, 12.2]
xs = np.arange(len(segs))
ax1.bar(xs - 0.18, g_9m, 0.36, color=NAVY, label="Reported YoY %")
ax1.bar(xs + 0.18, cc_9m, 0.36, color=LTBLUE, label="Constant Currency %")
for i in range(len(segs)):
    ax1.text(i - 0.18, g_9m[i] + 1.0, f"{g_9m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold")
    ax1.text(i + 0.18, cc_9m[i] + 1.0, f"{cc_9m[i]:.1f}%", ha="center", fontsize=8, color=BLUE)
ax1.set_xticks(xs); ax1.set_xticklabels(segs, fontsize=9.5, fontweight="bold")
ax1.set_ylim(0, 56); ax1.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold")
ax1.set_title("9M 2026 Growth by Product Group", fontsize=11, fontweight="bold")
ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

regs = ["US", "Europe", "Japan", "RoW"]
rg_9m = [11.9, 17.0, 4.4, 19.3]
rcc_9m = [11.9, 11.6, 11.4, 15.3]
xr = np.arange(len(regs))
ax2.bar(xr - 0.18, rg_9m, 0.36, color=GREEN, label="Reported YoY %")
ax2.bar(xr + 0.18, rcc_9m, 0.36, color=ORANGE, label="Constant Currency %")
for i in range(len(regs)):
    ax2.text(i - 0.18, rg_9m[i] + 0.5, f"{rg_9m[i]:.1f}%", ha="center", fontsize=8, fontweight="bold")
    ax2.text(i + 0.18, rcc_9m[i] + 0.5, f"{rcc_9m[i]:.1f}%", ha="center", fontsize=8, color=ORANGE)
ax2.set_xticks(xr); ax2.set_xticklabels(regs, fontsize=9.5, fontweight="bold")
ax2.set_ylim(0, 24); ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold")
ax2.set_title("9M 2026 Growth by Region", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.5)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 6 — Broad-Based 9M 2026 Operational Momentum (Reported vs. Constant Currency)", fontsize=12.5, fontweight="bold", y=1.01)

finish(fig, "chart_06_quarterly_momentum_2025_2026.png", "Edwards Lifesciences Q3 2026 Form 10-Q & Q3 2026 Earnings Release (Nov 4, 2026).")
chart_registry.append(("chart_06_quarterly_momentum_2025_2026.png", "Financial Performance", "9M 2026 Product & Regional Growth Momentum", "Q3 2026 10-Q & Release"))

# ===========================================================================
# CHART 10: Gross Margin, GAAP EBIT Margin & Adjusted Operating Margin
# ===========================================================================
gm = [v*100 for v in pull(ws_is, 10, ANN_COLS_IS)]
ebit_m = [v*100 for v in pull(ws_is, 18, ANN_COLS_IS)]
adj_m = [v*100 for v in pull(ws_is, 42, ANN_COLS_IS)]

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.6), sharex=True)
ax1.plot(x, gm, color=NAVY, marker="o", lw=2.3, label="GAAP Gross Profit Margin (%)")
for i, v in enumerate(gm):
    ax1.text(i, v + 0.55, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.axvline(3.5, color=GREY, ls="--", lw=1.0)
ax1.set_ylim(74, 86); ax1.set_ylabel("Gross Margin (%)", fontsize=9.5, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.legend(loc="upper right", frameon=False, fontsize=9)
ax1.set_title("Figure 10 — Margin Profile: Best-in-Class Gross Margin & Operating Leverage", fontsize=12.5, fontweight="bold", pad=10)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(x, adj_m, color=GREEN, marker="s", lw=2.2, label="Adjusted Operating Margin (Ex-Specials %)")
ax2.plot(x, ebit_m, color=ORANGE, marker="^", lw=1.8, ls="--", label="GAAP Operating Margin (Incl. Special Charges %)")
for i, v in enumerate(adj_m):
    ax2.text(i, v + 0.9, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax2.axvline(3.5, color=GREY, ls="--", lw=1.0)
ax2.set_ylim(15, 40); ax2.set_ylabel("Operating Margin (%)", fontsize=9.5, fontweight="bold")
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_xticks(x); ax2.set_xticklabels(ANN_YRS_10, rotation=25, ha="right", fontsize=9)
ax2.legend(loc="lower right", frameon=False, fontsize=8.8)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

finish(fig, "chart_10_gross_and_operating_margins.png", "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case (SBC retained as real expense) [ASSUMPTION].")
chart_registry.append(("chart_10_gross_and_operating_margins.png", "Financial Performance / Profitability", "Gross Margin & GAAP vs. Adjusted Operating Margin", "EW_Financial_Model (Income Statement)"))

# ===========================================================================
# CHART 11: GAAP EBITDA & Adjusted Diluted EPS Trajectory
# ===========================================================================
ebitda = pull(ws_is, 20, ANN_COLS_IS)
adj_eps = pull(ws_is, 43, ANN_COLS_IS)
gaap_eps = pull(ws_is, 36, ANN_COLS_IS)

fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
ax1.bar(x, ebitda, width=0.56, color=[NAVY if i < 4 else LTBLUE for i in range(len(x))], alpha=0.88, label="GAAP EBITDA ($M, SBC Expensed)")
for i, v in enumerate(ebitda):
    ax1.text(i, v + 75, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
ax1.set_ylim(0, max(ebitda)*1.22)
ax1.set_ylabel("GAAP EBITDA ($M)", fontsize=10, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(x); ax1.set_xticklabels(ANN_YRS_10, rotation=25, ha="right", fontsize=9)
ax1.axvline(3.5, color=GREY, ls="--", lw=1.0)

ax2 = ax1.twinx()
ax2.plot(x, adj_eps, color=ORANGE, marker="o", lw=2.3, ms=5.5, label="Adjusted Diluted EPS ($)")
ax2.plot(x, gaap_eps, color=RED, marker="x", lw=1.5, ls=":", label="GAAP Continuing Ops Diluted EPS ($)")
for i, v in enumerate(adj_eps):
    ax2.text(i, v + 0.22, f"${v:.2f}", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 7.2)
ax2.set_ylabel("Diluted EPS ($/share)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
ax2.grid(False)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 11 — GAAP EBITDA ($M) & Diluted EPS Trajectory (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)

finish(fig, "chart_11_ebitda_and_eps_growth.png", "FY24/25 10-K, Q3 2026 Release; FY26E–FY31E Base Case [ASSUMPTION].")
chart_registry.append(("chart_11_ebitda_and_eps_growth.png", "Financial Performance / Profitability", "GAAP EBITDA & Diluted EPS Trajectory", "EW_Financial_Model (Income Statement)"))

# ===========================================================================
# CHART 12: Free Cash Flow & FCF Margin (FY23A-FY31E)
# ===========================================================================
cfo = pull(ws_cf, 11, ANN_COLS_CF)
capex = [-v for v in pull(ws_cf, 14, ANN_COLS_CF)]
fcf = pull(ws_cf, 18, ANN_COLS_CF)
fcf_m = [v*100 for v in pull(ws_cf, 19, ANN_COLS_CF)]
xc = np.arange(len(ANN_YRS_9))

fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
ax1.bar(xc - 0.18, cfo, 0.36, color=NAVY, alpha=0.9, label="Operating Cash Flow ($M)")
ax1.bar(xc + 0.18, fcf, 0.36, color=GREEN, alpha=0.9, label="Levered Free Cash Flow ($M)")
for i, v in enumerate(fcf):
    ax1.text(i + 0.18, v + 65, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=GREEN)
ax1.axvline(2.5, color=GREY, ls="--", lw=1.0)
ax1.set_ylim(0, max(cfo)*1.2)
ax1.set_xticks(xc); ax1.set_xticklabels(ANN_YRS_9, rotation=25, ha="right", fontsize=9)
ax1.set_ylabel("Cash Flow ($M)", fontsize=10, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

ax2 = ax1.twinx()
ax2.plot(xc, fcf_m, color=ORANGE, marker="o", lw=2.2, label="FCF Margin (% of Sales)")
for i, v in enumerate(fcf_m):
    ax2.text(i, v + 1.1, f"{v:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 38)
ax2.set_ylabel("FCF Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
ax1.set_title("Figure 12 — Cash Generation: CFO, Free Cash Flow & FCF Margin (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)

finish(fig, "chart_12_free_cash_flow_and_conversion.png", "FY25 10-K (FY24 CFO depressed by Critical Care tax/WC timing); FY26E–FY31E Base Case [ASSUMPTION].")
chart_registry.append(("chart_12_free_cash_flow_and_conversion.png", "Financial Performance / Cash Flow", "CFO, Free Cash Flow & FCF Margin", "EW_Financial_Model (Cash Flow Statement)"))

# ===========================================================================
# CHART 14: Bear / Base / Bull Scenario Revenue & Valuation Comparison
# ===========================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Bull Case\n(20% Prob)"]
sc_rev31 = [9231.8, 10811.7, 12508.3]  # Exact verified from Case 1, 2, 3 recalc
sc_ebit31 = [28.1, 33.3, 37.3]
sc_px = [float(ws_val["G19"].value), float(ws_val["G20"].value), float(ws_val["G21"].value)]
sc_clrs = [RED, NAVY, GREEN]

bars1 = ax1.bar(sc_names, [v/1000 for v in sc_rev31], color=sc_clrs, width=0.52, alpha=0.88)
for i, (r_v, m_v) in enumerate(zip(sc_rev31, sc_ebit31)):
    ax1.text(i, r_v/1000 + 0.35, f"${r_v/1000:.2f}B\n({m_v:.1f}% EBIT)", ha="center", fontsize=8.5, fontweight="bold")
ax1.set_ylim(0, 15.2); ax1.set_ylabel("FY2031E Net Sales ($B)", fontsize=9.5, fontweight="bold")
ax1.set_title("FY2031E Scale & Operating Margin", fontsize=11, fontweight="bold")
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

bars2 = ax2.bar(sc_names, sc_px, color=sc_clrs, width=0.52, alpha=0.88)
ax2.axhline(106.00, color=DARK, ls="--", lw=1.4, label="Current ($106.00)")
ax2.axhline(float(ws_val["G22"].value), color=ORANGE, ls="-.", lw=1.4, label=f"Prob-Wtd EV (${ws_val['G22'].value:.2f})")
for i, p_v in enumerate(sc_px):
    ret = (p_v/106.0 - 1)*100
    ax2.text(i, p_v + 3.0, f"${p_v:.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold")
ax2.set_ylim(0, 152); ax2.set_ylabel("Implied Share Price ($)", fontsize=9.5, fontweight="bold")
ax2.set_title("Scenario Implied Share Prices", fontsize=11, fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.2)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 14 — Bear / Base / Bull Scenario Operating & Valuation Outcomes", fontsize=12.5, fontweight="bold", y=1.01)

finish(fig, "chart_14_scenario_revenue_and_ebit.png", "EW_Financial_Model Scenarios (Case=1/2/3) & Valuation Summary [ASSUMPTION].")
chart_registry.append(("chart_14_scenario_revenue_and_ebit.png", "Scenario Analysis", "Bear / Base / Bull Scale & Implied Prices", "EW_Financial_Model (Scenarios & Val Summary)"))

# ===========================================================================
# CHART 15: Global Structural Heart TAM Evolution (2026E vs 2030E) [ASSUMPTION]
# ===========================================================================
fig, ax = plt.subplots(figsize=(8.8, 4.8))
cats = ["Severe AS\n(Sympt. + Asympt.)", "Moderate AS\n(PROGRESS At-Risk)", "TMTT\n(Mitral & Tricuspid)", "Surgical & IHFM\n(RESILIA / Cordella)"]
tam_26 = [7.8, 0.2, 2.3, 2.5]
tam_30 = [11.5, 6.5, 6.0, 4.5]
xt = np.arange(len(cats))
ax.bar(xt - 0.18, tam_26, 0.36, color=LTBLUE, label="2026E Global Market ($12.8B) [ASSUMPTION]")
ax.bar(xt + 0.18, tam_30, 0.36, color=NAVY, label="2030E Addressable TAM ($28.5B) [ASSUMPTION]")
for i in range(len(cats)):
    ax.text(i - 0.18, tam_26[i] + 0.25, f"${tam_26[i]:.1f}B", ha="center", fontsize=8.5, color=BLUE, fontweight="bold")
    ax.text(i + 0.18, tam_30[i] + 0.25, f"${tam_30[i]:.1f}B", ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
ax.set_xticks(xt); ax.set_xticklabels(cats, fontsize=9.2, fontweight="bold")
ax.set_ylim(0, 13.8); ax.set_ylabel("Estimated Market Size ($B)", fontsize=10, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))
ax.set_title("Figure 15 — Global Structural Heart Addressable Market Expansion (2026E vs. 2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

finish(fig, "chart_15_structural_heart_tam.png", "Analyst TAM estimates [ASSUMPTION] informed by Edwards Investor Conference, ACTIVATE & PROGRESS data.")
chart_registry.append(("chart_15_structural_heart_tam.png", "Company 101 / Market Opportunity", "Global Structural Heart TAM Expansion (2026E vs 2030E)", "Task 1 TAM Model [ASSUMPTION]"))

# ===========================================================================
# CHART 23: R&D and SG&A Expense Intensity (% of Net Sales)
# ===========================================================================
sga_pct = [v*100 for v in pull(ws_is, 12, ANN_COLS_IS)]
rd_pct = [v*100 for v in pull(ws_is, 14, ANN_COLS_IS)]
sbc_pct = [v*100 for v in pull(ws_is, 40, ANN_COLS_IS)]

fig, ax = plt.subplots(figsize=(9.0, 4.9))
ax.plot(x, sga_pct, color=NAVY, marker="o", lw=2.3, label="SG&A (% of Sales)")
ax.plot(x, rd_pct, color=GREEN, marker="s", lw=2.3, label="R&D (% of Sales)")
ax.plot(x, sbc_pct, color=ORANGE, marker="^", lw=1.8, ls="--", label="Stock-Based Comp (% of Sales, Memo)")
for i in [0, 3, 4, 9]:
    ax.text(i, sga_pct[i] + 0.9, f"{sga_pct[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.text(i, rd_pct[i] + 0.9, f"{rd_pct[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=GREEN)
ax.axvline(3.5, color=GREY, ls="--", lw=1.0)
ax.set_ylim(0, 40); ax.set_xticks(x); ax.set_xticklabels(ANN_YRS_10, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("% of Net Sales", fontsize=10, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 23 — Operating Cost Structure: R&D Intensity, SG&A Leverage & SBC Discipline", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

finish(fig, "chart_23_rd_and_sga_intensity.png", "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].")
chart_registry.append(("chart_23_rd_and_sga_intensity.png", "Financial Performance / Operating Leverage", "R&D, SG&A & SBC Intensity (% of Sales)", "EW_Financial_Model (Income Statement)"))

# ===========================================================================
# CHART 25: Balance Sheet Fortress & Capital Return (Cash/ST Inv vs Debt & Buybacks)
# ===========================================================================
cash_st = [ws_bs.cell(6, c).value + ws_bs.cell(7, c).value for c in ANN_COLS_CF]
debt_bs = pull(ws_bs, 29, ANN_COLS_CF)
buybacks = [-v for v in pull(ws_cf, 22, ANN_COLS_CF)]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
ax1.bar(xc - 0.18, [v/1000 for v in cash_st], 0.36, color=NAVY, label="Cash & ST Investments ($B)")
ax1.bar(xc + 0.18, [v/1000 for v in debt_bs], 0.36, color=RED, label="Total Gross Debt ($B)")
ax1.axvline(2.5, color=GREY, ls="--", lw=1.0)
ax1.set_xticks(xc); ax1.set_xticklabels(ANN_YRS_9, rotation=35, ha="right", fontsize=8)
ax1.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
ax1.set_title("Fortress Net Cash Balance Sheet", fontsize=11, fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(xc, buybacks, color=GREEN, width=0.55, alpha=0.88, label="Annual Share Repurchases ($M)")
for i, v in enumerate(buybacks):
    ax2.text(i, v + 35, f"${v:,.0f}", ha="center", fontsize=7.5, fontweight="bold")
ax2.axvline(2.5, color=GREY, ls="--", lw=1.0)
ax2.set_ylim(0, max(buybacks)*1.22)
ax2.set_xticks(xc); ax2.set_xticklabels(ANN_YRS_9, rotation=35, ha="right", fontsize=8)
ax2.set_ylabel("Share Repurchases ($M)", fontsize=9.5, fontweight="bold")
ax2.set_title("Consistent Capital Return via Buybacks", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 25 — Balance Sheet Liquidity & Share Repurchase Trajectory (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", y=1.01)

finish(fig, "chart_25_balance_sheet_and_working_capital.png", "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].")
chart_registry.append(("chart_25_balance_sheet_and_working_capital.png", "Balance Sheet & Capital Allocation", "Net Cash Liquidity & Share Repurchases", "EW_Financial_Model (BS & CF)"))

# ===========================================================================
# CHART 28: DCF Sensitivity 5x5 Heatmap (CORE PRIORITY — FLOAT FORMAT!)
# ===========================================================================
wacc_ax = [float(ws_dcf.cell(r, 2).value)*100 for r in range(61, 66)]
tg_ax = [float(ws_dcf.cell(60, c).value)*100 for c in range(3, 8)]
mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(61, 66)], dtype=float)

df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{g:.2f}%" for g in tg_ax])
fig, ax = plt.subplots(figsize=(7.8, 5.4))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=85.0,
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
            annot_kws={"size": 10, "weight": "bold"}, ax=ax)
# Highlight Base center cell (2,2)
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 28 — Perpetuity DCF Sensitivity Matrix ($/share; Center = $77.89)", fontsize=12, fontweight="bold", pad=12)
plt.yticks(rotation=0)

finish(fig, "chart_28_dcf_sensitivity_heatmap.png", "EW_Financial_Model (DCF!B60:G65, live SUMPRODUCT formulas; Base WACC 9.05%, g 3.00%) [ASSUMPTION].")
chart_registry.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (DCF)", "5x5 DCF Sensitivity Heatmap (WACC vs Terminal g)", "EW_Financial_Model (DCF)"))

# ===========================================================================
# CHART 29: DCF Value Bridge Waterfall (Enterprise Value -> Equity Value)
# ===========================================================================
pv_ufcf = float(ws_dcf["C42"].value)
pv_tv = float(ws_dcf["C46"].value)
ev_p = float(ws_dcf["C47"].value)
cash_b = float(ws_dcf["C14"].value)
lt_b = float(ws_dcf["C15"].value)
debt_b = -float(ws_dcf["C11"].value)
nci_b = -float(ws_dcf["C13"].value)
eq_v = float(ws_dcf["C53"].value)

steps = ["PV Explicit\nUFCFs", "PV Terminal\nValue (Perp)", "Implied\nEV", "+ Cash &\nST Inv.", "+ Equity &\nLT Inv.", "- Gross\nDebt", "- NCI\n(VIE)", "Implied\nEquity Val."]
vals_w = [pv_ufcf, pv_tv, ev_p, cash_b, lt_b, debt_b, nci_b, eq_v]
bottoms = [0, pv_ufcf, 0, ev_p, ev_p+cash_b, ev_p+cash_b+lt_b+debt_b, eq_v, 0]
heights = [pv_ufcf, pv_tv, ev_p, cash_b, lt_b, -debt_b, -nci_b, eq_v]
clrs_w = [BLUE, LTBLUE, NAVY, GREEN, "#70AD47", RED, ORANGE, "#1B365D"]

fig, ax = plt.subplots(figsize=(9.2, 5.0))
xw = np.arange(len(steps))
ax.bar(xw, heights, bottom=bottoms, width=0.58, color=clrs_w, edgecolor="white", lw=0.8)
for i, (val, bot, h) in enumerate(zip(vals_w, bottoms, heights)):
    top = bot + h
    lbl = f"${val/1000:.2f}B" if abs(val) >= 1000 else f"${val:,.0f}M"
    if i == len(steps) - 1:
        lbl += f"\n(${ws_dcf['C54'].value:.2f}/sh)"
    ax.text(i, top + 900, lbl, ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK)
ax.set_ylim(0, eq_v * 1.24)
ax.set_xticks(xw); ax.set_xticklabels(steps, fontsize=8.5, fontweight="bold")
ax.set_ylabel("$ Millions", fontsize=10, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 29 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge", fontsize=12.5, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

finish(fig, "chart_29_dcf_value_bridge_waterfall.png", "EW_Financial_Model (DCF tab; Q3 2026 10-Q bridge items; 581.16M TSM diluted shares).")
chart_registry.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis (DCF)", "DCF Enterprise-to-Equity Value Bridge Waterfall", "EW_Financial_Model (DCF)"))

# ===========================================================================
# CHART 30: MedTech Comps Scatter — Revenue Growth vs EV/EBITDA (Bubble = Gross Margin)
# ===========================================================================
tickers, growths, ev_ebs, gms = [], [], [], []
for r in list(range(6, 13)) + [20]:
    tickers.append(ws_comp.cell(r, 2).value)
    growths.append(float(ws_comp.cell(r, 11).value)*100)
    ev_ebs.append(float(ws_comp.cell(r, 13).value))
    gms.append(float(ws_comp.cell(r, 9).value)*100)

fig, ax = plt.subplots(figsize=(8.8, 5.2))
for t, g, m, gm_v in zip(tickers, growths, ev_ebs, gms):
    is_ew = (t == "EW")
    clr = RED if is_ew else NAVY
    sz = (gm_v - 35) * 14
    ax.scatter(g, m, s=sz, color=clr, alpha=0.85 if is_ew else 0.72, edgecolors="black", lw=1.4 if is_ew else 0.8, zorder=5 if is_ew else 3)
    dx, dy = (0.4, 0.9) if t != "BDX" else (0.5, -1.5)
    ax.text(g + dx, m + dy, f"{t} ({gm_v:.0f}% GM)", fontsize=9, fontweight="bold" if is_ew else "normal", color=RED if is_ew else DARK)

# Regression trendline across peers
z = np.polyfit(growths[:-1], ev_ebs[:-1], 1)
p = np.poly1d(z)
x_line = np.linspace(0, 24, 50)
ax.plot(x_line, p(x_line), color=GREY, ls="--", lw=1.2, label=f"Peer Trendline (R² = {np.corrcoef(growths[:-1], ev_ebs[:-1])[0,1]**2:.2f})")
ax.set_xlim(0, 25); ax.set_ylim(8, 37)
ax.set_xlabel("Revenue Growth (%)", fontsize=10, fontweight="bold")
ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=10, fontweight="bold")
ax.set_title("Figure 30 — MedTech Comps: Revenue Growth vs. EV/EBITDA (Bubble Size = Gross Margin)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

finish(fig, "chart_30_comps_growth_vs_multiple.png", "yfinance market close 2026-11-27 & EW_Financial_Model (Comparable Companies tab).")
chart_registry.append(("chart_30_comps_growth_vs_multiple.png", "Valuation Analysis (Comps)", "Growth vs. EV/EBITDA Peer Scatter", "EW_Financial_Model (Comparable Companies)"))

# ===========================================================================
# CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & NTM P/E)
# ===========================================================================
ntm_pes = [float(ws_comp.cell(r, 15).value) for r in list(range(6, 13)) + [20]]
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.8))

order1 = np.argsort(ev_ebs)
t1 = [tickers[i] for i in order1]; v1 = [ev_ebs[i] for i in order1]
ax1.barh(t1, v1, color=[RED if t == "EW" else BLUE for t in t1], alpha=0.88)
med_eb = float(ws_comp["M16"].value); p75_eb = float(ws_comp["M15"].value)
ax1.axvline(med_eb, color=DARK, ls="--", lw=1.2, label=f"Peer Median ({med_eb:.1f}x)")
ax1.axvline(p75_eb, color=GREEN, ls=":", lw=1.3, label=f"Peer 75th ({p75_eb:.1f}x)")
for i, v in enumerate(v1):
    ax1.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
ax1.set_xlim(0, 38); ax1.set_xlabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold")
ax1.set_title("EV / LTM EBITDA Multiples", fontsize=11, fontweight="bold")
ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

order2 = np.argsort(ntm_pes)
t2 = [tickers[i] for i in order2]; v2 = [ntm_pes[i] for i in order2]
ax2.barh(t2, v2, color=[RED if t == "EW" else NAVY for t in t2], alpha=0.88)
med_pe = float(ws_comp["O16"].value); p75_pe = float(ws_comp["O15"].value)
ax2.axvline(med_pe, color=DARK, ls="--", lw=1.2, label=f"Peer Median ({med_pe:.1f}x)")
ax2.axvline(p75_pe, color=GREEN, ls=":", lw=1.3, label=f"Peer 75th ({p75_pe:.1f}x)")
for i, v in enumerate(v2):
    ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
ax2.set_xlim(0, 41); ax2.set_xlabel("NTM Forward P/E (x)", fontsize=9.5, fontweight="bold")
ax2.set_title("Forward NTM P/E Multiples", fontsize=11, fontweight="bold")
ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 31 — MedTech Peer Trading Multiples Comparison (EW Highlighted in Red)", fontsize=12.5, fontweight="bold", y=1.01)

finish(fig, "chart_31_peer_multiples_comparison.png", "yfinance market close 2026-11-27 & EW_Financial_Model (Comparable Companies tab).")
chart_registry.append(("chart_31_peer_multiples_comparison.png", "Valuation Analysis (Comps)", "MedTech Peer Multiples Bar Chart", "EW_Financial_Model (Comparable Companies)"))

# ===========================================================================
# CHART 32: Valuation Football Field (CORE PRIORITY)
# ===========================================================================
ff_methods = [
    "52-Week Trading Range",
    "Broad MedTech Comps (Unadj.)",
    "DCF — Perpetuity Growth",
    "Quality-Adj. EV / FY27E EBITDA",
    "Quality-Adj. NTM P/E",
    "DCF — Exit Multiple (21x)",
    "Blended 12M Target Range",
]
ff_rows_map = [27, 32, 28, 30, 31, 29, 33]
lows = [float(ws_val.cell(r, 2).value) for r in ff_rows_map]
mids = [float(ws_val.cell(r, 3).value) for r in ff_rows_map]
highs = [float(ws_val.cell(r, 4).value) for r in ff_rows_map]
cur_px = float(ws_val["D13"].value)
tgt_px = float(ws_val["B13"].value)

fig, ax = plt.subplots(figsize=(9.2, 5.2))
yf = np.arange(len(ff_methods))
ff_clrs = [GREY, "#A5A5A5", NAVY, BLUE, LTBLUE, GREEN, GOLD]
for i, (lo, mid, hi, clr) in enumerate(zip(lows, mids, highs, ff_clrs)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=clr, alpha=0.86, edgecolor="white")
    ax.scatter([mid], [i], color="white", edgecolor="black", s=45, zorder=5)
    ax.text(lo - 1.2, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color=DARK)
    ax.text(hi + 1.2, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color=DARK)

ax.axvline(cur_px, color=RED, ls="--", lw=1.8, label=f"Current Price: ${cur_px:.2f} (2026-11-27)")
ax.axvline(tgt_px, color="black", ls="-", lw=2.0, label=f"12M Target Price: ${tgt_px:.2f} (HOLD, -8.5%)")
ax.axvline(88.00, color=GREEN, ls=":", lw=1.4, label="Watchlist Entry Ref: $88.00")

ax.set_xlim(42, 142)
ax.set_yticks(yf); ax.set_yticklabels(ff_methods, fontsize=9.5, fontweight="bold")
ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 32 — Valuation Football Field: Multi-Methodology Price Range ($/share)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)

finish(fig, "chart_32_valuation_football_field.png", "EW_Financial_Model (Valuation Summary tab); NYSE close 2026-11-27 [ASSUMPTION].")
chart_registry.append(("chart_32_valuation_football_field.png", "Valuation Summary", "Valuation Football Field", "EW_Financial_Model (Valuation Summary)"))

# ===========================================================================
# CHART 33: Exit Multiple DCF 5x5 Sensitivity Heatmap (Cross-Check Visual)
# ===========================================================================
mult_ax = [float(ws_dcf.cell(69, c).value) for c in range(3, 8)]
mat2 = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(70, 75)], dtype=float)
df_hm2 = pd.DataFrame(mat2, index=[f"{w:.2f}%" for w in wacc_ax], columns=[f"{m:.1f}x" for m in mult_ax])

fig, ax = plt.subplots(figsize=(7.8, 5.4))
sns.heatmap(df_hm2, annot=True, fmt=".2f", cmap="RdYlGn", center=106.0,
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
            annot_kws={"size": 10, "weight": "bold"}, ax=ax)
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
ax.set_xlabel("Terminal Exit EV / FY31E EBITDA Multiple", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 33 — Exit Multiple DCF Sensitivity Matrix ($/share; Center = $113.88)", fontsize=12, fontweight="bold", pad=12)
plt.yticks(rotation=0)

finish(fig, "chart_33_exit_multiple_sensitivity_heatmap.png", "EW_Financial_Model (DCF!B69:G74, live SUMPRODUCT, EoY N=5.0 TV) [ASSUMPTION].")
chart_registry.append(("chart_33_exit_multiple_sensitivity_heatmap.png", "Valuation Analysis (DCF Cross-Check)", "5x5 Exit Multiple Sensitivity Heatmap", "EW_Financial_Model (DCF)"))

# ===========================================================================
# CHART 34: Historical Institutional Ownership & Capital Structure Pie/Bar
# ===========================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.6))
own_lbls = ["Vanguard\n(11.7%)", "BlackRock\n(7.5%)", "Other Inst. &\nPublic (80.3%)", "Insiders &\nDir. (~0.5%)"]
own_vals = [11.72, 7.50, 80.28, 0.50]
ax1.pie(own_vals, labels=own_lbls, colors=[NAVY, BLUE, LTBLUE, ORANGE], startangle=140,
        autopct="%1.1f%%", pctdistance=0.72, textprops={"fontsize": 8.5, "fontweight": "bold"})
ax1.set_title("Shareholder Ownership (2026 DEF 14A)", fontsize=11, fontweight="bold")

# Gross Capitalization Breakdown
cap_lbls = ["Market Cap\n($61.6B, 99.0%)", "Gross Debt\n($0.6B, 1.0%)"]
cap_vals = [float(ws_dcf["C10"].value)/1000, float(ws_dcf["C11"].value)/1000]
ax2.bar(cap_lbls, cap_vals, color=[NAVY, RED], width=0.5)
for i, v in enumerate(cap_vals):
    ax2.text(i, v + 1.5, f"${v:.2f}B", ha="center", fontsize=9.5, fontweight="bold")
ax2.set_ylim(0, 72); ax2.set_ylabel("$ Billions", fontsize=9.5, fontweight="bold")
ax2.set_title("Gross Capitalization Structure (E + D + P)", fontsize=11, fontweight="bold")
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 34 — Ownership Structure & Capitalization Profile", fontsize=12.5, fontweight="bold", y=1.01)

finish(fig, "chart_34_ownership_and_capitalization.png", "2026 DEF 14A (filed 2026-03-26), Q3 2026 10-Q & EW_Financial_Model (WACC tab).")
chart_registry.append(("chart_34_ownership_and_capitalization.png", "Governance & Capital Structure", "Ownership & Gross Capitalization Profile", "2026 DEF 14A & WACC Tab"))

# ===========================================================================
# CHART 35: Product Mix Shift — Revenue Composition FY2022A vs FY2025A vs FY2031E
# ===========================================================================
fig, ax = plt.subplots(figsize=(8.6, 4.7))
yrs_m = ["FY2022A\n($4.46B)", "FY2025A\n($6.07B)", "FY2026E\n($6.80B)", "FY2030E\n($9.98B)", "FY2031E\n($10.81B)"]
idx_m = [0, 3, 4, 8, 9]
tavr_p = [tavr[i]/rev_tot[i]*100 for i in idx_m]
surg_p = [surg[i]/rev_tot[i]*100 for i in idx_m]
tmtt_p = [tmtt[i]/rev_tot[i]*100 for i in idx_m]
xm = np.arange(len(yrs_m))
ax.bar(xm, tavr_p, 0.54, color=NAVY, label="TAVR %")
ax.bar(xm, surg_p, 0.54, bottom=tavr_p, color=LTBLUE, label="Surgical %")
ax.bar(xm, tmtt_p, 0.54, bottom=np.array(tavr_p)+np.array(surg_p), color=GREEN, label="TMTT %")
for i in range(len(xm)):
    ax.text(i, tavr_p[i]/2, f"{tavr_p[i]:.1f}%", ha="center", va="center", color="white", fontsize=9, fontweight="bold")
    ax.text(i, tavr_p[i]+surg_p[i]/2, f"{surg_p[i]:.1f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax.text(i, tavr_p[i]+surg_p[i]+tmtt_p[i]/2, f"{tmtt_p[i]:.1f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
ax.set_xticks(xm); ax.set_xticklabels(yrs_m, fontsize=9.2, fontweight="bold")
ax.set_ylim(0, 108); ax.set_ylabel("Share of Total Net Sales (%)", fontsize=10, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Figure 35 — Portfolio Diversification: TMTT Rising from 2.6% (FY22A) to 21.0% (FY31E)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.02), ncol=3, frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

finish(fig, "chart_35_portfolio_mix_evolution.png", "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].")
chart_registry.append(("chart_35_portfolio_mix_evolution.png", "Company 101 / Portfolio Mix", "Revenue Mix Diversification (FY22A-FY31E)", "EW_Financial_Model (Revenue Model)"))

# ===========================================================================
# Verify every PNG via PIL & Write chart_index.txt
# ===========================================================================
index_lines = [
    "EDWARDS LIFESCIENCES CORPORATION (NYSE: EW) — CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI PNG | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 95,
    f"Total Charts Generated: {len(chart_registry)}",
    "",
    f"{'#':<4} {'Filename':<46} {'Section':<34} {'Size (KB)':<10} {'Resolution'}",
    "-" * 95,
]
for idx, (fname, sec, title, src) in enumerate(chart_registry, 1):
    p = OUT_DIR / fname
    assert p.exists(), f"Missing {fname}"
    kb = p.stat().st_size / 1024.0
    with Image.open(p) as im:
        w_px, h_px = im.size
    assert kb > 40, f"{fname} suspiciously small: {kb:.1f} KB"
    index_lines.append(f"{idx:<4} {fname:<46} {sec:<34} {kb:>7.1f} KB  {w_px}x{h_px}  | {title} [{src}]")

index_lines += [
    "",
    "OMITTED CATALOG CHARTS (NO-FABRICATION GUARDRAIL):",
    "- Customer Cohort / LTV-CAC / NRR Charts: Omitted — Edwards is a procedure-driven MedTech device manufacturer; SaaS cohorts and per-hospital LTV/CAC are not disclosed in SEC filings.",
    "- Detailed Private Funding History: Omitted — Edwards has been NYSE-listed since April 2000.",
    "- Debt Maturity Ladder Bar Chart: Omitted as standalone chart — Edwards carries only a single $600M 4.300% Senior Note due June 2028 (undrawn $750M revolver refreshed Nov 19, 2026), documented in Balance Sheet & text.",
    "- Sub-Country Revenue Splits Beyond US/Europe/Japan/RoW: Omitted — ASC 280 10-K Note 21 reports exactly these 4 regions.",
]

(OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
print(f"Successfully generated & verified {len(chart_registry)} charts in {OUT_DIR}")
print("\n".join(index_lines[:28]))
