#!/usr/bin/env python3
"""
Generate 20 Publication-Grade 300 DPI PNG Charts for Intercontinental Exchange, Inc. (NYSE: ICE)
Reads directly from the LibreOffice-recalculated Excel model (data_only=True) and Yahoo Finance CSVs.
Output: research/companies/ICE/reports/charts/*.png + chart_index.txt
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

BASE_DIR   = Path("/home/antigravity/edipal/equity-research/research/companies/ICE")
MODEL_PATH = BASE_DIR / "models/ICE_Financial_Model_2026-11-28.xlsx"
DATA_DIR   = BASE_DIR / "data"
OUT_DIR    = BASE_DIR / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Carlito", "Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY    = "#1F4E79"
BLUE    = "#2E75B6"
LTBLUE  = "#5B9BD5"
TEAL    = "#008080"
GREEN   = "#4E8F3D"
ORANGE  = "#ED7D31"
RED     = "#C00000"
GREY    = "#7F7F7F"
LTGREY  = "#D9D9D9"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

# Helper to pull row values across annual columns (skipping LTM col G for clean annual time series: C,D,E,F,H,I,J,K,L,M)
ANN_COLS = [3, 4, 5, 6, 8, 9, 10, 11, 12, 13]  # FY22A..FY25A, FY26E..FY31E
ANN_YRS  = [ws_is.cell(4, c).value for c in ANN_COLS]
LAST_ACT_IDX = 3  # FY2025A index in ANN_YRS

def get_row(ws, row, cols=ANN_COLS):
    return [float(ws.cell(row, c).value or 0.0) for c in cols]

def finish_chart(fig, ax, fname, source_text, tight_rect=(0, 0.04, 1, 1)):
    if ax is not None:
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    plt.tight_layout(rect=tight_rect)
    p = OUT_DIR / fname
    plt.savefig(p, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return p

generated = []

# ── 1. chart_01: 24-Month Stock Price Performance vs S&P 500 ──
ice_df = pd.read_csv(DATA_DIR / "ICE_5y_history.csv", parse_dates=["Date"])
spx_df = pd.read_csv(DATA_DIR / "GSPC_5y_history.csv", parse_dates=["Date"])
ice_df["Date"] = pd.to_datetime(ice_df["Date"], utc=True).dt.tz_localize(None)
spx_df["Date"] = pd.to_datetime(spx_df["Date"], utc=True).dt.tz_localize(None)
m_df = pd.merge(ice_df[["Date", "Close", "Volume"]], spx_df[["Date", "Close"]], on="Date", suffixes=("_ICE", "_SPX"))
m_df = m_df[m_df["Date"] >= (m_df["Date"].max() - pd.Timedelta(days=730))].copy()
m_df["SPX_rebased"] = m_df["Close_SPX"] / m_df["Close_SPX"].iloc[0] * m_df["Close_ICE"].iloc[0]

fig, ax = plt.subplots(figsize=(9, 4.8))
ax.plot(m_df["Date"], m_df["Close_ICE"], color=NAVY, linewidth=2.2, label="ICE Share Price ($)")
ax.plot(m_df["Date"], m_df["SPX_rebased"], color=GREY, linewidth=1.5, linestyle="--", label="S&P 500 (Rebased to ICE Start)")
ax.axhline(216.0, color=GREEN, linestyle=":", linewidth=1.6, label="12M Target Price: $216.00 (+21.0%)")
last_dt = m_df["Date"].iloc[-1]
last_px = m_df["Close_ICE"].iloc[-1]
ax.scatter([last_dt], [last_px], color=RED, zorder=5, s=45)
ax.annotate(f"Current: ${last_px:.2f}\n(Nov 27, 2026)", xy=(last_dt, last_px),
            xytext=(last_dt - pd.Timedelta(days=150), last_px - 22),
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=9, fontweight="bold", color=RED)
ax.set_ylabel("Share Price (USD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 1 — ICE 24-Month Share Price Performance vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
generated.append((finish_chart(fig, ax, "chart_01_stock_price_performance.png",
    "Yahoo Finance historical daily closing prices through Nov 27, 2026; Equity Research Harness target."),
    "Page 1 Summary", "24M ICE Share Price vs S&P 500 & 12M Target"))

# ── 2. chart_02: Consolidated Net Revenue & YoY Growth ──
net_rev = get_row(ws_is, 8)
rev_gr  = [v * 100 for v in get_row(ws_is, 9)]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
x = np.arange(len(ANN_YRS))
bar_colors = [NAVY if i <= LAST_ACT_IDX else BLUE for i in range(len(ANN_YRS))]
bars = ax1.bar(x, net_rev, width=0.58, color=bar_colors, alpha=0.9, label="Net Revenues ($M)")
for i, v in enumerate(net_rev):
    ax1.text(i, v + 220, f"${v:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.0)
ax1.text(LAST_ACT_IDX + 0.65, max(net_rev) * 0.96, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#595959")
ax2 = ax1.twinx()
ax2.plot(x, rev_gr, color=ORANGE, marker="o", linewidth=2.2, markersize=5.5, label="YoY Growth (%)")
ax2.set_ylabel("YoY Net Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(0, 22)
ax2.spines["top"].set_visible(False)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax1.set_ylabel("Consolidated Net Revenues ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(net_rev) * 1.18)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("Figure 2 — Consolidated Net Revenues (Less TBE) & YoY Growth (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
generated.append((finish_chart(fig, ax1, "chart_02_net_revenue_growth.png",
    "ICE FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Model Projections [ASSUMPTION]."),
    "Financial Performance", "Consolidated Net Revenues & YoY Growth"))

# ── 3. chart_03 (CORE PRIORITY): Revenue by Segment Stacked Area ──
ex_rev   = get_row(ws_rev, 17)
fids_rev = get_row(ws_rev, 25)
mt_rev   = get_row(ws_rev, 33)
fig, ax = plt.subplots(figsize=(9, 5.0))
ax.stackplot(x, ex_rev, fids_rev, mt_rev,
             labels=["Exchanges (Net)", "Fixed Income & Data Services (FIDS)", "Mortgage Technology"],
             colors=[NAVY, BLUE, GREEN], alpha=0.88)
ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", linewidth=1.2)
ax.text(LAST_ACT_IDX + 0.15, sum([ex_rev[-1], fids_rev[-1], mt_rev[-1]]) * 0.93, "Projected ->", fontsize=9, color="#333333")
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Net Revenues ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 3 — Consolidated Net Revenues by Operating Segment (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
generated.append((finish_chart(fig, ax, "chart_03_revenue_by_product_stacked_area.png",
    "ICE FY2023/FY2025 10-K Note 19, Q3 2026 10-Q Note 15; FY26E–FY31E Base Case [ASSUMPTION]."),
    "Financial Performance (Core)", "Net Revenue by Segment Stacked Area"))

# ── 4. chart_04 (CORE PRIORITY): Revenue by Geography Stacked Bar ──
us_rev  = get_row(ws_rev, 52)
for_rev = get_row(ws_rev, 53)
fig, ax = plt.subplots(figsize=(9, 5.0))
ax.bar(x, us_rev, width=0.6, label="United States", color=NAVY)
ax.bar(x, for_rev, width=0.6, bottom=us_rev, label="Foreign Countries (Primarily UK, EU, Canada, SG)", color=LTBLUE)
for i, (u, f) in enumerate(zip(us_rev, for_rev)):
    tot = u + f
    ax.text(i, u * 0.5, f"{u/tot*100:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
    ax.text(i, u + f * 0.5, f"{f/tot*100:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", linestyle="--", linewidth=1.1)
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Net Revenues ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 4 — Consolidated Net Revenues by Geography (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
generated.append((finish_chart(fig, ax, "chart_04_revenue_by_geography_stacked_bar.png",
    "ICE FY2023/FY2025 10-K Note 19 Geographical Information; FY26E–FY31E Base Case [ASSUMPTION]."),
    "Financial Performance (Core)", "Net Revenue by Geography Stacked Bar"))

# ── 5. chart_05: Recurring vs. Net Transaction Revenue Mix ──
rec_rev = get_row(ws_rev, 46)
tx_rev  = get_row(ws_rev, 47)
rec_pct = [r / (r + t) * 100 for r, t in zip(rec_rev, tx_rev)]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
ax1.bar(x, rec_rev, width=0.58, label="Recurring Revenues ($M)", color=NAVY)
ax1.bar(x, tx_rev, width=0.58, bottom=rec_rev, label="Net Transaction Revenues ($M)", color=TEAL, alpha=0.82)
ax2 = ax1.twinx()
ax2.plot(x, rec_pct, color=ORANGE, marker="s", linewidth=2.0, label="Recurring % of Net Rev")
ax2.set_ylim(30, 70)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("Recurring Mix (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.spines["top"].set_visible(False)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax1.set_ylabel("Net Revenues ($M)", fontsize=10.5, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("Figure 5 — Recurring vs. Net Transaction Revenue Mix (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
generated.append((finish_chart(fig, ax1, "chart_05_recurring_vs_transaction_mix.png",
    "ICE FY2023/FY2025 10-K MD&A, Q3 2026 10-Q Table 49; FY26E–FY31E Base Case [ASSUMPTION]."),
    "Business Model Quality", "Recurring vs. Net Transaction Revenue Mix"))

# ── 6. chart_06: Exchanges Sub-Line Net Revenue Evolution ──
ex_en = get_row(ws_rev, 6)
ex_fn = get_row(ws_rev, 8)
ex_ag = get_row(ws_rev, 7)
ex_ce = [g - t for g, t in zip(get_row(ws_rev, 9), get_row(ws_rev, 16))]
ex_da = [d + l + o for d, l, o in zip(get_row(ws_rev, 11), get_row(ws_rev, 12), get_row(ws_rev, 10))]
fig, ax = plt.subplots(figsize=(9, 4.8))
b = np.zeros(len(x))
for vals, lbl, col in [
    (ex_en, "Energy Futures & Options (Brent/TTF/Gas/Power)", NAVY),
    (ex_da, "Exchange Data, Listings & OTC", BLUE),
    (ex_fn, "Financials Futures & Options (Euribor/SONIA/MSCI)", TEAL),
    (ex_ce, "NYSE Cash Equities & Options (Net of TBE)", GREEN),
    (ex_ag, "Agriculture & Metals Futures", ORANGE),
]:
    ax.bar(x, vals, width=0.58, bottom=b, label=lbl, color=col)
    b += np.array(vals)
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", linestyle="--", linewidth=1.0)
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Exchanges Net Revenues ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 6 — Exchanges Segment Sub-Line Net Revenue Growth (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.5)
generated.append((finish_chart(fig, ax, "chart_06_exchanges_subsegment_breakdown.png",
    "ICE FY2023/FY2025 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION]."),
    "Segment Deep-Dive", "Exchanges Sub-Line Net Revenue Growth"))

# ── 7. chart_07: FIDS Sub-Line Revenue Breakdown ──
f_da = get_row(ws_rev, 23)
f_nt = get_row(ws_rev, 24)
f_cd = get_row(ws_rev, 22)
f_ex = get_row(ws_rev, 21)
fig, ax = plt.subplots(figsize=(9, 4.8))
b = np.zeros(len(x))
for vals, lbl, col in [
    (f_da, "Fixed Income Data & Analytics (Pricing & Indices)", NAVY),
    (f_nt, "Data & Network Technology (ICE Global Network)", BLUE),
    (f_cd, "CDS Clearing (ICE Clear Credit)", TEAL),
    (f_ex, "Fixed Income Execution (ICE Bonds — Pre-MKTX)", ORANGE),
]:
    ax.bar(x, vals, width=0.58, bottom=b, label=lbl, color=col)
    b += np.array(vals)
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", linestyle="--", linewidth=1.0)
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("FIDS Revenues ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 7 — Fixed Income & Data Services (FIDS) Revenue Mix (Standalone Pre-MKTX)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
generated.append((finish_chart(fig, ax, "chart_07_fids_subsegment_breakdown.png",
    "ICE FY2023/FY2025 10-K, Q3 2026 10-Q; Standalone Base Case excluding pending MarketAxess [ASSUMPTION]."),
    "Segment Deep-Dive", "FIDS Sub-Line Revenue Mix"))

# ── 8. chart_08: Mortgage Technology Sub-Line Revenue Breakdown ──
m_sv = get_row(ws_rev, 31)
m_or = get_row(ws_rev, 29)
m_da = get_row(ws_rev, 32)
m_cl = get_row(ws_rev, 30)
fig, ax = plt.subplots(figsize=(9, 4.8))
b = np.zeros(len(x))
for vals, lbl, col in [
    (m_sv, "Servicing Software (Black Knight MSP — Acquired Sep 2023)", NAVY),
    (m_or, "Origination Technology (Encompass LOS)", BLUE),
    (m_da, "Data & Analytics (McDash / Property / AVM)", TEAL),
    (m_cl, "Closing Solutions (Simplifile / MERS)", ORANGE),
]:
    ax.bar(x, vals, width=0.58, bottom=b, label=lbl, color=col)
    b += np.array(vals)
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", linestyle="--", linewidth=1.0)
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Mortgage Technology Revenues ($M)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 8 — Mortgage Technology Life-of-Loan Revenue Evolution (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
generated.append((finish_chart(fig, ax, "chart_08_mortgage_tech_subsegment_breakdown.png",
    "ICE FY2023/FY2025 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION]."),
    "Segment Deep-Dive", "Mortgage Technology Sub-Line Evolution"))

# ── 9. chart_10: GAAP Operating Margin vs Adjusted Operating Margin & EBITDA Margin ──
ebit_mgn   = [v * 100 for v in get_row(ws_is, 23)]
adj_op_mgn = [v * 100 for v in get_row(ws_is, 46)]
ebitda_mgn = [v * 100 for v in get_row(ws_is, 25)]
fig, ax = plt.subplots(figsize=(9, 4.8))
ax.plot(x, ebitda_mgn, color=NAVY, marker="o", linewidth=2.3, label="GAAP EBITDA Margin (%)")
ax.plot(x, adj_op_mgn, color=GREEN, marker="s", linewidth=2.3, label="Adjusted Operating Margin (Non-GAAP, %)")
ax.plot(x, ebit_mgn,   color=ORANGE, marker="^", linewidth=2.3, label="GAAP Operating Margin (Incl. Acq Amort, %)")
for i in [0, 3, 4, 9]:
    ax.text(i, ebitda_mgn[i] + 1.0, f"{ebitda_mgn[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.text(i, ebit_mgn[i] - 2.3, f"{ebit_mgn[i]:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=ORANGE)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.0)
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax.set_ylim(40, 76)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("Margin (% of Net Revenues)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 9 — GAAP vs. Non-GAAP Operating Margin & EBITDA Margin Expansion", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=False, fontsize=9)
generated.append((finish_chart(fig, ax, "chart_10_gaap_vs_adjusted_margins.png",
    "ICE 10-K/10-Q GAAP & Non-GAAP Reconciliations; FY26E–FY31E Base Case [ASSUMPTION]."),
    "Profitability", "GAAP vs. Adjusted Margin Expansion"))

# ── 10. chart_11: GAAP Diluted EPS vs Adjusted Diluted EPS ──
gaap_eps = get_row(ws_is, 42)
adj_eps  = get_row(ws_is, 48)
fig, ax = plt.subplots(figsize=(9, 4.8))
w = 0.36
ax.bar(x - w/2, gaap_eps, width=w, color=LTBLUE, label="GAAP Diluted EPS ($)")
ax.bar(x + w/2, adj_eps,  width=w, color=NAVY,   label="Adjusted Diluted EPS (Non-GAAP, $)")
for i, (g, a) in enumerate(zip(gaap_eps, adj_eps)):
    ax.text(i + w/2, a + 0.25, f"${a:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.0)
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Diluted EPS (USD)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(adj_eps) * 1.18)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 10 — GAAP vs. Adjusted Diluted Earnings Per Share (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
generated.append((finish_chart(fig, ax, "chart_11_eps_trajectory_gaap_vs_adj.png",
    "ICE 10-K/10-Q GAAP & Non-GAAP Reconciliations; FY26E–FY31E Base Case [ASSUMPTION]."),
    "Earnings Power", "GAAP vs. Adjusted Diluted EPS Trajectory"))

# ── 11. chart_12: Operating Cash Flow, CapEx & Free Cash Flow ──
cfo_vals  = get_row(ws_cf, 13)
capex_abs = [abs(v) for v in get_row(ws_cf, 16)]
fcf_vals  = get_row(ws_cf, 20)
fcf_mgn   = [v * 100 for v in get_row(ws_cf, 21)]
fig, ax1 = plt.subplots(figsize=(9, 4.8))
ax1.bar(x - 0.18, cfo_vals, width=0.35, color=LTBLUE, label="Operating Cash Flow (CFO, $M)")
ax1.bar(x + 0.18, fcf_vals, width=0.35, color=NAVY,   label="GAAP Free Cash Flow ($M)")
for i, v in enumerate(fcf_vals):
    ax1.text(i + 0.18, v + 140, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x, fcf_mgn, color=GREEN, marker="o", linewidth=2.2, label="FCF Margin (% of Net Rev)")
ax2.set_ylim(20, 65)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("FCF Margin (%)", fontsize=10.5, fontweight="bold", color=GREEN)
ax2.spines["top"].set_visible(False)
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax1.set_ylabel("Cash Flow ($M)", fontsize=10.5, fontweight="bold")
ax1.set_ylim(0, max(cfo_vals) * 1.18)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("Figure 11 — Operating Cash Flow, GAAP Free Cash Flow & FCF Margin (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
generated.append((finish_chart(fig, ax1, "chart_12_fcf_and_conversion.png",
    "ICE Cash Flow Statements (10-K/10-Q); FY26E–FY31E Base Case [ASSUMPTION]."),
    "Cash Generation", "CFO, GAAP FCF & FCF Margin"))

# ── 12. chart_13: Corporate Deleveraging & Capital Return ──
gross_debt = get_row(ws_bs, 53)
net_debt   = get_row(ws_bs, 55)
lev_ratio  = get_row(ws_bs, 57)
fig, ax1 = plt.subplots(figsize=(9, 4.8))
ax1.bar(x - 0.18, gross_debt, width=0.35, color=NAVY, label="Corporate Gross Debt ($M)")
ax1.bar(x + 0.18, net_debt,   width=0.35, color=LTBLUE, label="Corporate Net Debt (Ex-Escrow/Unrestr., $M)")
ax2 = ax1.twinx()
ax2.plot(x, lev_ratio, color=RED, marker="D", linewidth=2.2, label="Gross Debt / GAAP EBITDA (x)")
for i, v in enumerate(lev_ratio):
    ax2.text(i, v + 0.14, f"{v:.1f}x", ha="center", fontsize=8, fontweight="bold", color=RED)
ax2.set_ylim(0, 5.5)
ax2.set_ylabel("Gross Leverage (x EBITDA)", fontsize=10.5, fontweight="bold", color=RED)
ax2.spines["top"].set_visible(False)
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.0)
ax1.set_xticks(x)
ax1.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax1.set_ylabel("Corporate Debt ($M)", fontsize=10.5, fontweight="bold")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_title("Figure 12 — Standalone Corporate Deleveraging Trajectory (Excludes Clearing Collateral)", fontsize=12.5, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=False, fontsize=8.8)
generated.append((finish_chart(fig, ax1, "chart_13_deleveraging_and_capital_return.png",
    "ICE Balance Sheets (10-K/Q3 2026 10-Q Note 8); FY26E–FY31E Standalone Model [ASSUMPTION]."),
    "Balance Sheet & Leverage", "Corporate Debt & Gross Leverage Trajectory"))

# ── 13. chart_14: Capital Allocation (Buybacks + Dividends) ──
buybacks  = [abs(v) for v in get_row(ws_cf, 24)]
dividends = [abs(v) for v in get_row(ws_cf, 25)]
fig, ax = plt.subplots(figsize=(9, 4.6))
ax.bar(x, dividends, width=0.56, color=NAVY, label="Cash Dividends Paid ($M)")
ax.bar(x, buybacks,  width=0.56, bottom=dividends, color=GREEN, label="Common Stock Repurchases ($M)")
for i, (d, b_v) in enumerate(zip(dividends, buybacks)):
    ax.text(i, d + b_v + 90, f"${d+b_v:,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.0)
ax.set_xticks(x)
ax.set_xticklabels(ANN_YRS, rotation=25, ha="right", fontsize=9)
ax.set_ylabel("Capital Returned to Stockholders ($M)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(d + b_v for d, b_v in zip(dividends, buybacks)) * 1.18)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 13 — Shareholder Capital Returns: Dividends & Buyback Resumption (FY2022A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
generated.append((finish_chart(fig, ax, "chart_14_capital_returns.png",
    "ICE Cash Flow Statements (10-K/Q3 2026 10-Q); buybacks paused FY23–24 post-Black Knight, resumed FY25 [ASSUMPTION]."),
    "Capital Allocation", "Dividends & Share Repurchases"))

# ── 14. chart_26: Debt Maturity Wall (Exact Q3 2026 Form 10-Q Note 8!) ──
mat_yrs  = ["CP", "2027", "2028", "2029", "2030", "2031", "2032", "2033", "2036", "2040", "2048+", "2060+"]
# Exact carrying values from Q3 2026 10-Q Table 29 ($M):
# CP 962 | 2027: 1497+500=1997 | 2028: 967+598+596=2161 | 2029: 1246+1240=2486 | 2030: 1243 | 2031: 641+745+1086=2472
# 2032: 1491 | 2033: 1492+641=2133 | 2036: 737 | 2040: 1235 | 2048-52: 1234+1225+1469=3928 | 2060-62: 1474+985=2459
mat_leg  = [962, 1997, 2161, 1246, 1243, 1386, 1491, 1492,    0, 1235, 3928, 2459]
mat_mktx = [  0,    0,    0, 1240,    0, 1086,    0,  641,  737,    0,    0,    0]
xm = np.arange(len(mat_yrs))
fig, ax = plt.subplots(figsize=(9, 4.6))
ax.bar(xm, mat_leg,  width=0.6, color=NAVY,   label="Existing Legacy Notes & Commercial Paper ($19.6B)")
ax.bar(xm, mat_mktx, width=0.6, bottom=mat_leg, color=ORANGE, label="Aug 2026 Senior Notes for MarketAxess ($3.7B Carrying)")
for i, (l_v, m_v) in enumerate(zip(mat_leg, mat_mktx)):
    ax.text(i, l_v + m_v + 80, f"${l_v+m_v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
ax.set_xticks(xm)
ax.set_xticklabels(mat_yrs, fontsize=9)
ax.set_ylabel("Carrying Value ($M)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 4600)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 14 — Corporate Debt Maturity Schedule as of Sep 30, 2026 (12Y Avg Maturity, 3.9% Avg Cost)", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
generated.append((finish_chart(fig, ax, "chart_26_debt_maturity_profile.png",
    "ICE Q3 2026 Form 10-Q Note 8 (Total Carrying Debt $23,304M; Weighted Avg Maturity 12 yrs, Avg Cost 3.9%)."),
    "Balance Sheet & Debt", "Senior Notes Debt Maturity Wall"))

# ── 15. chart_28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (FLOAT FORMAT!) ──
w_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(81, 86)]
g_vals = [float(ws_dcf.cell(80, c).value) * 100 for c in range(3, 8)]
mat    = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(81, 86)], dtype=float)
df_hm  = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])

fig, ax = plt.subplots(figsize=(7.6, 5.2))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=178.49,
            cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
            annot_kws={"size": 10, "weight": "bold"})
# Highlight base center cell (2,2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 15 — Perpetuity DCF Sensitivity Heatmap ($/Share; Center = $199.23)", fontsize=12, fontweight="bold", pad=12)
plt.yticks(rotation=0)
generated.append((finish_chart(fig, None, "chart_28_dcf_sensitivity_heatmap.png",
    "ICE Financial Model (DCF tab, live SUMPRODUCT 5x5 grid; Base WACC 8.21%, g 2.75%; Current Price $178.49)."),
    "Valuation (Core)", "DCF 5x5 WACC x Terminal g Heatmap"))

# ── 16. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall ──
pv_fcf = float(ws_dcf["C54"].value) / 1000.0
pv_tv  = float(ws_dcf["C55"].value) / 1000.0
ev_val = float(ws_dcf["C56"].value) / 1000.0
debt_v = float(ws_dcf["C57"].value) / 1000.0  # negative
nci_v  = float(ws_dcf["C59"].value) / 1000.0  # negative
cash_v = float(ws_dcf["C60"].value) / 1000.0
eqi_v  = float(ws_dcf["C61"].value) / 1000.0
eq_val = float(ws_dcf["C62"].value) / 1000.0

wf_lbls = ["PV Explicit\n5Y UFCF", "PV Terminal\nValue", "Implied\nEV", "Less:\nGross Debt", "Less:\nNCI", "Plus: Corp &\nEscrow Cash", "Plus: Equity\nInvestments", "Implied\nEquity Val"]
wf_vals = [pv_fcf, pv_tv, ev_val, debt_v, nci_v, cash_v, eqi_v, eq_val]
wf_bots = [0, pv_fcf, 0, ev_val + debt_v, ev_val + debt_v + nci_v, ev_val + debt_v + nci_v, ev_val + debt_v + nci_v + cash_v, 0]
wf_hgts = [pv_fcf, pv_tv, ev_val, abs(debt_v), abs(nci_v), cash_v, eqi_v, eq_val]
wf_cols = [BLUE, LTBLUE, NAVY, RED, RED, GREEN, GREEN, NAVY]

fig, ax = plt.subplots(figsize=(9.2, 4.8))
xw = np.arange(len(wf_lbls))
ax.bar(xw, wf_hgts, bottom=wf_bots, width=0.58, color=wf_cols, alpha=0.9)
for i, (v, b_v, h_v) in enumerate(zip(wf_vals, wf_bots, wf_hgts)):
    top_y = b_v + h_v
    txt = f"${v:,.1f}B" if v >= 0 else f"-${abs(v):,.1f}B"
    ax.text(i, top_y + 2.5, txt, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
ax.set_xticks(xw)
ax.set_xticklabels(wf_lbls, fontsize=8.5)
ax.set_ylabel("Value (USD Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, ev_val * 1.16)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_title("Figure 16 — Standalone Base Case DCF Enterprise-to-Equity Bridge ($199.23/sh)", fontsize=12, fontweight="bold", pad=12)
generated.append((finish_chart(fig, ax, "chart_29_dcf_ev_to_equity_bridge.png",
    "ICE Financial Model (DCF tab); Q3 2026 10-Q bridge strictly excludes $116.1B pass-through clearing collateral."),
    "Valuation", "DCF EV-to-Equity Value Bridge Waterfall"))

# ── 17. chart_30: Comps Scatter — FY27E Revenue Growth vs EV/FY27E EBITDA ──
p_names, p_gr, p_ev_eb = [], [], []
for r_i in range(6, 13):
    nm = ws_comp.cell(r_i, 2).value
    tkr = nm.split("(")[-1].replace(")", "")
    p_names.append(tkr)
    p_gr.append(float(ws_comp.cell(r_i, 10).value) * 100)
    p_ev_eb.append(float(ws_comp.cell(r_i + 18, 6).value))
ice_gr = float(ws_comp["J20"].value) * 100
ice_ev_eb = float(ws_comp["F38"].value)

fig, ax = plt.subplots(figsize=(8.6, 5.0))
ax.scatter(p_gr, p_ev_eb, s=110, color=BLUE, alpha=0.85, edgecolors=NAVY, linewidth=1.2, label="Exchange & Financial Data Peers")
for tkr, gx, my in zip(p_names, p_gr, p_ev_eb):
    ax.annotate(tkr, (gx, my), xytext=(6, 4), textcoords="offset points", fontsize=9.5, fontweight="bold", color=NAVY)
ax.scatter([ice_gr], [ice_ev_eb], s=180, color=RED, marker="*", zorder=6, label=f"ICE (Subject): {ice_gr:.1f}% Gr, {ice_ev_eb:.1f}x")
ax.annotate("ICE (Discount!)", (ice_gr, ice_ev_eb), xytext=(8, -12), textcoords="offset points", fontsize=10, fontweight="bold", color=RED)
# Trendline across peers
z = np.polyfit(p_gr, p_ev_eb, 1)
xs = np.linspace(min(p_gr) - 0.5, max(p_gr) + 0.5, 50)
ax.plot(xs, np.poly1d(z)(xs), color=GREY, linestyle="--", linewidth=1.2, label="Peer Regression Line")
ax.set_xlabel("FY2027E Consensus Net Revenue Growth (%)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("EV / FY2027E EBITDA (x)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax.set_title("Figure 17 — Valuation vs. Growth: ICE Trades ~21% Below Peer EV/EBITDA Regression", fontsize=12, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=9)
generated.append((finish_chart(fig, ax, "chart_30_comps_growth_vs_multiple.png",
    "Yahoo Finance consensus & market data (Nov 27, 2026); ICE Financial Model Comparable Companies tab."),
    "Relative Valuation", "Comps Growth vs. EV/EBITDA Scatter"))

# ── 18. chart_31: Peer Trading Multiples Comparison Bar Chart (EV/EBITDA & P/E) ──
all_tkrs = p_names + ["ICE"]
all_eveb = p_ev_eb + [ice_ev_eb]
all_pe   = [float(ws_comp.cell(r_i + 18, 7).value) for r_i in range(6, 13)] + [float(ws_comp["G38"].value)]
med_eveb = float(ws_comp["F34"].value)
med_pe   = float(ws_comp["G34"].value)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 4.6))
xp = np.arange(len(all_tkrs))
cols_p = [BLUE]*len(p_names) + [RED]
ax1.bar(xp, all_eveb, color=cols_p, width=0.6)
ax1.axhline(med_eveb, color=NAVY, linestyle="--", linewidth=1.5, label=f"Peer Median: {med_eveb:.1f}x")
for i, v in enumerate(all_eveb):
    ax1.text(i, v + 0.4, f"{v:.1f}x", ha="center", fontsize=8.5, fontweight="bold")
ax1.set_xticks(xp); ax1.set_xticklabels(all_tkrs, fontsize=9, fontweight="bold")
ax1.set_ylabel("EV / FY2027E EBITDA (x)", fontsize=10, fontweight="bold")
ax1.set_title("EV / FY2027E EBITDA", fontsize=11.5, fontweight="bold")
ax1.set_ylim(0, max(all_eveb) * 1.18)
ax1.legend(loc="upper left", frameon=False, fontsize=8.8)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(xp, all_pe, color=cols_p, width=0.6)
ax2.axhline(med_pe, color=NAVY, linestyle="--", linewidth=1.5, label=f"Peer Median: {med_pe:.1f}x")
for i, v in enumerate(all_pe):
    ax2.text(i, v + 0.5, f"{v:.1f}x", ha="center", fontsize=8.5, fontweight="bold")
ax2.set_xticks(xp); ax2.set_xticklabels(all_tkrs, fontsize=9, fontweight="bold")
ax2.set_ylabel("FY2027E Adjusted P/E (x)", fontsize=10, fontweight="bold")
ax2.set_title("FY2027E Adjusted P/E", fontsize=11.5, fontweight="bold")
ax2.set_ylim(0, max(all_pe) * 1.18)
ax2.legend(loc="upper left", frameon=False, fontsize=8.8)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 18 — Peer Valuation Multiples Benchmarking (ICE vs. 7 U.S. Peers)", fontsize=12.5, fontweight="bold", y=0.99)
generated.append((finish_chart(fig, None, "chart_31_peer_multiples_comparison.png",
    "Yahoo Finance consensus & market data (Nov 27, 2026); ICE Financial Model Comparable Companies tab.", tight_rect=(0, 0.04, 1, 0.94)),
    "Relative Valuation", "Peer EV/EBITDA & P/E Bar Comparison"))

# ── 19. chart_32 (CORE PRIORITY): Valuation Football Field ──
ff_methods = [
    "52-Week Trading Range\n(0% Weight)",
    "Trading Comps: P/E\n(FY27E Adj. EPS, 20%)",
    "Trading Comps: EV/EBITDA\n(FY27E EBITDA, 20%)",
    "DCF: Exit Multiple\n(16.0x ±1.0x EoY, 25%)",
    "DCF: Perpetuity Growth\n(g 2.75% ±25bps, 35%)",
]
ff_rows = [10, 9, 8, 7, 6]
ff_lows  = [float(ws_val.cell(r, 3).value) for r in ff_rows]
ff_bases = [float(ws_val.cell(r, 4).value) for r in ff_rows]
ff_highs = [float(ws_val.cell(r, 5).value) for r in ff_rows]
cur_px   = float(ws_val["C14"].value)
tgt_px   = float(ws_val["C15"].value)

fig, ax = plt.subplots(figsize=(9.2, 5.0))
yf_pos = np.arange(len(ff_methods))
ff_cols = [LTGREY, GREEN, TEAL, BLUE, NAVY]
for i, (lo, ba, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor="#333333", linewidth=0.6)
    ax.scatter([ba], [i], color="white", edgecolor="#111111", s=45, zorder=5)
    ax.text(lo - 2.5, i, f"${lo:.0f}", va="center", ha="right", fontsize=9.5, fontweight="bold")
    ax.text(hi + 2.5, i, f"${hi:.0f}", va="center", ha="left", fontsize=9.5, fontweight="bold")

ax.axvline(cur_px, color=RED, linestyle="--", linewidth=2.0, label=f"Current Price: ${cur_px:.2f}")
ax.axvline(tgt_px, color="#000000", linestyle="-", linewidth=2.2, label=f"12M Target Price: ${tgt_px:.2f} (+21.0%)")
ax.set_xlim(120, 305)
ax.set_yticks(yf_pos)
ax.set_yticklabels(ff_methods, fontsize=9.5, fontweight="bold")
ax.set_xlabel("Implied Equity Value Per Share (USD)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 19 — Intercontinental Exchange (ICE) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#CCCCCC", fontsize=9.5)
ax.spines["left"].set_visible(False)
generated.append((finish_chart(fig, ax, "chart_32_valuation_football_field.png",
    "ICE Financial Model (Valuation Summary tab); market prices as of Nov 27, 2026."),
    "Valuation (Core)", "Valuation Football Field"))

# ── 20. chart_33: Bear / Base / Bull & Probability-Weighted Target Prices ──
sc_lbls = ["Bear Case\n(25% Prob)", "Current Price\n(Nov 27, 2026)", "Base Case Target\n(50% Prob)", "Prob-Weighted\nExpected Value", "Bull Case\n(25% Prob)"]
sc_vals = [float(ws_val["F23"].value), cur_px, float(ws_val["F24"].value), float(ws_val["F26"].value), float(ws_val["F25"].value)]
sc_cols = [ORANGE, GREY, NAVY, BLUE, GREEN]
fig, ax = plt.subplots(figsize=(8.8, 4.6))
xs_p = np.arange(len(sc_lbls))
ax.bar(xs_p, sc_vals, width=0.55, color=sc_cols, alpha=0.9)
ax.axhline(cur_px, color=RED, linestyle="--", linewidth=1.4)
for i, v in enumerate(sc_vals):
    ret = (v / cur_px - 1) * 100
    lbl_top = f"${v:.2f}\n({ret:+.1f}%)" if i != 1 else f"${v:.2f}\n(Current)"
    ax.text(i, v + 4, lbl_top, ha="center", va="bottom", fontsize=9, fontweight="bold", color="#222222")
ax.set_xticks(xs_p)
ax.set_xticklabels(sc_lbls, fontsize=9.5, fontweight="bold")
ax.set_ylabel("Share Price (USD)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(sc_vals) * 1.22)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 20 — Scenario Valuation Range: Asymmetric Risk/Reward (+45% Bull vs. -2% Bear)", fontsize=12, fontweight="bold", pad=12)
generated.append((finish_chart(fig, ax, "chart_33_scenario_target_prices.png",
    "ICE Financial Model (Valuation Summary & Scenarios tabs); Base Case Buy rating ($216 Target)."),
    "Scenario Analysis", "Bear / Base / Bull Implied Prices"))

# ── Verify all PNGs via Pillow & Write chart_index.txt ──
lines = [
    "INTERCONTINENTAL EXCHANGE, INC. (NYSE: ICE) — CHART INDEX",
    "Date: 2026-11-28 | Resolution: 300 DPI | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    "=" * 90,
    f"Total Charts Generated: {len(generated)}",
    "",
]
for idx, (path, sec, desc) in enumerate(generated, 1):
    with Image.open(path) as im:
        w_px, h_px = im.size
    sz_kb = path.stat().st_size / 1024.0
    lines.append(f"{idx:2d}. {path.name:48s} | {sec:28s} | {desc} ({w_px}x{h_px}px, {sz_kb:.0f} KB)")

lines += [
    "",
    "OMITTED CATALOG CHARTS (Disclosed per No-Fabrication Rule):",
    "- Customer Cohort / LTV-CAC / NRR charts: ICE does not disclose customer-level cohorts or LTV/CAC in SEC 10-K/10-Q filings.",
    "- Private Funding Rounds: Not applicable (ICE has been publicly listed on the NYSE since November 2005).",
    "- MarketAxess Pro Forma Segment Charts: MarketAxess acquisition is pending (expected close Q1 2027); standalone financials modeled to avoid unclosed M&A distortion.",
]

index_path = OUT_DIR / "chart_index.txt"
index_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
print(f"Generated {len(generated)} charts + {index_path}")
for ln in lines[4:4+len(generated)]:
    print(" ", ln)
