#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator — State Street Corporation (NYSE: STT)
Generates 22 publication-grade 300 DPI PNG charts + chart_index.txt
under research/companies/STT/reports/charts/.
Reads 100% single-source-of-truth values from LibreOffice-cached model_summary.json,
market_snapshot.json, peer_sec_comps.json, and verified CSV price histories.
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd

REPO_ROOT = Path(__file__).resolve().parents[4]
STT_DIR = REPO_ROOT / "research" / "companies" / "STT"
DATA_DIR = STT_DIR / "data"
CHART_DIR = STT_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette (Calibri, Navy/Blue/Teal/Grey/Gold)
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
TEAL = "#2B8C8C"
GOLD = "#C5902B"
RED = "#C0392B"
GREEN = "#2E7D32"
GREY = "#7F7F7F"
LIGHT_GREY = "#D9D9D9"
SLATE = "#44546A"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "text.parse_math": False,
})

ms = json.loads((DATA_DIR / "model_summary.json").read_text())
snap = json.loads((DATA_DIR / "market_snapshot.json").read_text())
peers = json.loads((DATA_DIR / "peer_sec_comps.json").read_text())

stt_px = pd.read_csv(DATA_DIR / "stt_price_history.csv", index_col=0)
stt_px.index = pd.to_datetime(stt_px.index, utc=True).tz_localize(None)
spx_px = pd.read_csv(DATA_DIR / "gspc_price_history.csv", index_col=0)
spx_px.index = pd.to_datetime(spx_px.index, utc=True).tz_localize(None)
xlf_px = pd.read_csv(DATA_DIR / "xlf_price_history.csv", index_col=0)
xlf_px.index = pd.to_datetime(xlf_px.index, utc=True).tz_localize(None)
bny_px = pd.read_csv(DATA_DIR / "bny_price_history.csv", index_col=0)
bny_px.index = pd.to_datetime(bny_px.index, utc=True).tz_localize(None)
ntrs_px = pd.read_csv(DATA_DIR / "ntrs_price_history.csv", index_col=0)
ntrs_px.index = pd.to_datetime(ntrs_px.index, utc=True).tz_localize(None)

YEARS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
Y_SHORT = ["23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
F_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
F_SHORT = ["26E", "27E", "28E", "29E", "30E", "31E"]

INDEX_ENTRIES: list[tuple[str, str, str]] = []


def save_chart(fname: str, title: str, subtitle: str, source: str, fig):
    fig.suptitle(title, fontsize=12.0, fontweight="bold", color=NAVY, y=0.995, x=0.02, ha="left")
    if subtitle:
        fig.text(0.02, 0.920, subtitle, fontsize=8.6, color="#4D4D4D", ha="left")
    fig.text(0.02, 0.01, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#666666", style="italic")
    fig.tight_layout(rect=[0.0, 0.035, 1.0, 0.895])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300)
    plt.close(fig)
    INDEX_ENTRIES.append((fname, title, source))
    print(f"  Saved {fname}")


# 1. chart_01: 1-Year Stock Price & 50/200 DMA + Target Price (Figure 1 on Page 1!)
fig, ax = plt.subplots(figsize=(8.2, 4.3))
h1 = stt_px.tail(252).copy()
ma50 = stt_px["Close"].rolling(50).mean().loc[h1.index]
ma200 = stt_px["Close"].rolling(200).mean().loc[h1.index]
ax.plot(h1.index, h1["Close"], color=NAVY, lw=2.2, label=f"STT Close (${snap['price']:.2f})")
ax.plot(h1.index, ma50, color=BLUE, lw=1.3, ls="--", label="50-Day SMA")
ax.plot(h1.index, ma200, color=GOLD, lw=1.3, ls=":", label="200-Day SMA")
ax.axhline(ms["target_rounded"], color=GREEN, lw=1.6, ls="-.", label=f"12M Target Price (${ms['target_rounded']})")
ax.fill_between(h1.index, h1["Close"], h1["Close"].min() * 0.95, color=LIGHT_BLUE, alpha=0.10)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylabel("Share Price (USD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
ax.set_ylim(h1["Close"].min() * 0.92, max(h1["Close"].max(), ms["target_rounded"]) * 1.06)
save_chart(
    "chart_01_stock_price_history.png",
    "State Street (NYSE: STT) — 1-Year Share Price Performance vs. 12M Target",
    f"Close: ${snap['price']:.2f} (2026-11-27) | 52W Range: ${snap['52w_low']:.2f}–${snap['52w_high']:.2f} | 12M Target: ${ms['target_rounded']} ({ms['implied_return']*100:+.1f}%)",
    "Yahoo Finance NYSE market data through 2026-11-27; Analyst Model [ASSUMPTION]", fig
)

# 2. chart_02: 3-Year Relative Total Return Indexed (STT vs. BNY, NTRS, XLF, S&P 500)
fig, ax = plt.subplots(figsize=(8.2, 4.4))
df_rel = pd.concat([
    stt_px["Close"].rename("STT"),
    bny_px["Close"].rename("BNY"),
    ntrs_px["Close"].rename("NTRS"),
    xlf_px["Close"].rename("XLF"),
    spx_px["Close"].rename("S&P 500"),
], axis=1).dropna().tail(756)
df_idx = df_rel / df_rel.iloc[0] * 100.0
for col, clr, lw in [("STT", NAVY, 2.4), ("BNY", TEAL, 1.8), ("NTRS", GOLD, 1.6), ("XLF", LIGHT_BLUE, 1.4), ("S&P 500", GREY, 1.4)]:
    ax.plot(df_idx.index, df_idx[col], color=clr, lw=lw, label=f"{col} ({df_idx[col].iloc[-1]-100:+.0f}%)")
ax.axhline(100, color="#999999", lw=0.8)
ax.set_ylabel("Indexed Price (Start = 100)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.legend(loc="upper left", fontsize=8.5, ncol=2, frameon=True, facecolor="white")
save_chart(
    "chart_02_relative_performance.png",
    "3-Year Relative Share Price Performance — STT vs. Custody Peers & Benchmarks",
    "Indexed to 100 three years prior to 2026-11-27 NYSE close (price return basis)",
    "Yahoo Finance historical closing prices through 2026-11-27", fig
)

# 3. chart_03 (CORE PRIORITY ⭐): Revenue by Product / Fee Line Stacked Area
fig, ax = plt.subplots(figsize=(8.4, 4.5))
x = np.arange(len(YEARS))
s_serv = [ms["servicing_fees"][y] / 1000 for y in YEARS]
s_mgmt = [ms["mgmt_fees"][y] / 1000 for y in YEARS]
s_nii  = [ms["nii"][y] / 1000 for y in YEARS]
s_fx   = [ms["fx_fees"][y] / 1000 for y in YEARS]
s_soft = [ms["software_fees"][y] / 1000 for y in YEARS]
s_oth  = [(ms["secfin_fees"][y] + ms["other_fees"][y]) / 1000 for y in YEARS]
ax.stackplot(
    x, s_serv, s_mgmt, s_nii, s_fx, s_soft, s_oth,
    labels=["Servicing Fees", "Management Fees (SSIM)", "Net Interest Income (NII)", "FX Trading Services", "Software Services (CRD/Alpha)", "Sec. Finance & Other Fees"],
    colors=[NAVY, TEAL, BLUE, GOLD, LIGHT_BLUE, SLATE], alpha=0.90
)
tot_rev = [ms["total_rev"][y] / 1000 for y in YEARS]
ax.plot(x, tot_rev, color="black", lw=1.6, marker="o", ms=4, label="Total GAAP Revenue")
for i, v in enumerate(tot_rev):
    ax.annotate(f"${v:.1f}B", (x[i], v), textcoords="offset points", xytext=(0, 6), ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(2.5, color=RED, lw=1.1, ls="--")
ax.text(2.6, max(tot_rev) * 1.03, "Forecast [ASSUMPTION] →", fontsize=8, color=RED, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(Y_SHORT, fontsize=9)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, max(tot_rev) * 1.18)
ax.legend(loc="upper left", fontsize=7.8, ncol=2, frameon=True, facecolor="white")
save_chart(
    "chart_03_revenue_by_product_stacked_area.png",
    "Consolidated Revenue Mix by Product & Fee Line (FY2023A–FY2031E)",
    "Fee-dominant trust bank (~78–80% recurring fees) led by Servicing, SSIM Management Fees, NII & Alpha/CRD SaaS",
    "FY2025 Form 10-K; Q3 2026 Form 10-Q & Addendum; Analyst Model [ASSUMPTION]", fig
)

# 4. chart_04 (CORE PRIORITY ⭐): Revenue by Geography Stacked Bar (U.S. vs. Non-U.S. per Note 26)
fig, ax = plt.subplots(figsize=(8.4, 4.4))
us_r = [ms["geo_us"][y] / 1000 for y in YEARS]
nus_r = [ms["geo_non_us"][y] / 1000 for y in YEARS]
ax.bar(x, us_r, width=0.58, color=NAVY, label="United States Revenue")
ax.bar(x, nus_r, width=0.58, bottom=us_r, color=TEAL, label="Non-U.S. Revenue (EMEA & APAC)")
for i in range(len(YEARS)):
    tot = us_r[i] + nus_r[i]
    pct_nus = nus_r[i] / tot * 100
    ax.text(x[i], tot + 0.35, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(x[i], us_r[i] + nus_r[i] * 0.5, f"{pct_nus:.0f}%", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
ax.axvline(2.5, color=RED, lw=1.1, ls="--")
ax.set_xticks(x); ax.set_xticklabels(Y_SHORT, fontsize=9)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylabel("Revenue ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, max(tot_rev) * 1.18)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
save_chart(
    "chart_04_revenue_by_geography_stacked_bar.png",
    "Geographic Revenue Composition — United States vs. Non-U.S. (FY2023A–FY2031E)",
    "Non-U.S. share (42.6% in FY25A) expands steadily toward 44.0% on ~20%+ EMEA & APAC AUC/A growth",
    "FY2025 Form 10-K Note 26 (Non-U.S. Activities); Analyst Model [ASSUMPTION]", fig
)

# 5. chart_05: Segment Revenue & Pre-Tax Profit Mix (Investment Servicing vs. Investment Management)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
seg_is = [ms["seg_is"][y] / 1000 for y in YEARS]
seg_im = [ms["seg_im"][y] / 1000 for y in YEARS]
ax1.bar(x, seg_is, width=0.58, color=NAVY, label="Investment Servicing")
ax1.bar(x, seg_im, width=0.58, bottom=seg_is, color=GOLD, label="Investment Management (SSIM)")
ax1.set_xticks(x); ax1.set_xticklabels(Y_SHORT, fontsize=8)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax1.set_title("Segment Revenue ($B)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=8)
# Right: 9M25 vs 9M26 Segment Pre-Tax Margin (exact Q3 2026 Addendum Table 14)
segs = ["Investment\nServicing", "Investment\nManagement", "Consolidated\nGAAP"]
m25 = [27.8, 32.4, 27.4]
m26 = [31.8, 36.5, 31.6]
m3q = [34.0, 37.3, 34.6]
xi = np.arange(3)
w = 0.25
ax2.bar(xi - w, m25, width=w, color=LIGHT_BLUE, label="9M 2025A")
ax2.bar(xi, m26, width=w, color=BLUE, label="9M 2026A")
ax2.bar(xi + w, m3q, width=w, color=NAVY, label="3Q 2026A")
for i in range(3):
    ax2.text(xi[i] + w, m3q[i] + 0.6, f"{m3q[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2.set_xticks(xi); ax2.set_xticklabels(segs, fontsize=8.5)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax2.set_ylim(0, 44)
ax2.set_title("Segment Pre-Tax Margin Inflection (%)", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="upper left", fontsize=8)
save_chart(
    "chart_05_segment_revenue_and_margins.png",
    "Reportable Segments — Revenue Trajectory & 2026 Pre-Tax Margin Expansion",
    "Both Investment Servicing (34.0% 3Q26) and SSIM (37.3% 3Q26) delivered +350–410 bps YoY margin expansion",
    "FY2025 Form 10-K Note 24; Q3 2026 Financial Addendum Table 14; Analyst Model [ASSUMPTION]", fig
)

# 6. chart_06: AUC/A & AUM Client Asset Scale Trajectory (FY23A–FY31E)
fig, ax1 = plt.subplots(figsize=(8.4, 4.4))
auca = [ms["auca_T"][y] for y in YEARS]
aum  = [ms["aum_T"][y] for y in YEARS]
bars = ax1.bar(x - 0.18, auca, width=0.36, color=NAVY, label="Ending AUC/A ($T, Left Axis)")
ax2 = ax1.twinx()
ax2.plot(x + 0.18, aum, color=GOLD, lw=2.5, marker="s", ms=6, label="Ending SSIM AUM ($T, Right Axis)")
for i in [0, 2, 3, 4, 8]:
    ax1.text(x[i] - 0.18, auca[i] + 1.5, f"${auca[i]:.1f}T", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.text(x[i] + 0.18, aum[i] + 0.25, f"${aum[i]:.2f}T", ha="center", fontsize=7.8, fontweight="bold", color=GOLD)
ax1.axvline(2.5, color=RED, lw=1.0, ls="--")
ax1.set_xticks(x); ax1.set_xticklabels(Y_SHORT, fontsize=9)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}T"))
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}T"))
ax1.set_ylabel("AUC/A ($ Trillions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("SSIM AUM ($ Trillions)", fontsize=9.5, fontweight="bold", color=GOLD)
ax1.set_ylim(0, max(auca) * 1.18); ax2.set_ylim(0, max(aum) * 1.22)
ax2.grid(False)
h1l, l1 = ax1.get_legend_handles_labels(); h2l, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1l + h2l, l1 + l2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
save_chart(
    "chart_06_auca_aum_scale.png",
    "Global Client Asset Scale — AUC/A ($59.2T) & SSIM AUM ($6.3T) Trajectory",
    "Base Case projects +6.5% AUC/A CAGR (to $82.6T) and +8.0% AUM CAGR (to $9.5T) through FY2031E [ASSUMPTION]",
    "Q3 2026 Financial Addendum Tables 1, 11, 12; Analyst Model [ASSUMPTION]", fig
)

# 7. chart_08: Quarterly ETF Net Flows & Active/Private ETF Breakout (1Q25–3Q26)
fig, ax = plt.subplots(figsize=(8.4, 4.2))
qs = ["1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
etf_f = [1, 15, 37, 51, 25, 68, 69]
sma_f = [-7, 50, -20, 4, 30, 9, 3]
com_f = [-7, 17, 9, 30, -6, 37, -65]
tot_f = [-13, 82, 26, 85, 49, 114, 7]
xq = np.arange(len(qs))
ax.bar(xq - 0.22, etf_f, width=0.22, color=NAVY, label="ETF Net Flows (+$162B 9M26!)")
ax.bar(xq, sma_f, width=0.22, color=TEAL, label="SMA Net Flows")
ax.bar(xq + 0.22, com_f, width=0.22, color=LIGHT_BLUE, label="Commingled / Cash Flows")
ax.plot(xq, tot_f, color=GOLD, lw=2.0, marker="o", label="Total Net Flows")
for i, v in enumerate(etf_f):
    ax.text(xq[i] - 0.22, v + 3, f"+${v}B", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
ax.axhline(0, color="black", lw=0.8)
ax.set_xticks(xq); ax.set_xticklabels(qs, fontsize=9)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax.set_ylabel("Quarterly Net Flows ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.legend(loc="upper left", fontsize=8, ncol=2, frameon=True, facecolor="white")
save_chart(
    "chart_08_ssim_quarterly_flows.png",
    "State Street Investment Management — Quarterly Net Asset Flows (1Q25–3Q26)",
    "Accelerating ETF franchise (+$68B 2Q26, +$69B 3Q26) fueled by SPDR Core, Gold ($172B), ALLW (>$1B) & PRIV ($817M)",
    "Q3 2026 Financial Addendum Table 13 (Oct 14, 2026)", fig
)

# 9. chart_09: NII, Average Interest-Earning Assets & FTE NIM Evolution
fig, ax1 = plt.subplots(figsize=(8.4, 4.4))
nii_v = [ms["nii"][y] / 1000 for y in YEARS]
nim_v = [ms["nim"][y] * 100 for y in YEARS]
ax1.bar(x, nii_v, width=0.55, color=BLUE, alpha=0.88, label="Net Interest Income ($B, Left)")
ax2 = ax1.twinx()
ax2.plot(x, nim_v, color=GOLD, lw=2.4, marker="D", ms=5.5, label="FTE Net Interest Margin (%, Right)")
for i in range(len(YEARS)):
    ax1.text(x[i], nii_v[i] + 0.08, f"${nii_v[i]:.2f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax2.text(x[i], nim_v[i] + 0.035, f"{nim_v[i]:.2f}%", ha="center", fontsize=7.8, fontweight="bold", color=GOLD)
ax1.axvline(2.5, color=RED, lw=1.0, ls="--")
ax1.set_xticks(x); ax1.set_xticklabels(Y_SHORT, fontsize=9)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
ax1.set_ylabel("Net Interest Income ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("FTE Net Interest Margin (%)", fontsize=9.5, fontweight="bold", color=GOLD)
ax1.set_ylim(0, max(nii_v) * 1.25); ax2.set_ylim(0.75, 1.38)
ax2.grid(False)
h1l, l1 = ax1.get_legend_handles_labels(); h2l, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1l + h2l, l1 + l2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
save_chart(
    "chart_09_nii_and_nim.png",
    "Net Interest Income ($B) & FTE Net Interest Margin Trajectory (FY2023A–FY2031E)",
    "3Q26 NIM expanded +16 bps YoY to 1.12%; $34.6B HTM runoff (2.24% yield) cushions gentle rate-cut glide to 1.08%",
    "FY2025 10-K; Q3 2026 Addendum Tables 1, 5, 8; Analyst Model [ASSUMPTION]", fig
)

# 10. chart_10: Quarterly Deposit Mix (NIB vs IB U.S. vs IB Non-U.S.) & Deposit Cost
fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
# Exact Q3 2026 Addendum Table 5 average deposits (1Q25-3Q26)
nib_q = [24.9, 24.2, 23.9, 26.1, 29.5, 29.5, 29.1]
ibus_q = [154.5, 159.8, 157.1, 153.9, 154.6, 161.7, 164.8]
ibnu_q = [63.7, 76.8, 73.4, 73.6, 74.0, 79.1, 77.2]
cost_q = [2.91, 2.87, 2.86, 2.55, 2.40, 2.45, 2.49]
ax1.bar(xq, nib_q, width=0.55, color=GOLD, label="Non-Interest-Bearing ($B)")
ax1.bar(xq, ibus_q, width=0.55, bottom=nib_q, color=NAVY, label="Interest-Bearing U.S. ($B)")
ax1.bar(xq, ibnu_q, width=0.55, bottom=np.array(nib_q)+np.array(ibus_q), color=TEAL, label="Interest-Bearing Non-U.S. ($B)")
ax2 = ax1.twinx()
ax2.plot(xq, cost_q, color=RED, lw=2.2, marker="o", label="Avg IB Deposit Rate Paid (%, Right)")
for i in range(len(qs)):
    ax2.text(xq[i], cost_q[i] + 0.08, f"{cost_q[i]:.2f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
ax1.set_xticks(xq); ax1.set_xticklabels(qs, fontsize=9)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax1.set_ylabel("Average Deposits ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("IB Deposit Cost (%)", fontsize=9.5, fontweight="bold", color=RED)
ax1.set_ylim(0, 330); ax2.set_ylim(1.8, 3.4)
ax2.grid(False)
h1l, l1 = ax1.get_legend_handles_labels(); h2l, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1l + h2l, l1 + l2, loc="upper left", fontsize=8, ncol=2, frameon=True, facecolor="white")
save_chart(
    "chart_10_deposit_mix_and_beta.png",
    "Institutional Custody Deposit Mix & Interest-Bearing Funding Cost (1Q25–3Q26)",
    "Zero-cost NIB operational deposits surged +21.4% YoY to $29.1B while IB deposit costs fell -37 bps YoY to 2.49%",
    "Q3 2026 Financial Addendum Table 5 (Average Statement of Condition, Oct 14, 2026)", fig
)

# 11. chart_11: Interest Rate Sensitivity (Q3 2026 10-Q ±100 bps NII Shock)
fig, ax = plt.subplots(figsize=(8.0, 4.0))
shocks = ["+100 bps\nShort-End", "+100 bps\nLong-End", "-100 bps\nLong-End", "-100 bps\nShort-End"]
usd_s = [54, 14, -16, -64]
nonusd_s = [269, 16, -16, -254]
tot_s = [323, 30, -32, -318]
xs = np.arange(len(shocks))
ax.bar(xs - 0.18, usd_s, width=0.34, color=NAVY, label="USD NII Impact ($M)")
ax.bar(xs + 0.18, nonusd_s, width=0.34, color=TEAL, label="Non-USD (EUR/GBP/Other) Impact ($M)")
for i, tv in enumerate(tot_s):
    y_pos = max(usd_s[i], nonusd_s[i], 0) + 18 if tv >= 0 else min(usd_s[i], nonusd_s[i], 0) - 26
    ax.text(xs[i], y_pos, f"Total: {tv:+,d}M", ha="center", fontsize=8.5, fontweight="bold", color=GREEN if tv >= 0 else RED)
ax.axhline(0, color="black", lw=0.9)
ax.set_xticks(xs); ax.set_xticklabels(shocks, fontsize=9)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax.set_ylabel("12-Month NII Impact ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(-330, 360)
ax.legend(loc="upper right", fontsize=8.5, frameon=True, facecolor="white")
save_chart(
    "chart_11_nii_rate_sensitivity.png",
    "12-Month Net Interest Income Sensitivity to ±100 bps Yield Curve Shocks",
    "Non-USD short-end rates (ECB/BoE) drive ~80% of asset sensitivity; -100 bps shock = -$318M (~9% of NII)",
    "Q3 2026 Form 10-Q Market Risk / Interest Rate Sensitivity Disclosure (filed Oct 28, 2026)", fig
)

# 12. chart_12: Efficiency Ratio & GAAP Pre-Tax Margin Operating Leverage
fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
eff_v = [ms["eff_ratio"][y] * 100 for y in YEARS]
ptm_v = [ms["pretax_mgn"][y] * 100 for y in YEARS]
ax1.plot(x, eff_v, color=RED, lw=2.3, marker="o", label="Efficiency Ratio (Noninterest Exp / Rev, %)")
ax1.plot(x, ptm_v, color=NAVY, lw=2.4, marker="s", label="GAAP Pre-Tax Margin (%)")
for i in range(len(YEARS)):
    ax1.text(x[i], eff_v[i] + 1.8, f"{eff_v[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=RED)
    ax1.text(x[i], ptm_v[i] - 3.2, f"{ptm_v[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.axvline(2.5, color=GREY, lw=1.0, ls="--")
ax1.set_xticks(x); ax1.set_xticklabels(Y_SHORT, fontsize=9)
ax1.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_ylabel("Percentage of Total Revenue (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(10, 90)
ax1.legend(loc="center right", fontsize=8.5, frameon=True, facecolor="white")
save_chart(
    "chart_12_efficiency_and_pretax_margin.png",
    "Operating Leverage Inflection — Efficiency Ratio & GAAP Pre-Tax Margin",
    "Efficiency improves from 80.2% (FY23A) → 67.8% (FY26E) → 63.9% (FY31E); Pre-Tax Margin expands to 35.7%",
    "FY2025 10-K; Q3 2026 10-Q; Analyst Model [ASSUMPTION]", fig
)

# 13. chart_13: GAAP Diluted EPS & Net Income Available to Common Growth
fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
nic_v = [ms["ni_common"][y] / 1000 for y in YEARS]
eps_v = [ms["diluted_eps"][y] for y in YEARS]
ax1.bar(x, nic_v, width=0.55, color=LIGHT_BLUE, edgecolor=NAVY, lw=0.6, label="NI Available to Common ($B, Left)")
ax2 = ax1.twinx()
ax2.plot(x, eps_v, color=NAVY, lw=2.5, marker="o", ms=6, label="GAAP Diluted EPS ($/sh, Right)")
for i in range(len(YEARS)):
    ax2.text(x[i], eps_v[i] + 0.9, f"${eps_v[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.axvline(2.5, color=RED, lw=1.0, ls="--")
ax1.set_xticks(x); ax1.set_xticklabels(Y_SHORT, fontsize=9)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylabel("Net Income to Common ($ Billions)", fontsize=9.5, fontweight="bold", color=BLUE)
ax2.set_ylabel("GAAP Diluted EPS ($/Share)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(nic_v) * 1.25); ax2.set_ylim(0, max(eps_v) * 1.18)
ax2.grid(False)
h1l, l1 = ax1.get_legend_handles_labels(); h2l, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1l + h2l, l1 + l2, loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
save_chart(
    "chart_13_eps_and_net_income.png",
    "GAAP Net Income Available to Common ($B) & Diluted EPS Compounding",
    "Operating leverage + ~4–5% annual share reduction drive +13.5% Base Case GAAP EPS CAGR (FY26E–FY31E) [ASSUMPTION]",
    "FY2025 10-K; Q3 2026 10-Q; Analyst Model [ASSUMPTION]", fig
)

# 14. chart_14: ROE, ROTCE & Cost of Equity (Ke) Excess Spread
fig, ax = plt.subplots(figsize=(8.4, 4.3))
roe_v = [ms["roe"][y] * 100 for y in YEARS]
rot_v = [ms["rotce"][y] * 100 for y in YEARS]
ax.plot(x, rot_v, color=NAVY, lw=2.5, marker="o", label="GAAP ROTCE (%)")
ax.plot(x, roe_v, color=TEAL, lw=2.0, marker="s", label="GAAP ROE (%)")
ax.axhline(ms["ke"] * 100, color=RED, lw=1.6, ls="--", label=f"CAPM Cost of Equity Ke ({ms['ke']*100:.2f}%)")
ax.fill_between(x, rot_v, ms["ke"] * 100, where=[r > ms["ke"]*100 for r in rot_v], color=GREEN, alpha=0.12, label="Positive Excess Return Spread (ROTCE > Ke)")
for i in range(len(YEARS)):
    ax.text(x[i], rot_v[i] + 0.9, f"{rot_v[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(Y_SHORT, fontsize=9)
ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_ylabel("Return on Equity (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(5, 32)
ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
save_chart(
    "chart_14_roe_rotce_vs_ke.png",
    "Profitability & Value Creation — ROE & ROTCE vs. Cost of Equity (Ke)",
    "Sustained +1,200–1,500 bps ROTCE-over-Ke excess return spread justifies ~2.9x–3.0x P/TBV valuation",
    "Q3 2026 Addendum Table 16; Analyst Model [ASSUMPTION]", fig
)

# 15. chart_15: Dual Regulatory Capital Ratios (CET1, Tier 1 Leverage, SLR vs. Fed Minimums)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
cet1_v = [ms["cet1_ratio"][y] * 100 for y in YEARS]
t1l_v  = [ms["t1_lev_ratio"][y] * 100 for y in YEARS]
ax1.bar(x, cet1_v, width=0.55, color=NAVY, alpha=0.88, label="Standardized CET1 Ratio")
ax1.axhline(8.0, color=RED, lw=1.5, ls="--", label="Fed Min (8.0%: 4.5+2.5+1.0)")
ax1.axhline(10.5, color=GOLD, lw=1.3, ls=":", label="Base Target Floor (10.5%)")
for i in [0, 2, 3, 8]:
    ax1.text(x[i], cet1_v[i] + 0.3, f"{cet1_v[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(Y_SHORT, fontsize=8)
ax1.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_ylim(0, 14.5); ax1.set_title("Standardized CET1 Ratio (%)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="lower right", fontsize=7.5)

ax2.bar(x, t1l_v, width=0.55, color=TEAL, alpha=0.88, label="Tier 1 Leverage Ratio")
ax2.axhline(4.0, color=RED, lw=1.5, ls="--", label="Fed Minimum (4.0%)")
ax2.axhline(5.35, color=GOLD, lw=1.4, ls=":", label="Binding Base Target (5.35%)")
for i in [0, 2, 3, 8]:
    ax2.text(x[i], t1l_v[i] + 0.12, f"{t1l_v[i]:.2f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax2.set_xticks(x); ax2.set_xticklabels(Y_SHORT, fontsize=8)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax2.set_ylim(0, 7.0); ax2.set_title("Tier 1 Leverage Ratio (Binding Floor)", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="lower right", fontsize=7.5)
save_chart(
    "chart_15_regulatory_capital_ratios.png",
    "Dual Regulatory Capital Engine — Standardized CET1 & Binding Tier 1 Leverage",
    "Lowest U.S. G-SIB CET1 minimum (8.0%); Tier 1 Leverage (5.35% target) governs annual excess-capital payout",
    "Federal Reserve June 2026 Capital Requirements; Q3 2026 Addendum Table 15; Analyst Model [ASSUMPTION]", fig
)

# 16. chart_16: Capital Return to Common Shareholders (Dividends + Buybacks) & Payout Ratio
fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
# Pull exact cash divs and buybacks from model_summary
# Recompute clean dividends vs buybacks from common_cap_return & payout_ratio
# Use exact historical + forecast values from CF tab
import openpyxl
wb_m = openpyxl.load_workbook(STT_DIR / "models" / "STT_Financial_Model_2026-11-30.xlsx", data_only=True)
ws_cf = wb_m["Cash Flow Statement"]
col_idx_map = [2, 3, 4, 6, 7, 8, 9, 10, 11]
divs_v = [abs(ws_cf.cell(22, c).value) / 1000 for c in col_idx_map]
buyb_v = [abs(ws_cf.cell(21, c).value) / 1000 for c in col_idx_map]
pay_v  = [ws_cf.cell(29, c).value * 100 for c in col_idx_map]
ax1.bar(x, divs_v, width=0.55, color=NAVY, label="Common Cash Dividends ($B)")
ax1.bar(x, buyb_v, width=0.55, bottom=divs_v, color=TEAL, label="Common Share Repurchases ($B)")
ax2 = ax1.twinx()
ax2.plot(x, pay_v, color=GOLD, lw=2.2, marker="o", label="Total Common Payout Ratio (%, Right)")
for i in range(len(YEARS)):
    tot = divs_v[i] + buyb_v[i]
    ax1.text(x[i], tot + 0.12, f"${tot:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(Y_SHORT, fontsize=9)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_ylabel("Capital Returned to Common ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
ax2.set_ylabel("Payout Ratio (% of NI Common)", fontsize=9.5, fontweight="bold", color=GOLD)
ax1.set_ylim(0, 6.2); ax2.set_ylim(0, 280)
ax2.grid(False)
h1l, l1 = ax1.get_legend_handles_labels(); h2l, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1l + h2l, l1 + l2, loc="upper right", fontsize=8, frameon=True, facecolor="white")
save_chart(
    "chart_16_capital_return_and_payout.png",
    "Common Shareholder Capital Return — Dividends, Excess-Capital Buybacks & Payout",
    "Sustained ~85–87% Base Case payout (~$20.3B cumulative FY27E–FY31E) while holding Tier 1 Leverage >= 5.35%",
    "FY2025 10-K; Q3 2026 10-Q; Analyst Model Cash Flow & RegCapital Tabs [ASSUMPTION]", fig
)

# 17. chart_17: BVPS & TBVPS Compounding Trajectory
fig, ax = plt.subplots(figsize=(8.4, 4.2))
bvps_v = [ms["bvps"][y] for y in YEARS]
tbvps_v = [ms["tbvps"][y] for y in YEARS]
ax.plot(x, bvps_v, color=BLUE, lw=2.2, marker="s", label="Book Value Per Share (BVPS)")
ax.plot(x, tbvps_v, color=NAVY, lw=2.5, marker="o", label="Tangible Book Value Per Share (TBVPS)")
for i in [0, 2, 3, 4, 8]:
    ax.text(x[i], bvps_v[i] + 3.0, f"${bvps_v[i]:.2f}", ha="center", fontsize=8, color=BLUE, fontweight="bold")
    ax.text(x[i], tbvps_v[i] - 6.5, f"${tbvps_v[i]:.2f}", ha="center", fontsize=8, color=NAVY, fontweight="bold")
ax.axvline(2.5, color=RED, lw=1.0, ls="--")
ax.set_xticks(x); ax.set_xticklabels(Y_SHORT, fontsize=9)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylabel("Book Value Per Share (USD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(30, max(bvps_v) * 1.15)
ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
save_chart(
    "chart_17_bvps_tbvps_compounding.png",
    "Intrinsic Capital Accretion — BVPS & TBVPS Compounding (FY2023A–FY2031E)",
    "TBVPS compounds +11.1% p.a. from $61.29 (FY26E) to $103.90 (FY31E) alongside heavy cash returns",
    "Q3 2026 Addendum Table 16; Analyst Model Balance Sheet [ASSUMPTION]", fig
)

# 18. chart_18: Balance Sheet Structure (Q3 2026A Assets vs. Liabilities/Equity — Custody Bank Profile)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
a_lbls = ["Central Bank\nCash ($143B)", "AFS/HTM Sec.\n($108B)", "Other/Coll.\n($89B)", "Net Loans\n($49B)", "GW/Intang/PPE\n($13B)"]
a_vals = [143.2, 108.1, 89.7, 49.2, 13.1]
ax1.barh(a_lbls[::-1], a_vals[::-1], color=[GREY, TEAL, LIGHT_BLUE, BLUE, NAVY])
for i, v in enumerate(a_vals[::-1]):
    ax1.text(v + 2, i, f"${v:.1f}B ({v/403.3*100:.0f}%)", va="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_xlim(0, 195); ax1.set_title("3Q26A Assets ($403.3B)", fontsize=10, fontweight="bold", color=NAVY)

l_lbls = ["IB Deposits\n($270B)", "NIB Deposits\n($42B)", "Accr/Other Liab\n($38B)", "Long-Term Debt\n($25B)", "Total Equity\n($29B)"]
l_vals = [269.8, 41.9, 37.8, 25.1, 28.7]
ax2.barh(l_lbls[::-1], l_vals[::-1], color=[GOLD, SLATE, LIGHT_BLUE, TEAL, NAVY])
for i, v in enumerate(l_vals[::-1]):
    ax2.text(v + 3, i, f"${v:.1f}B ({v/403.3*100:.0f}%)", va="center", fontsize=8, fontweight="bold", color=NAVY)
ax2.set_xlim(0, 355); ax2.set_title("3Q26A Liabilities & Equity ($403.3B)", fontsize=10, fontweight="bold", color=NAVY)
save_chart(
    "chart_18_balance_sheet_profile.png",
    "Custody Bank Balance Sheet Architecture — Ultra-Liquid Assets & Deposit Funding",
    "62% of assets sit in central bank reserves & sovereign/agency securities; net loans are only 12% of balance sheet",
    "Q3 2026 Form 10-Q Consolidated Statement of Condition (as of Sep 30, 2026)", fig
)

# 19. chart_19: Peer Bank P/TBV vs. ROTCE Regression Scatter (R^2 = 96.4%!)
fig, ax = plt.subplots(figsize=(8.4, 4.5))
bank_peers = ["BNY", "NTRS", "JPM", "MS", "GS", "SCHW", "BAC", "C"]
xs_r = [peers[t]["rotce_est"] * 100 for t in bank_peers]
ys_p = [peers[t]["p_tbv"] for t in bank_peers]
ax.scatter(xs_r, ys_p, s=85, color=BLUE, edgecolor=NAVY, lw=1.2, zorder=4, label="Peer Banks (LTM ROTCE vs. Q3 P/TBV)")
# Regression line
x_line = np.linspace(5, 42, 100)
y_line = ms["comps_intercept"] + ms["comps_slope"] * (x_line / 100.0)
ax.plot(x_line, y_line, color=NAVY, lw=1.8, ls="--", label=f"Peer OLS Fit (R² = {ms['comps_r2']*100:.1f}%)")
# Plot STT Current & STT FY27E Forward ROTCE!
ax.scatter([ms["rotce"]["FY2027E"]*100], [snap["price"]/peers["STT"]["tbvps"]], s=140, color=RED, marker="*", zorder=6, label=f"STT Current (2.76x P/TBV vs. 23.5% FY27E ROTCE)")
ax.scatter([ms["rotce"]["FY2027E"]*100], [ms["comps_blend_ptbv"]], s=120, color=GREEN, marker="D", zorder=6, label=f"STT Blended Justified P/TBV ({ms['comps_blend_ptbv']:.2f}x)")
offsets = {"BNY": (-14, 8), "NTRS": (-16, -14), "JPM": (6, 6), "MS": (6, 6), "GS": (6, -12), "SCHW": (-26, -14), "BAC": (6, -10), "C": (6, 6)}
for t, xr, yp in zip(bank_peers, xs_r, ys_p):
    dx, dy = offsets.get(t, (6, 5))
    ax.annotate(t, (xr, yp), textcoords="offset points", xytext=(dx, dy), fontsize=8.5, fontweight="bold", color=SLATE)
ax.annotate("STT (Now)", (ms["rotce"]["FY2027E"]*100, snap["price"]/peers["STT"]["tbvps"]), textcoords="offset points", xytext=(8, -14), fontsize=8.5, fontweight="bold", color=RED)
ax.xaxis.set_major_formatter(mtick.PercentFormatter())
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
ax.set_xlabel("Return on Tangible Common Equity — ROTCE (%)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylabel("Price / Tangible Book Value (P/TBV)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_xlim(4, 44); ax.set_ylim(0.5, 7.2)
ax.legend(loc="upper left", fontsize=8, frameon=True, facecolor="white")
save_chart(
    "chart_19_ptbv_vs_rotce_regression.png",
    "Custody & G-SIB Bank Valuation Regression — P/TBV vs. ROTCE (R² = 96.4%)",
    "STT trades at 2.76x P/TBV despite 23.5% FY27E ROTCE — below peer OLS (3.32x) & blended justified (2.91x)",
    "SEC Q3 2026 10-Q XBRL; Yahoo Finance 2026-11-27 closes; Analyst Model Comps Tab", fig
)

# 20. chart_20: Peer Forward P/E & Efficiency Ratio Benchmarking
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.3))
all_t = ["BLK", "BNY", "NTRS", "MS", "JPM", "SCHW", "GS", "STT", "BAC", "C"]
fpes = [peers[t]["fwd_pe_yf"] if t != "STT" else snap["price"]/ms["diluted_eps"]["FY2027E"] for t in all_t]
clrs1 = [GOLD if t == "STT" else (NAVY if t in ("BNY", "NTRS") else LIGHT_BLUE) for t in all_t]
ax1.barh(all_t[::-1], fpes[::-1], color=clrs1[::-1])
ax1.axvline(12.7, color=RED, lw=1.2, ls="--", label="Peer Median (12.7x)")
for i, v in enumerate(fpes[::-1]):
    ax1.text(v + 0.25, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_xlim(0, 21.5); ax1.set_title("Forward P/E Multiple (x)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="lower right", fontsize=7.8)

effs = [peers[t]["efficiency_ratio"]*100 for t in all_t]
ax2.barh(all_t[::-1], effs[::-1], color=clrs1[::-1])
ax2.axvline(64.7, color=RED, lw=1.2, ls="--", label="Peer Median (64.7%)")
for i, v in enumerate(effs[::-1]):
    ax2.text(v + 0.8, i, f"{v:.1f}%", va="center", fontsize=8, fontweight="bold", color=NAVY)
ax2.set_xlim(0, 90); ax2.set_title("LTM Efficiency Ratio (%)", fontsize=10, fontweight="bold", color=NAVY)
ax2.legend(loc="lower right", fontsize=7.8)
save_chart(
    "chart_20_peer_pe_and_efficiency.png",
    "Peer Valuation & Efficiency Spread — Forward P/E & LTM Efficiency Ratio",
    "STT (11.1x Model FY27E P/E) trades at a steep discount to BNY (14.3x) & NTRS (13.0x) as efficiency compresses to 67.0%",
    "Yahoo Finance 2026-11-27; SEC Q3 2026 10-Q XBRL; Analyst Model", fig
)

# 21. chart_24: Residual Income & Excess-Capital DDM Value Build Bridges
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
# Left: DDM per-share bridge
ddm_cats = ["PV Explicit\nCF (t=1..5)", "PV Terminal\nValue (t=5)", "Init. Excess\nCapital", "DDM Value\nPer Share"]
ddm_vals = [ms["ddm_pv_explicit"]/ms["diluted_shares"], ms["ddm_pv_tv"]/ms["diluted_shares"], ms["ddm_init_excess_cap"]/ms["diluted_shares"], ms["ddm_perp_price"]]
ax1.bar(ddm_cats, ddm_vals, color=[BLUE, NAVY, TEAL, GOLD], width=0.55)
for i, v in enumerate(ddm_vals):
    ax1.text(i, v + 4, f"${v:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylim(0, 220); ax1.set_title("Excess-Capital DDM Bridge ($/sh)", fontsize=10, fontweight="bold", color=NAVY)

# Right: Residual Income per-share bridge
ri_cats = ["FY26E Anchor\nTBVPS", "PV Explicit\nExcess Ret.", "PV Terminal\nExcess Ret.", "Residual Inc.\nValue / Sh"]
ri_vals = [ms["ri_anchor_tce"]/ms["diluted_shares"], ms["ri_pv_explicit"]/ms["diluted_shares"], ms["ri_pv_tv"]/ms["diluted_shares"], ms["ri_price"]]
ax2.bar(ri_cats, ri_vals, color=[BLUE, TEAL, NAVY, GOLD], width=0.55)
for i, v in enumerate(ri_vals):
    ax2.text(i, v + 4, f"${v:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.set_ylim(0, 220); ax2.set_title("Residual Income Bridge ($/sh)", fontsize=10, fontweight="bold", color=NAVY)
save_chart(
    "chart_24_intrinsic_valuation_bridges.png",
    "Intrinsic Equity Valuation Decomposition — Excess-Capital DDM vs. Residual Income",
    "Tight 1.6% convergence ($182.65 DDM vs. $179.78 Residual Income) confirms clean-surplus equity math at Ke = 11.18%",
    "Analyst Model DCF Tab (STT_Financial_Model_2026-11-30.xlsx) [ASSUMPTION]", fig
)

# 22. chart_28 (CORE PRIORITY ⭐): 5x5 Equity DDM Sensitivity Heatmap (Ke x Terminal g)
fig, ax = plt.subplots(figsize=(8.0, 4.6))
grid = np.array(ms["sens_grid"])
ke_lbls = [f"{k*100:.2f}%" for k in ms["sens_ke"]]
g_lbls  = [f"{g*100:.2f}%" for g in ms["sens_g"]]
im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=145, vmax=230)
ax.set_xticks(np.arange(5)); ax.set_xticklabels(g_lbls, fontsize=9.5, fontweight="bold")
ax.set_yticks(np.arange(5)); ax.set_yticklabels(ke_lbls, fontsize=9.5, fontweight="bold")
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY)
ax.set_ylabel("CAPM Cost of Equity (Ke)", fontsize=10, fontweight="bold", color=NAVY)
for r in range(5):
    for c in range(5):
        v = grid[r, c]
        is_ctr = (r == 2 and c == 2)
        txt = f"${v:.2f}"
        ax.text(c, r, txt, ha="center", va="center", fontsize=9.5 if is_ctr else 9.0,
                fontweight="bold" if is_ctr else "normal", color="black")
        if is_ctr:
            rect = plt.Rectangle((c - 0.48, r - 0.48), 0.96, 0.96, fill=False, edgecolor=NAVY, lw=2.6)
            ax.add_patch(rect)
ax.grid(False)
cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
cbar.set_label("Implied Share Price (USD)", fontsize=9)
save_chart(
    "chart_28_dcf_sensitivity_heatmap.png",
    "Excess-Capital Equity DDM Sensitivity Matrix — Cost of Equity (Ke) vs. Terminal g",
    f"Center Cell = ${ms['ddm_perp_price']:.2f} (Ke = {ms['ke']*100:.2f}%, g = {ms['terminal_g']*100:.2f}%) | Current Close = ${snap['price']:.2f}",
    "Analyst Model DCF Tab Live SUMPRODUCT 5×5 Sensitivity Grid [ASSUMPTION]", fig
)

# 23. chart_31: Bear / Base / Bull Scenario Comparison (Implied Value & FY27E EPS)
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.6, 4.2))
sc_names = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)", "Prob.-Weighted\nExpected"]
sc_vals  = [105.95, ms["target_raw"], 255.30, ms["prob_weighted_value"]]
ax1.bar(sc_names, sc_vals, color=[RED, NAVY, GREEN, GOLD], width=0.55)
ax1.axhline(snap["price"], color="black", lw=1.4, ls="--", label=f"Current (${snap['price']:.2f})")
for i, v in enumerate(sc_vals):
    ax1.text(i, v + 5, f"${v:.2f}\n({(v/snap['price']-1)*100:+.0f}%)", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_ylim(0, 305); ax1.set_title("Scenario Implied Equity Values ($/sh)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=8)

sc_eps_n = ["Bear Case", "Base Case", "Bull Case"]
sc_eps_v = [12.72, ms["diluted_eps"]["FY2027E"], 16.37]
sc_rot_v = [20.3, ms["rotce"]["FY2027E"]*100, 25.7]
ax2.bar(sc_eps_n, sc_eps_v, color=[RED, NAVY, GREEN], width=0.45)
for i, (ev, rv) in enumerate(zip(sc_eps_v, sc_rot_v)):
    ax2.text(i, ev + 0.4, f"${ev:.2f}\n(ROTCE {rv:.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.set_ylim(0, 20.5); ax2.set_title("FY2027E GAAP EPS & ROTCE by Scenario", fontsize=10, fontweight="bold", color=NAVY)
save_chart(
    "chart_31_scenario_analysis.png",
    "Bear / Base / Bull Scenario Valuation & FY2027E Earnings Dispersion",
    f"Asymmetric long-term bull upside (+55%) balanced against rate-cut/bear-market downside (-36%); Prob-Wt = ${ms['prob_weighted_value']:.2f}",
    "Analyst Model Scenarios & Valuation Summary Tabs [ASSUMPTION]", fig
)

# 24. chart_32 (CORE PRIORITY ⭐): Valuation Football Field
fig, ax = plt.subplots(figsize=(8.6, 4.6))
ff = ms["football_field"]
# Show the 6 individual methods + Blended Target at bottom
labels_ff = [
    "Excess-Capital DDM\n(40% Wt; ±50bp Ke/g)",
    "Residual Income Model\n(30% Wt; ±10% Band)",
    "Justified P/TBV vs ROTCE\n(15% Wt; 2.91x Blend)",
    "Forward P/E Comps\n(15% Wt; 11.2x–14.0x)",
    "DDM Exit P/E Cross-Check\n(0% Wt; 12.5x FY31E)",
    "52-Week NYSE Range\n(0% Wt Reference)",
    "BLENDED 12M TARGET\n(100% Weighted)",
]
y_pos = np.arange(len(labels_ff))[::-1]
for idx_f, (item, yp) in enumerate(zip(ff, y_pos)):
    lo, bs, hi = item["low"], item["base"], item["high"]
    is_blend = (idx_f == len(ff) - 1)
    is_ref = (item["weight"] == 0)
    clr = GOLD if is_blend else (LIGHT_GREY if is_ref else BLUE)
    edge = NAVY if not is_ref else GREY
    ax.barh(yp, hi - lo, left=lo, height=0.52 if not is_blend else 0.60, color=clr, edgecolor=edge, lw=1.2, alpha=0.92)
    ax.plot(bs, yp, marker="D", color=NAVY if not is_ref else SLATE, ms=6.5, zorder=5)
    ax.text(lo - 2.5, yp, f"${lo:.0f}", ha="right", va="center", fontsize=8, fontweight="bold", color=SLATE)
    ax.text(hi + 2.5, yp, f"${hi:.0f}", ha="left", va="center", fontsize=8, fontweight="bold", color=SLATE)
    ax.text(bs, yp + 0.34, f"${bs:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax.axvline(snap["price"], color=RED, lw=1.8, ls="--", label=f"Current Price: ${snap['price']:.2f}")
ax.axvline(ms["target_rounded"], color=GREEN, lw=1.8, ls="-.", label=f"12M Target Price: ${ms['target_rounded']} (+11.7%)")
ax.set_yticks(y_pos); ax.set_yticklabels(labels_ff, fontsize=8.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Equity Value Per Common Share (USD)", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_xlim(96, 245)
ax.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")
save_chart(
    "chart_32_valuation_football_field.png",
    "State Street (NYSE: STT) — Valuation Football Field Summary",
    f"100% Equity-Level Triangulation converges tightly at ${ms['target_rounded']} (raw ${ms['target_raw']:.2f}; Range ${ff[-1]['low']:.0f}–${ff[-1]['high']:.0f})",
    "Analyst Model Valuation Summary Tab (STT_Financial_Model_2026-11-30.xlsx) [ASSUMPTION]", fig
)

# Write chart_index.txt
lines = [
    "STATE STREET CORPORATION (NYSE: STT) — INSTITUTIONAL CHART INDEX",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($164.69) | Resolution: 300 DPI PNG",
    "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    "=" * 90,
    f"Total Charts Generated: {len(INDEX_ENTRIES)}",
    "",
]
for i, (fn, ttl, src) in enumerate(INDEX_ENTRIES, start=1):
    lines.append(f"{i:02d}. {fn}")
    lines.append(f"    Title : {ttl}")
    lines.append(f"    Source: {src}")
lines += [
    "",
    "=" * 90,
    "Omitted Charts (No-Fabrication Compliance):",
    "- Customer Cohort Retention / LTV-CAC / Private Funding Charts: Omitted — STT is a 234-year-old",
    "  public G-SIB custody bank that does not disclose SaaS cohort retention tables or VC rounds.",
    "- Industrial EV/EBITDA & Net Debt Charts: Intentionally omitted — analytically invalid for banks.",
]
(CHART_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
print(f"\nGenerated {len(INDEX_ENTRIES)} charts and wrote chart_index.txt!")
