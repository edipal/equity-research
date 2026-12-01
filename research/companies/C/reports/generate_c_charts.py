#!/usr/bin/env python3
"""Generate 22 institutional-grade 300 DPI PNG charts for Citigroup Inc. (NYSE: C) Initiating Coverage."""

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

DATA = Path("research/companies/C/data")
CHARTS = Path("research/companies/C/reports/charts")
CHARTS.mkdir(parents=True, exist_ok=True)

# Institutional Citigroup Navy / Steel / Teal / Gold / Crimson Palette
NAVY = "#1F4E79"
DARK_NAVY = "#102A43"
STEEL = "#4A7FB5"
LIGHT_BLUE = "#8EB4D9"
TEAL = "#1B7A78"
GOLD = "#C8963E"
SLATE = "#6C7A89"
CRIMSON = "#B03A2E"
GREEN = "#2E7D32"
BG_LIGHT = "#F8FAFC"

plt.rcParams.update({
    "text.parse_math": False,
    "font.family": "DejaVu Sans",
    "font.size": 9.5,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#E2E8F0",
    "legend.fontsize": 8.5,
})

s = json.loads((DATA / "model_summary.json").read_text())
peers = json.loads((DATA / "peer_comps_verified.json").read_text())

YEARS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
KEYS  = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

def vals(key, div=1.0):
    return [s[key][k] / div for k in KEYS]

def save_fig(fig, fname, src):
    fig.text(0.01, 0.008, f"Source: {src}", fontsize=7.5, color="#555555", style="italic")
    fig.tight_layout(rect=[0, 0.03, 1, 0.97])
    out = CHARTS / fname
    fig.savefig(out, dpi=300, facecolor="white")
    plt.close(fig)
    return out.name

index_entries = []

def log_chart(fname, title, desc):
    index_entries.append(f"{fname} | {title} | {desc}")

# Load price histories
def load_px(fname):
    df = pd.read_csv(DATA / fname, index_col=0)
    df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    return df

c_px = load_px("c_price_history.csv")
sp_px = load_px("gspc_price_history.csv")
xlf_px = load_px("xlf_price_history.csv")
kbe_px = load_px("kbe_price_history.csv")

# -------------------------------------------------------------------------
# CHART 01: 5-Year Relative Indexed Stock Performance (C vs S&P 500, XLF, KBE)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 4.8))
df_rel = pd.concat([
    c_px["Adj Close"].rename("Citigroup (C)"),
    sp_px["Adj Close"].rename("S&P 500"),
    xlf_px["Adj Close"].rename("Financials (XLF)"),
    kbe_px["Adj Close"].rename("U.S. Banks (KBE)"),
], axis=1).dropna()
df_idx = df_rel / df_rel.iloc[0] * 100.0
colors_01 = [NAVY, SLATE, TEAL, GOLD]
lws_01 = [2.4, 1.5, 1.6, 1.5]
for col, clr, lw in zip(df_idx.columns, colors_01, lws_01):
    ax.plot(df_idx.index, df_idx[col], label=f"{col} ({df_idx[col].iloc[-1]:.0f})", color=clr, linewidth=lw)
ax.axhline(100, color="#94A3B8", linestyle=":", linewidth=0.9)
ax.set_title("Citigroup Inc. (NYSE: C) — 5-Year Indexed Total Return vs. Benchmarks (Base = 100)", color=DARK_NAVY, pad=10)
ax.set_ylabel("Indexed Total Return (Nov 2021 = 100)")
ax.grid(True, axis="y", alpha=0.7)
ax.legend(loc="upper left", ncol=2)
save_fig(fig, "chart_01_stock_performance_indexed.png", "Yahoo Finance Adjusted Daily Closes (Nov 2021 – Nov 30, 2026).")
log_chart("chart_01_stock_performance_indexed.png", "5-Year Relative Indexed Total Return", "C vs. S&P 500, XLF, and KBE indexed to 100.")

# -------------------------------------------------------------------------
# CHART 02: 1-Year Daily Share Price, 50/200 DMA & $143 Target
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.5, 5.2), gridspec_kw={"height_ratios": [3.3, 1]}, sharex=True)
c_1y = c_px.tail(252).copy()
c_1y["MA50"] = c_px["Close"].rolling(50).mean().reindex(c_1y.index)
c_1y["MA200"] = c_px["Close"].rolling(200).mean().reindex(c_1y.index)
ax1.plot(c_1y.index, c_1y["Close"], color=NAVY, lw=2.0, label=f"C Spot Close ($117.12)")
ax1.plot(c_1y.index, c_1y["MA50"], color=TEAL, lw=1.3, linestyle="--", label=f"50-Day MA (${c_1y['MA50'].iloc[-1]:.2f})")
ax1.plot(c_1y.index, c_1y["MA200"], color=GOLD, lw=1.3, linestyle="-.", label=f"200-Day MA (${c_1y['MA200'].iloc[-1]:.2f})")
ax1.axhline(143.00, color=GREEN, lw=1.6, linestyle=":", label="12M Target Price ($143.00, +22.1%)")
ax1.axhline(101.59, color=CRIMSON, lw=1.2, linestyle="--", alpha=0.8, label="3Q26 TBVPS ($101.59)")
ax1.set_title("Citigroup (NYSE: C) — Trailing 12-Month Price Action, Technicals & 12M Target", color=DARK_NAVY, pad=10)
ax1.set_ylabel("Share Price (USD)")
ax1.grid(True, alpha=0.6)
ax1.legend(loc="upper left", ncol=2, fontsize=8)
ax2.bar(c_1y.index, c_1y["Volume"] / 1e6, color=LIGHT_BLUE, alpha=0.85, width=1.2)
ax2.set_ylabel("Vol (M)")
ax2.grid(True, axis="y", alpha=0.5)
save_fig(fig, "chart_02_price_52w_and_volume.png", "Yahoo Finance Daily Trading Data through November 30, 2026; Q3 2026 Form 10-Q TBVPS.")
log_chart("chart_02_price_52w_and_volume.png", "1-Year Share Price, Technicals & Target", "Daily price vs. 50/200 DMA, $101.59 TBVPS, and $143 Target.")

# -------------------------------------------------------------------------
# CHART 03: Revenue by 5 Reportable Segments + All Other (Mandatory Core Chart)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.8, 5.0))
seg_keys = [
    ("Services", "seg_services", NAVY),
    ("Markets", "seg_markets", STEEL),
    ("USCC (Cards)", "seg_uscc", TEAL),
    ("Wealth (incl. Retail)", "seg_wealth", GOLD),
    ("Banking (IB & Corp)", "seg_banking", LIGHT_BLUE),
    ("All Other", "seg_allother", SLATE),
]
x = np.arange(len(YEARS))
bottom = np.zeros(len(YEARS))
for lbl, k, clr in seg_keys:
    v = np.array(vals(k, 1000.0))
    ax.bar(x, v, bottom=bottom, label=lbl, color=clr, width=0.62, edgecolor="white", linewidth=0.5)
    bottom += v
tot_rev = vals("revenue", 1000.0)
for i, tv in enumerate(tot_rev):
    ax.text(i, tv + 1.6, f"${tv:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
ax.axvline(2.5, color="#64748B", linestyle="--", lw=1.0)
ax.text(2.55, max(tot_rev) * 1.07, "Forecast ->", fontsize=8, color="#475569", fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(YEARS)
ax.set_ylabel("Net Revenues ($ Billions)")
ax.set_ylim(0, max(tot_rev) * 1.15)
ax.set_title("Citigroup — Consolidated Revenue by 5 Reportable Segments + All Other (FY2023A–FY2031E)", color=DARK_NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.6)
ax.legend(loc="upper left", ncol=3)
save_fig(fig, "chart_03_revenue_by_segment.png", "Citigroup April 3, 2026 Recast 5-Yr Supplement, Q3 2026 10-Q, and Analyst Base Case Model.")
log_chart("chart_03_revenue_by_segment.png", "Revenue by 5 Reportable Segments", "Stacked bar showing Services, Markets, USCC, Wealth, Banking, and shrinking All Other.")

# -------------------------------------------------------------------------
# CHART 04: Geographic Revenue Split & International Clusters (Mandatory Core Chart)
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6), gridspec_kw={"width_ratios": [1.15, 1]})
yrs_g = ["FY2023A", "FY2024A", "FY2025A"]
na_v = [36.40, 39.75, 44.01]
intl_v = [39.55, 40.31, 42.30]
xg = np.arange(3)
ax1.bar(xg, na_v, label="North America", color=NAVY, width=0.52)
ax1.bar(xg, intl_v, bottom=na_v, label="International", color=TEAL, width=0.52)
for i in range(3):
    ax1.text(i, na_v[i]/2, f"${na_v[i]:.1f}B\n({na_v[i]/(na_v[i]+intl_v[i])*100:.0f}%)", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax1.text(i, na_v[i]+intl_v[i]/2, f"${intl_v[i]:.1f}B\n({intl_v[i]/(na_v[i]+intl_v[i])*100:.0f}%)", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
ax1.set_xticks(xg)
ax1.set_xticklabels(yrs_g)
ax1.set_ylabel("Segment Geographic Revenue ($B, ex-Corp)")
ax1.set_ylim(0, 102)
ax1.set_title("North America vs. International Revenue", color=DARK_NAVY, fontsize=11)
ax1.legend(loc="upper left")
ax1.grid(True, axis="y", alpha=0.6)

clusters = ["Europe", "LATAM\n(incl. Mex.)", "United\nKingdom", "JANA\n(Asia N.)", "Asia South", "MEA"]
cl_pcts = [16.0, 7.0, 6.0, 6.0, 4.0, 3.0]
y_cl = np.arange(len(clusters))[::-1]
bars = ax2.barh(y_cl, cl_pcts, color=[NAVY, STEEL, TEAL, GOLD, LIGHT_BLUE, SLATE], height=0.6)
for b, pct in zip(bars, cl_pcts):
    ax2.text(pct + 0.4, b.get_y() + b.get_height()/2, f"{pct:.0f}%", va="center", fontsize=9, fontweight="bold", color=DARK_NAVY)
ax2.set_yticks(y_cl)
ax2.set_yticklabels(clusters)
ax2.set_xlabel("% of Total Citigroup Consolidated Revenue (FY2025)")
ax2.set_xlim(0, 20)
ax2.set_title("International Cluster Mix (42% Total Citi)", color=DARK_NAVY, fontsize=11)
ax2.grid(True, axis="x", alpha=0.6)
fig.suptitle("Citigroup — Global Geographic Revenue Diversification (FY2025 Form 10-K)", fontsize=12.5, fontweight="bold", color=DARK_NAVY, y=0.98)
save_fig(fig, "chart_04_geographic_revenue_mix.png", "Citigroup FY2025 Form 10-K Geographic Distribution & Cluster Disclosures (filed 2026-02-20).")
log_chart("chart_04_geographic_revenue_mix.png", "Geographic Revenue Mix & Clusters", "North America vs. International revenues and 6 international cluster shares.")

# -------------------------------------------------------------------------
# CHART 05: NII vs. Non-Interest Revenue & Consolidated NIM
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
x = np.arange(len(YEARS))
nii_v = vals("nii", 1000.0)
nir_v = vals("nir", 1000.0)
ax1.bar(x, nii_v, label="Net Interest Income (NII, $B)", color=NAVY, width=0.58)
ax1.bar(x, nir_v, bottom=nii_v, label="Non-Interest Revenue (NIR, $B)", color=GOLD, width=0.58)
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS)
ax1.set_ylabel("Revenue Components ($ Billions)")
ax1.set_ylim(0, 132)
ax1.grid(True, axis="y", alpha=0.6)

ax2 = ax1.twinx()
# Historical reported NIM + model projected NIM
nim_pct = [2.46, 2.40, 2.47, 2.52, 2.53, 2.54, 2.55, 2.56, 2.57]
ax2.plot(x, nim_pct, color=CRIMSON, marker="o", lw=2.2, label="Net Interest Margin (NIM, %)")
for i, m in enumerate(nim_pct):
    ax2.text(i, m + 0.04, f"{m:.2f}%", ha="center", fontsize=8, color=CRIMSON, fontweight="bold")
ax2.set_ylabel("Net Interest Margin (%)", color=CRIMSON)
ax2.set_ylim(2.0, 3.0)
ax1.set_title("Citigroup — NII vs. Non-Interest Revenue Mix & Net Interest Margin (FY2023A–FY2031E)", color=DARK_NAVY, pad=10)
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", ncol=3)
save_fig(fig, "chart_05_nii_vs_nir_trajectory.png", "Citigroup FY2025 Form 10-K, Q3 2026 Form 10-Q, and Analyst Base Case Model.")
log_chart("chart_05_nii_vs_nir_trajectory.png", "NII vs. NIR Mix & Consolidated NIM", "NII/NIR stacked revenue bars with NIM % trend.")

# -------------------------------------------------------------------------
# CHART 06: Operating Leverage — OpEx, PPNR & Efficiency Ratio Glide
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
x = np.arange(len(YEARS))
opex_v = vals("opex", 1000.0)
ppnr_v = vals("ppnr", 1000.0)
eff_v = [v * 100 for v in vals("efficiency")]
w = 0.36
ax1.bar(x - w/2, opex_v, width=w, label="Operating Expenses ($B)", color=STEEL)
ax1.bar(x + w/2, ppnr_v, width=w, label="Pre-Provision Net Revenue ($B)", color=TEAL)
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS)
ax1.set_ylabel("USD Billions")
ax1.set_ylim(0, 78)
ax1.grid(True, axis="y", alpha=0.6)

ax2 = ax1.twinx()
ax2.plot(x, eff_v, color=CRIMSON, marker="s", lw=2.3, label="Efficiency Ratio (%)")
for i, e in enumerate(eff_v):
    ax2.text(i, e + 1.1, f"{e:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=CRIMSON)
ax2.axhline(60.0, color=GOLD, linestyle="--", lw=1.2, label="FY2026 Mgmt Target (~60%)")
ax2.set_ylabel("Efficiency Ratio (%)", color=CRIMSON)
ax2.set_ylim(45, 78)
ax1.set_title("Citigroup — Structural Cost-Out & Operating Leverage Inflection (71.7% → 55.6% Efficiency)", color=DARK_NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", ncol=2, fontsize=8)
save_fig(fig, "chart_06_efficiency_ratio_and_ppnr.png", "Citigroup SEC Filings, May 2026 Investor Day Guidance, and Analyst Base Case Model.")
log_chart("chart_06_efficiency_ratio_and_ppnr.png", "Operating Expenses, PPNR & Efficiency Ratio", "Structural efficiency compression from 71.7% (FY23) to 55.6% (FY31E).")

# -------------------------------------------------------------------------
# CHART 07: RoTCE & RoCE Inflection vs. Ke (10.64%) & Investor Day Targets
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 4.7))
x = np.arange(len(YEARS))
rotce_v = [v * 100 for v in vals("rotce")]
roce_v = [v * 100 for v in vals("roce")]
ax.axhspan(11.0, 13.0, xmin=0.45, xmax=0.72, color=LIGHT_BLUE, alpha=0.25, label="May 2026 Investor Day FY27–28 Target (11–13%)")
ax.axhspan(14.0, 15.0, xmin=0.68, xmax=1.0, color=GOLD, alpha=0.22, label="May 2026 Investor Day FY29–31 Aspiration (14–15%)")
ax.plot(x, rotce_v, color=NAVY, marker="o", lw=2.6, markersize=6.5, label="GAAP RoTCE (%) — Base Case")
ax.plot(x, roce_v, color=TEAL, marker="^", lw=1.8, linestyle="--", label="GAAP RoCE (%) — Base Case")
ax.axhline(s["ke"] * 100, color=CRIMSON, linestyle=":", lw=1.8, label=f"CAPM Cost of Equity Ke ({s['ke']*100:.2f}%)")
for i, r in enumerate(rotce_v):
    ax.text(i, r + 0.45, f"{r:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
ax.set_xticks(x)
ax.set_xticklabels(YEARS)
ax.set_ylabel("Return on Equity (%)")
ax.set_ylim(2, 16.5)
ax.set_title("Citigroup — RoTCE Inflection Above Cost of Equity (Ke = 10.64%) & Value Creation Crossover", color=DARK_NAVY, pad=10)
ax.grid(True, alpha=0.6)
ax.legend(loc="lower right", fontsize=8)
save_fig(fig, "chart_07_rotce_inflection_path.png", "Citigroup SEC Filings, May 7, 2026 Investor Day, and Analyst Base Case Model.")
log_chart("chart_07_rotce_inflection_path.png", "RoTCE Inflection vs. Cost of Equity (Ke)", "RoTCE crossing above 10.64% Ke in FY26E and compounding to 13.4% by FY31E.")

# -------------------------------------------------------------------------
# CHART 08: Segment Profitability Map — 3Q26 RoTCE vs. Allocated TCE ($B)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.2, 4.7))
segs_m = ["Services", "USCC\n(Cards)", "Banking", "Wealth", "Markets", "All Other\n(Drag)"]
rotces_m = [31.2, 21.8, 19.4, 14.3, 12.3, -9.7]
tces_m = [33.5, 15.5, 7.8, 16.2, 56.4, 39.3]
clrs_m = [NAVY, TEAL, GOLD, STEEL, LIGHT_BLUE, CRIMSON]
bars = ax.bar(segs_m, rotces_m, color=clrs_m, width=0.55, edgecolor=DARK_NAVY, lw=0.6)
ax.axhline(10.64, color=CRIMSON, linestyle="--", lw=1.5, label="Cost of Equity Ke (10.64%)")
ax.axhline(11.5, color=DARK_NAVY, linestyle=":", lw=1.4, label="Consolidated 3Q26 RoTCE (11.5%)")
ax.axhline(0, color="black", lw=0.8)
for b, r_val, t_val in zip(bars, rotces_m, tces_m):
    ypos = r_val + 1.0 if r_val >= 0 else r_val - 2.6
    ax.text(b.get_x() + b.get_width()/2, ypos, f"{r_val:.1f}%\n(${t_val:.1f}B TCE)", ha="center", va="bottom" if r_val >= 0 else "top", fontsize=8.3, fontweight="bold", color=DARK_NAVY)
ax.set_ylabel("Q3 2026 Annualized RoTCE (%)")
ax.set_ylim(-16, 38)
ax.set_title("Citigroup — Q3 2026 Segment RoTCE & Allocated TCE: All 5 Core Segments Exceed Cost of Equity", color=DARK_NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.6)
ax.legend(loc="upper right")
save_fig(fig, "chart_08_segment_rotce_vs_tce.png", "Citigroup Q3 2026 Earnings Release & Financial Data Supplement (2026-10-13).")
log_chart("chart_08_segment_rotce_vs_tce.png", "Segment RoTCE vs. Allocated TCE", "All 5 core operating segments earn 12.3%–31.2% RoTCE while All Other drags.")

# -------------------------------------------------------------------------
# CHART 09: Services Crown Jewel — Revenue, Net Income & RoTCE (FY21–FY27E)
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
yrs_s = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY27E"]
rev_s = [12.54, 16.13, 18.64, 20.27, 22.64, 25.37, 27.19]
ni_s  = [3.79,  5.30,  5.07,  6.98,  8.12,  9.98,  10.90]
rot_s = [16.5,  21.0,  19.8,  22.4,  24.6,  29.8,  31.5]
xs = np.arange(len(yrs_s))
ax1.bar(xs - 0.18, rev_s, width=0.35, label="Services Revenue ($B)", color=NAVY)
ax1.bar(xs + 0.18, ni_s, width=0.35, label="Services Net Income ($B)", color=TEAL)
ax1.set_xticks(xs)
ax1.set_xticklabels(yrs_s)
ax1.set_ylabel("USD Billions")
ax1.set_ylim(0, 33)
ax1.grid(True, axis="y", alpha=0.6)
ax2 = ax1.twinx()
ax2.plot(xs, rot_s, color=GOLD, marker="D", lw=2.4, label="Services RoTCE (%)")
for i, rv in enumerate(rot_s):
    ax2.text(i, rv + 1.0, f"{rv:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color="#9A6B16")
ax2.set_ylabel("Services RoTCE (%)", color="#9A6B16")
ax2.set_ylim(10, 38)
ax1.set_title("Services Crown Jewel (TTS & Securities Services) — Compounding Revenue, Earnings & >30% RoTCE", color=DARK_NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", ncol=2)
save_fig(fig, "chart_09_services_crown_jewel.png", "Citigroup April 3, 2026 Recast Supplement, Q3 2026 Supplement & Analyst Model.")
log_chart("chart_09_services_crown_jewel.png", "Services Crown Jewel Growth & >30% RoTCE", "Services revenue doubling FY21–FY27E with RoTCE exceeding 30%.")

# -------------------------------------------------------------------------
# CHART 10: Wealth Turnaround (incl. Retail Banking)
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
yrs_w = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY27E"]
rev_w = [9.87, 9.62, 9.33, 9.73, 11.27, 12.37, 13.59]
ni_w  = [1.71, 0.15, -0.34, 0.30, 1.18, 1.90, 2.35]
eff_w = [82, 95, 104, 96, 84, 76, 71]
xw = np.arange(len(yrs_w))
ax1.bar(xw - 0.18, rev_w, width=0.35, label="Wealth Revenue ($B)", color=STEEL)
ax1.bar(xw + 0.18, ni_w, width=0.35, label="Wealth Net Income ($B)", color=GREEN)
ax1.axhline(0, color="black", lw=0.7)
ax1.set_xticks(xw)
ax1.set_xticklabels(yrs_w)
ax1.set_ylabel("USD Billions")
ax1.set_ylim(-1.5, 16.5)
ax1.grid(True, axis="y", alpha=0.6)
ax2 = ax1.twinx()
ax2.plot(xw, eff_w, color=CRIMSON, marker="o", lw=2.3, label="Wealth Efficiency Ratio (%)")
for i, ev in enumerate(eff_w):
    ax2.text(i, ev + 2.2, f"{ev}%", ha="center", fontsize=8.5, fontweight="bold", color=CRIMSON)
ax2.set_ylabel("Efficiency Ratio (%)", color=CRIMSON)
ax2.set_ylim(55, 118)
ax1.set_title("Wealth Turnaround (incl. Retail Banking) — Efficiency Compression & Earnings Breakout", color=DARK_NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", ncol=2)
save_fig(fig, "chart_10_wealth_turnaround.png", "Citigroup Recast 5-Yr Supplement, Q3 2026 Form 10-Q & Analyst Model.")
log_chart("chart_10_wealth_turnaround.png", "Wealth Turnaround & Margin Expansion", "Wealth efficiency drops from 104% (FY23) to 75% (3Q26) as NNIA hits $38B.")

# -------------------------------------------------------------------------
# CHART 11: USCC Cards Economics (Revenue, NCL Rate & RoTCE)
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
yrs_u = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "3Q26 Ann."]
rev_u = [13.21, 14.34, 16.57, 17.81, 18.26, 18.66]
ncl_u = [2.28, 1.95, 3.32, 4.51, 4.29, 3.69]
rot_u = [38.9, 22.0, 14.3, 9.6, 16.8, 21.8]
xu = np.arange(len(yrs_u))
ax1.bar(xu, rev_u, width=0.48, color=TEAL, alpha=0.88, label="USCC Net Revenue ($B)")
for i, v in enumerate(rev_u):
    ax1.text(i, v + 0.35, f"${v:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=DARK_NAVY)
ax1.set_xticks(xu)
ax1.set_xticklabels(yrs_u)
ax1.set_ylabel("USCC Net Revenue ($ Billions)")
ax1.set_ylim(0, 23)
ax1.grid(True, axis="y", alpha=0.6)
ax2 = ax1.twinx()
ax2.plot(xu, rot_u, color=NAVY, marker="o", lw=2.2, label="USCC RoTCE (%)")
ax2.plot(xu, [v * 5 for v in ncl_u], color=CRIMSON, marker="s", lw=2.0, linestyle="--", label="NCL Rate % (scaled ×5; 3Q26 = 3.7%)")
for i, (rt, nc) in enumerate(zip(rot_u, ncl_u)):
    ax2.text(i, rt + 1.4, f"{rt:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2.text(i, nc*5 - 2.6, f"{nc:.2f}%", ha="center", fontsize=7.8, color=CRIMSON, fontweight="bold")
ax2.set_ylabel("RoTCE (%) / Scaled NCL Rate")
ax2.set_ylim(0, 46)
ax1.set_title("U.S. Consumer Cards (USCC) — AA Portfolio Ramp, NCL Stabilization & >21% RoTCE", color=DARK_NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", fontsize=8)
save_fig(fig, "chart_11_uscc_cards_economics.png", "Citigroup Recast 5-Yr Supplement & Q3 2026 Earnings Release (AA portfolio onboarded Q2 2026).")
log_chart("chart_11_uscc_cards_economics.png", "USCC Credit Cards Economics & NCLs", "USCC net revenue, NCL rate normalization from 4.51% peak, and 21.8% RoTCE.")

# -------------------------------------------------------------------------
# CHART 12: Markets & Banking Revenue Recovery
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.2, 4.6))
yrs_mb = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY27E"]
mkt_r = [19.11, 20.40, 18.89, 20.05, 22.41, 24.98, 25.77]
bnk_r = [8.03,  4.79,  3.91,  5.32,  6.38,  7.20,  7.68]
xm = np.arange(len(yrs_mb))
ax.bar(xm - 0.18, mkt_r, width=0.35, label="Markets Revenue ($B — FICC + Equities)", color=NAVY)
ax.bar(xm + 0.18, bnk_r, width=0.35, label="Banking Revenue ($B — IB + Corp Lending)", color=GOLD)
for i in range(len(yrs_mb)):
    ax.text(i - 0.18, mkt_r[i] + 0.4, f"${mkt_r[i]:.1f}", ha="center", fontsize=8, color=DARK_NAVY, fontweight="bold")
    ax.text(i + 0.18, bnk_r[i] + 0.4, f"${bnk_r[i]:.1f}", ha="center", fontsize=8, color="#8A6114", fontweight="bold")
ax.set_xticks(xm)
ax.set_xticklabels(yrs_mb)
ax.set_ylabel("Revenue ($ Billions)")
ax.set_ylim(0, 30)
ax.set_title("Institutional Markets & Banking — Prime Brokerage Expansion & IB Fee Share Rebound", color=DARK_NAVY, pad=10)
ax.grid(True, axis="y", alpha=0.6)
ax.legend(loc="upper left")
save_fig(fig, "chart_12_markets_and_banking_cycle.png", "Citigroup Recast 5-Yr Supplement, Q3 2026 10-Q & Analyst Base Case Model.")
log_chart("chart_12_markets_and_banking_cycle.png", "Markets & Banking Revenue Cycle", "Markets Prime growth and Banking IB fee rebound FY21A–FY27E.")

# -------------------------------------------------------------------------
# CHART 13: Credit Provision & Reserve Coverage Ratio
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
x = np.arange(len(YEARS))
prov_v = vals("provision", 1000.0)
loans_v = vals("gross_loans", 1000.0)
prov_bps = [p / l * 10000 for p, l in zip(prov_v, loans_v)]
ax1.bar(x, prov_v, width=0.52, color=STEEL, alpha=0.88, label="Provision for Credit Losses ($B)")
for i, pv in enumerate(prov_v):
    ax1.text(i, pv + 0.25, f"${pv:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=DARK_NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS)
ax1.set_ylabel("Provision for Credit Losses ($B)")
ax1.set_ylim(0, 16)
ax1.grid(True, axis="y", alpha=0.6)
ax2 = ax1.twinx()
ax2.plot(x, prov_bps, color=CRIMSON, marker="o", lw=2.2, label="Provision / EOP Gross Loans (bps)")
for i, bp in enumerate(prov_bps):
    ax2.text(i, bp + 5, f"{bp:.0f} bps", ha="center", fontsize=8, fontweight="bold", color=CRIMSON)
ax2.set_ylabel("Credit Cost (bps of Loans)", color=CRIMSON)
ax2.set_ylim(80, 185)
ax1.set_title("Credit Cost Trajectory — Provision for Credit Losses & Normalized Credit Cost (FY23A–FY31E)", color=DARK_NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left")
save_fig(fig, "chart_13_credit_provision_and_acll.png", "Citigroup FY2025 10-K, Q3 2026 10-Q & Analyst Base Case Model (3Q26 ACLL = $20.1B / 2.45% of loans).")
log_chart("chart_13_credit_provision_and_acll.png", "Credit Provision & Credit Cost (bps)", "Annual credit provisions and credit cost normalizing ~125–128 bps of loans.")

# -------------------------------------------------------------------------
# CHART 14: Balance Sheet Composition ($2.94T at Q3 2026)
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
a_lbls = ["Net Loans\n($800B)", "Trading Assets\n($635B)", "Investments\n($473B)", "Resale / Sec Borr.\n($411B)", "Cash & Bank Dep.\n($355B)", "Brokerage & Other\n($268B)"]
a_vals = [799.6, 635.1, 472.8, 411.3, 354.8, 267.7]
ax1.barh(a_lbls[::-1], a_vals[::-1], color=[SLATE, LIGHT_BLUE, GOLD, TEAL, STEEL, NAVY], height=0.6)
for i, v in enumerate(a_vals[::-1]):
    ax1.text(v + 12, i, f"{v/2941.3*100:.1f}%", va="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
ax1.set_xlim(0, 960)
ax1.set_xlabel("USD Billions")
ax1.set_title("Assets Mix ($2,941B Total, 3Q26)", color=DARK_NAVY, fontsize=11)
ax1.grid(True, axis="x", alpha=0.6)

l_lbls = ["U.S. Deposits\n($805B)", "Intl. Deposits\n($700B)", "Repos / Sec Loan.\n($410B)", "Long-Term Debt\n($346B)", "Trading / Brok. / ST\n($468B)", "Total Equity\n($212B)"]
l_vals = [805.3, 700.0, 410.2, 345.8, 468.2, 211.8]
ax2.barh(l_lbls[::-1], l_vals[::-1], color=[GREEN, SLATE, LIGHT_BLUE, GOLD, TEAL, NAVY], height=0.6)
for i, v in enumerate(l_vals[::-1]):
    ax2.text(v + 12, i, f"{v/2941.3*100:.1f}%", va="center", fontsize=8.5, fontweight="bold", color=DARK_NAVY)
ax2.set_xlim(0, 960)
ax2.set_xlabel("USD Billions")
ax2.set_title("Funding & Equity Mix (LDR = 54.5%)", color=DARK_NAVY, fontsize=11)
ax2.grid(True, axis="x", alpha=0.6)
fig.suptitle("Citigroup — $2.94 Trillion Fortress Balance Sheet & High-Liquidity Funding Profile (Q3 2026)", fontsize=12, fontweight="bold", color=DARK_NAVY, y=0.98)
save_fig(fig, "chart_14_balance_sheet_composition.png", "Citigroup Q3 2026 Financial Data Supplement Table #12 (as of September 30, 2026).")
log_chart("chart_14_balance_sheet_composition.png", "Balance Sheet & Liquidity Composition", "$2.94T asset and funding breakdown highlighting 54.5% loan-to-deposit ratio.")

# -------------------------------------------------------------------------
# CHART 15: Basel III Standardized CET1 Ratio & RWA Trajectory
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
x = np.arange(len(YEARS))
rwa_v = vals("rwa", 1000.0)
cet1_r = [v * 100 for v in vals("cet1_ratio")]
ax1.bar(x, rwa_v, width=0.52, color=LIGHT_BLUE, edgecolor=STEEL, lw=0.7, label="Standardized RWA ($B)")
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS)
ax1.set_ylabel("Standardized Risk-Weighted Assets ($B)")
ax1.set_ylim(0, 1750)
ax1.grid(True, axis="y", alpha=0.6)

ax2 = ax1.twinx()
ax2.plot(x, cet1_r, color=NAVY, marker="o", lw=2.5, label="Standardized CET1 Ratio (%)")
ax2.axhline(11.60, color=CRIMSON, linestyle="--", lw=1.6, label="Regulatory Minimum (11.60%: 4.5%+3.6% SCB+3.5% G-SIB)")
ax2.axhline(12.25, color=GOLD, linestyle=":", lw=1.6, label="Base Case Management Target Floor (12.25%)")
for i, cr in enumerate(cet1_r):
    ax2.text(i, cr + 0.18, f"{cr:.2f}%", ha="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
ax2.set_ylabel("CET1 Capital Ratio (%)", color=NAVY)
ax2.set_ylim(10.5, 15.2)
ax1.set_title("Basel III Standardized CET1 Capital Cushion & RWA Discipline (FY2023A–FY2031E)", color=DARK_NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="lower right", fontsize=7.8)
save_fig(fig, "chart_15_cet1_capital_and_rwa.png", "Citigroup FY2025 10-K, Q3 2026 10-Q (SCB locked at 3.6% through 2027) & Analyst Model.")
log_chart("chart_15_cet1_capital_and_rwa.png", "Standardized CET1 Ratio & RWA", "CET1 ratio consistently above 11.60% regulatory minimum and 12.25% management floor.")

# -------------------------------------------------------------------------
# CHART 16: $30B Capital Return Engine & Share Count Reduction
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
x = np.arange(len(YEARS))
div_v = vals("common_divs", 1000.0)
bb_v  = vals("buybacks", 1000.0)
sh_v  = vals("eop_shares", 1.0)
ax1.bar(x, div_v, width=0.54, label="Common Cash Dividends ($B)", color=TEAL)
ax1.bar(x, bb_v, bottom=div_v, width=0.54, label="Common Share Repurchases ($B)", color=NAVY)
for i in range(len(YEARS)):
    tot = div_v[i] + bb_v[i]
    ax1.text(i, tot + 0.45, f"${tot:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=DARK_NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS)
ax1.set_ylabel("Annual Common Capital Return ($B)")
ax1.set_ylim(0, 27)
ax1.grid(True, axis="y", alpha=0.6)

ax2 = ax1.twinx()
ax2.plot(x, sh_v, color=CRIMSON, marker="D", lw=2.3, label="EOP Basic Common Shares (M)")
for i, sh in enumerate(sh_v):
    ax2.text(i, sh + 32, f"{sh:.0f}M", ha="center", fontsize=8, fontweight="bold", color=CRIMSON)
ax2.set_ylabel("EOP Common Shares Outstanding (M)", color=CRIMSON)
ax2.set_ylim(950, 2100)
ax1.set_title("Citigroup — $30B Buyback Engine: $96.5B Cumulative FY27E–FY31E Capital Return & -36% Share Shrink", color=DARK_NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", fontsize=8)
save_fig(fig, "chart_16_capital_return_and_share_shrink.png", "Citigroup SEC Filings (July 2026 $30B Buyback Authorization) & Analyst Base Case Model.")
log_chart("chart_16_capital_return_and_share_shrink.png", "Capital Return & Share Retirement", "Dividends + buybacks shrinking EOP share count from 1,903M (FY23) to 1,212M (FY31E).")

# -------------------------------------------------------------------------
# CHART 17: Per-Share Compounding — TBVPS & GAAP Diluted EPS
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
x = np.arange(len(YEARS))
tbv_v = vals("tbvps")
eps_v = vals("diluted_eps")
ax1.bar(x, tbv_v, width=0.52, color=LIGHT_BLUE, edgecolor=NAVY, lw=0.8, label="Tangible Book Value Per Share (TBVPS, $)")
for i, tv in enumerate(tbv_v):
    ax1.text(i, tv + 2.5, f"${tv:.2f}", ha="center", fontsize=8, fontweight="bold", color=DARK_NAVY)
ax1.set_xticks(x)
ax1.set_xticklabels(YEARS)
ax1.set_ylabel("TBVPS (USD / Share)")
ax1.set_ylim(0, 205)
ax1.grid(True, axis="y", alpha=0.6)

ax2 = ax1.twinx()
ax2.plot(x, eps_v, color=TEAL, marker="o", lw=2.5, label="GAAP Diluted EPS ($/sh)")
for i, ev in enumerate(eps_v):
    ax2.text(i, ev + 0.65, f"${ev:.2f}", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
ax2.set_ylabel("GAAP Diluted EPS (USD / Share)", color=TEAL)
ax2.set_ylim(0, 26)
ax1.set_title("Per-Share Compounding — TBVPS (10.7% CAGR FY26E–31E) & GAAP Diluted EPS (13.3% CAGR)", color=DARK_NAVY, pad=10)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left")
save_fig(fig, "chart_17_tbvps_and_eps_compounding.png", "Citigroup SEC Filings & Analyst Base Case Model (C_Financial_Model_2026-11-30.xlsx).")
log_chart("chart_17_tbvps_and_eps_compounding.png", "TBVPS & GAAP Diluted EPS Compounding", "Accretive buybacks + RoTCE expansion compounding TBVPS to $173.45 and EPS to $21.21.")

# -------------------------------------------------------------------------
# CHART 18: Peer Valuation Scatter — P/TBV vs. RoTCE OLS Regression (R² = 86.0%)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 5.0))
p_tks = ["JPM", "BAC", "WFC", "GS", "MS", "USB", "PNC", "COF", "STT", "NTRS"]
p_rot = np.array([peers[t]["ltm_rotce"] * 100 for t in p_tks])
p_ptb = np.array([peers[t]["ptbv"] for t in p_tks])
ax.scatter(p_rot, p_ptb, s=95, color=STEEL, edgecolor=DARK_NAVY, lw=1.0, zorder=4, label="U.S. Bank Peers (LTM 3Q26)")

# Offsets to guarantee zero label overlap
offsets = {
    "JPM": (0.3, 0.04), "MS": (-1.3, 0.06), "GS": (0.3, -0.05), "NTRS": (0.3, 0.04),
    "STT": (0.3, 0.02), "USB": (0.3, -0.06), "WFC": (-1.2, 0.06), "COF": (0.3, -0.08),
    "PNC": (0.3, -0.06), "BAC": (0.3, -0.04)
}
for t, rx, py in zip(p_tks, p_rot, p_ptb):
    dx, dy = offsets[t]
    ax.annotate(t, (rx, py), xytext=(rx + dx, py + dy), fontsize=8.8, fontweight="bold", color=DARK_NAVY)

# OLS regression line from model
slope = s["ptbv_ols_slope"]
intercept = s["ptbv_ols_int"]
r2 = s["ptbv_ols_r2"]
x_line = np.linspace(11.0, 23.0, 50)
y_line = intercept + slope * (x_line / 100.0)
ax.plot(x_line, y_line, color=NAVY, linestyle="--", lw=1.8, label=f"Peer OLS Fit: P/TBV = {intercept:.2f} + {slope:.1f}×RoTCE (R² = {r2*100:.1f}%)")

# Plot Citigroup Spot (1.15x at 12.35% FY27E RoTCE) and Target (1.25x FY27E TBV)
c_rot = s["rotce"]["FY2027E"] * 100
c_ptb_spot = s["current_price"] / s["tbvps"]["LTM_3Q26"]
c_ptb_fy27_spot = s["current_price"] / s["tbvps"]["FY2027E"]
ax.scatter([c_rot], [c_ptb_fy27_spot], s=180, color=CRIMSON, marker="*", edgecolor="black", lw=0.8, zorder=6, label=f"Citigroup Spot vs FY27E TBV ({c_ptb_fy27_spot:.2f}x at 12.4% RoTCE)")
ax.scatter([c_rot], [s["target_fy27_ptbv"]], s=150, color=GREEN, marker="D", edgecolor="black", lw=0.8, zorder=6, label=f"Citigroup at $143 Target ({s['target_fy27_ptbv']:.2f}x FY27E TBV)")
ax.annotate("", xy=(c_rot, s["target_fy27_ptbv"] - 0.03), xytext=(c_rot, c_ptb_fy27_spot + 0.04),
            arrowprops=dict(arrowstyle="->", color=GREEN, lw=2.0))
ax.set_xlabel("Return on Tangible Common Equity — RoTCE (%)")
ax.set_ylabel("Price / Tangible Book Value (P/TBV, x)")
ax.set_xlim(10.5, 23.5)
ax.set_ylim(0.8, 3.15)
ax.set_title("U.S. Bank Valuation Regression — P/TBV vs. RoTCE (R² = 86.0%): Citigroup Re-Rating Gap", color=DARK_NAVY, pad=10)
ax.grid(True, alpha=0.6)
ax.legend(loc="upper left", fontsize=8)
save_fig(fig, "chart_18_peer_ptbv_vs_rotce_regression.png", "SEC Q3 2026 Filings & Yahoo Finance NYSE Closes as of November 30, 2026.")
log_chart("chart_18_peer_ptbv_vs_rotce_regression.png", "P/TBV vs. RoTCE Peer OLS Regression", "86.0% R² peer regression showing Citigroup's steep discount to justified P/TBV.")

# -------------------------------------------------------------------------
# CHART 19: Peer Forward P/E & Efficiency Ratio Benchmarking
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
all_tks = ["C (Spot)"] + p_tks
fpes = [s["current_price"] / s["diluted_eps"]["FY2027E"]] + [peers[t]["forward_pe"] for t in p_tks]
effs = [s["efficiency"]["FY2027E"] * 100] + [peers[t]["ltm_efficiency"] * 100 for t in p_tks]

order1 = np.argsort(fpes)
t1 = [all_tks[i] for i in order1]
v1 = [fpes[i] for i in order1]
c1 = [CRIMSON if tk.startswith("C ") else STEEL for tk in t1]
ax1.barh(t1, v1, color=c1, height=0.62)
ax1.axvline(np.median([peers[t]["forward_pe"] for t in p_tks]), color=GOLD, linestyle="--", lw=1.5, label="Peer Median (10.4x)")
for i, v in enumerate(v1):
    ax1.text(v + 0.15, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
ax1.set_xlim(0, 15.0)
ax1.set_title("Forward P/E Multiple (x)", color=DARK_NAVY, fontsize=11)
ax1.legend(loc="lower right", fontsize=8)
ax1.grid(True, axis="x", alpha=0.6)

order2 = np.argsort(effs)
t2 = [all_tks[i] for i in order2]
v2 = [effs[i] for i in order2]
c2 = [TEAL if tk.startswith("C ") else LIGHT_BLUE for tk in t2]
ax2.barh(t2, v2, color=c2, height=0.62)
ax2.axvline(np.median([peers[t]["ltm_efficiency"] * 100 for t in p_tks]), color=GOLD, linestyle="--", lw=1.5, label="Peer Median (61.9%)")
for i, v in enumerate(v2):
    ax2.text(v + 0.6, i, f"{v:.1f}%", va="center", fontsize=8.2, fontweight="bold", color=DARK_NAVY)
ax2.set_xlim(0, 80)
ax2.set_title("Operating Efficiency Ratio (Lower = Better)", color=DARK_NAVY, fontsize=11)
ax2.legend(loc="lower right", fontsize=8)
ax2.grid(True, axis="x", alpha=0.6)
fig.suptitle("Peer Benchmarking — Citigroup Trades Near Lowest Forward P/E Despite Top-Quartile Efficiency", fontsize=12, fontweight="bold", color=DARK_NAVY, y=0.98)
save_fig(fig, "chart_19_peer_forward_pe_and_efficiency.png", "Yahoo Finance 2026-11-30 Closes & Q3 2026 SEC Filings; Citigroup reflects FY27E Base Case.")
log_chart("chart_19_peer_forward_pe_and_efficiency.png", "Peer Forward P/E & Efficiency Ratio", "C at 8.95x FY27E P/E vs. 10.4x peer median despite 58.2% efficiency beating 61.9% median.")

# -------------------------------------------------------------------------
# CHART 20: Intrinsic Value Decomposition (Excess-Capital DDM vs. Residual Income)
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.6))
# Left: Excess-Capital DDM ($148.72)
ddm_parts = [s["ddm_pv_explicit"]/s["diluted_shares_m"], s["ddm_pv_tv"]/s["diluted_shares_m"], s["ddm_init_excess_cet1"]/s["diluted_shares_m"]]
ddm_lbls = ["PV Explicit CFs\n(FY27E–FY31E)", "PV Terminal\nValue (EOY t=5)", "Initial Excess\nCET1 (FY26E)", "Total DDM\nValue / Sh"]
cum1 = [0, ddm_parts[0], ddm_parts[0]+ddm_parts[1], 0]
hts1 = [ddm_parts[0], ddm_parts[1], ddm_parts[2], s["ddm_perp"]]
clrs1 = [TEAL, NAVY, GOLD, GREEN]
ax1.bar(ddm_lbls, hts1, bottom=cum1, color=clrs1, width=0.55)
for i, (h, b) in enumerate(zip(hts1, cum1)):
    ax1.text(i, b + h + 2.5, f"${h:.2f}", ha="center", fontsize=8.8, fontweight="bold", color=DARK_NAVY)
ax1.set_ylim(0, 175)
ax1.set_ylabel("Implied Equity Value ($/sh)")
ax1.set_title("Model 1: Excess-Capital DDM ($148.72)", color=DARK_NAVY, fontsize=11)
ax1.grid(True, axis="y", alpha=0.6)

# Right: Residual Income ($139.18)
ri_parts = [s["ri_anchor_tce"]/s["diluted_shares_m"], s["ri_pv_explicit"]/s["diluted_shares_m"], s["ri_pv_tv"]/s["diluted_shares_m"]]
ri_lbls = ["FY26E Anchor\nTCE / Share", "PV Explicit\nResidual Inc.", "PV Terminal\nResidual Inc.", "Total RI\nValue / Sh"]
cum2 = [0, ri_parts[0], ri_parts[0]+ri_parts[1], 0]
hts2 = [ri_parts[0], ri_parts[1], ri_parts[2], s["ri_price"]]
clrs2 = [STEEL, TEAL, NAVY, GREEN]
ax2.bar(ri_lbls, hts2, bottom=cum2, color=clrs2, width=0.55)
for i, (h, b) in enumerate(zip(hts2, cum2)):
    ax2.text(i, b + h + 2.5, f"${h:.2f}", ha="center", fontsize=8.8, fontweight="bold", color=DARK_NAVY)
ax2.set_ylim(0, 175)
ax2.set_ylabel("Implied Equity Value ($/sh)")
ax2.set_title("Model 2: Residual Income ($139.18)", color=DARK_NAVY, fontsize=11)
ax2.grid(True, axis="y", alpha=0.6)
fig.suptitle("Citigroup — Intrinsic Equity Valuation Bridges at Ke = 10.64% (72% of RI Value Backed by Hard TCE)", fontsize=11.8, fontweight="bold", color=DARK_NAVY, y=0.98)
save_fig(fig, "chart_20_ddm_and_ri_value_bridge.png", "Analyst Equity-Level Valuation Model (C_Financial_Model_2026-11-30.xlsx, DCF Tab).")
log_chart("chart_20_ddm_and_ri_value_bridge.png", "DDM & Residual Income Value Bridges", "Waterfall decomposition of Excess-Capital DDM ($148.72) and Residual Income ($139.18).")

# -------------------------------------------------------------------------
# CHART 28: DCF Sensitivity 2-Way Heatmap (Mandatory Core Chart — FLOAT fmt='.2f'!)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.2, 5.0))
mat = np.array(s["sens_matrix"], dtype=float)
ke_lbls = [f"{k:.2f}%" for k in s["sens_ke"]]
g_lbls  = [f"{g:.2f}%" for g in s["sens_g"]]
sns.heatmap(
    mat, annot=True, fmt=".2f", cmap="YlGnBu", linewidths=0.8, linecolor="white",
    xticklabels=g_lbls, yticklabels=ke_lbls, ax=ax,
    cbar_kws={"label": "Implied Equity Value Per Share (USD)"},
    annot_kws={"size": 10, "weight": "bold"}
)
# Highlight center Base Case cell (row 2, col 2)
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=CRIMSON, lw=2.8))
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold")
ax.set_ylabel("CAPM Cost of Common Equity (Ke)", fontweight="bold")
fig.suptitle("Citigroup — Excess-Capital Equity DDM 5×5 Sensitivity ($/sh): Ke vs. Terminal g\n(Base Center = $148.72 at Ke 10.64%, g 2.75% | Spot = $117.12)", fontsize=10.8, fontweight="bold", color=DARK_NAVY, y=0.98)
fig.tight_layout(rect=[0, 0.03, 1, 0.90])
fig.text(0.01, 0.008, "Source: Analyst Equity-Level Valuation Model (C_Financial_Model_2026-11-30.xlsx, DCF!B59:F63).", fontsize=7.5, color="#555555", style="italic")
fig.savefig(CHARTS / "chart_28_dcf_sensitivity_heatmap.png", dpi=300, facecolor="white")
plt.close(fig)
log_chart("chart_28_dcf_sensitivity_heatmap.png", "DDM 5x5 Sensitivity Heatmap (Ke x g)", "2-way heatmap formatted with float $.2f across Ke 9.64%–11.64% and g 1.75%–3.75%.")

# -------------------------------------------------------------------------
# CHART 32: Institutional Valuation Football Field (Mandatory Core Chart)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(10.2, 5.4))
methods = [
    "Excess-Capital Equity DDM\n(40% Wt | ±50bps Ke & g)",
    "Residual Income / Excess Return\n(30% Wt | Ke = 10.64%)",
    "Justified P/TBV vs. RoTCE Reg.\n(15% Wt | 1.02x–1.45x FY27E)",
    "Forward P/E Trading Comps\n(15% Wt | 9.5x–11.5x FY27E)",
    "Cross-Check: DDM Exit P/E\n(0% Wt | 10.5x FY31E NI)",
    "Scenario Range (Bear / Base / Bull)\n(20% / 60% / 20% Prob-Wt)",
    "52-Week NYSE Trading Range\n(Trailing 12M through 2026-11-30)",
]
lows  = [134.17, 122.48, 116.65, 124.36, 134.57, s["bear_bull"]["bear_val"], 102.01]
bases = [148.72, 139.18, 141.29, 137.45, 149.52, s["target_raw"], 117.12]
highs = [167.45, 155.88, 165.93, 150.54, 164.47, s["bear_bull"]["bull_val"], 147.96]
clrs_ff = [NAVY, STEEL, TEAL, GOLD, LIGHT_BLUE, "#5B2C6F", SLATE]

y_pos = np.arange(len(methods))[::-1]
for yp, lo, ba, hi, clr in zip(y_pos, lows, bases, highs, clrs_ff):
    ax.barh(yp, hi - lo, left=lo, height=0.52, color=clr, alpha=0.82, edgecolor=DARK_NAVY, lw=0.7)
    ax.plot(ba, yp, marker="D", color="white", markeredgecolor=DARK_NAVY, markersize=6.5, zorder=5)
    ax.text(lo - 2.2, yp, f"${lo:.2f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color=DARK_NAVY)
    ax.text(hi + 2.2, yp, f"${hi:.2f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color=DARK_NAVY)

ax.axvline(s["current_price"], color=CRIMSON, linestyle="--", lw=2.0, label=f"Current Spot Price (${s['current_price']:.2f})")
ax.axvline(s["target_rounded"], color=GREEN, linestyle="-", lw=2.2, label=f"12M Target Price (${s['target_rounded']:.0f}.00, +22.1% BUY)")
ax.set_yticks(y_pos)
ax.set_yticklabels(methods, fontsize=8.6)
ax.set_xlabel("Implied Equity Value Per Share (USD)", fontweight="bold")
ax.set_xlim(66, 226)
ax.grid(True, axis="x", alpha=0.6)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.11), ncol=2, fontsize=8.8)
fig.suptitle("Citigroup Inc. (NYSE: C) — Valuation Football Field & 12M Target ($143.00 BUY)", fontsize=11.5, fontweight="bold", color=DARK_NAVY, y=0.98)
fig.tight_layout(rect=[0, 0.03, 1, 0.92])
fig.text(0.01, 0.008, "Source: Analyst Equity-Level Valuation Model (C_Financial_Model_2026-11-30.xlsx, Valuation Summary Tab).", fontsize=7.5, color="#555555", style="italic")
fig.savefig(CHARTS / "chart_32_valuation_football_field.png", dpi=300, facecolor="white")
plt.close(fig)
log_chart("chart_32_valuation_football_field.png", "Valuation Football Field & Scenario Range", "Horizontal range comparison across 4 equity-level valuation methods, Exit P/E, Bear/Base/Bull, and 52W range.")

# Write chart_index.txt
idx_txt = [
    "CITIGROUP INC. (NYSE: C) — INSTITUTIONAL CHART INDEX (22 CHARTS @ 300 DPI)",
    "Date Stamp: 2026-11-30 | Market Anchor: $117.12 | 12M Target: $143.00 (BUY, +22.1%)",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    "=" * 100,
    "Filename | Chart Title | Analytical Coverage",
    "-" * 100,
] + index_entries + [
    "-" * 100,
    "Omitted Template Charts (No-Fabrication Rule): Undisclosed SaaS cohorts, private VC rounds, and industrial EV/EBITDA charts omitted because Citigroup is a regulated G-SIB bank valued 100% at the equity level (Ke).",
]
(CHARTS / "chart_index.txt").write_text("\n".join(idx_txt) + "\n")
print(f"Generated {len(index_entries)} PNG charts + chart_index.txt in {CHARTS}")
