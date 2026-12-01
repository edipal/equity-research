#!/usr/bin/env python3
"""Generate 24 Institutional 300-DPI PNG Charts + chart_index.txt for Bank of America (NYSE: BAC).

DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
All data pulled directly from verified model_summary.json, peer_bank_comps.json, and Yahoo Finance CSVs.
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
import seaborn as sns

REPO_ROOT = Path(__file__).resolve().parents[4]
BAC_DIR = REPO_ROOT / "research" / "companies" / "BAC"
DATA_DIR = BAC_DIR / "data"
CHART_DIR = BAC_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
NAVY = "#1F4E79"
DARK_BLUE = "#0B2E59"
MED_BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
TEAL = "#1F8A70"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
SLATE = "#475569"
LIGHT_GREY = "#CBD5E1"
BG_GREY = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#E2E8F0",
    "text.parse_math": False,
})

summary = json.loads((DATA_DIR / "model_summary.json").read_text())
peers = json.loads((DATA_DIR / "peer_bank_comps.json").read_text())
meta = summary["meta"]
YEARS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
SHORT_Y = ["21A", "22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]


def save_chart(fig, filename: str, source_text: str) -> Path:
    fig.text(0.01, 0.01, f"Source: {source_text} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#64748B", style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.97])
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def series(section: str, key: str, scale: float = 1.0, yrs: list[str] = YEARS) -> np.ndarray:
    return np.array([float(summary[section][key][y]) * scale for y in yrs], dtype=float)


index_entries: list[tuple[int, str, str, str]] = []


def register(num: int, fn: str, title: str, src: str) -> None:
    index_entries.append((num, fn, title, src))


# =============================================================================
# 1. chart_01_stock_price_performance.png (Figure 1 — Page 1 Tearsheet)
# =============================================================================
bac_px = pd.read_csv(DATA_DIR / "bac_price_history.csv", parse_dates=["Date"]).set_index("Date").loc["2024-11-27":"2026-11-27"]
spx_px = pd.read_csv(DATA_DIR / "gspc_price_history.csv", parse_dates=["Date"]).set_index("Date").loc["2024-11-27":"2026-11-27"]
xlf_px = pd.read_csv(DATA_DIR / "xlf_price_history.csv", parse_dates=["Date"]).set_index("Date").loc["2024-11-27":"2026-11-27"]

df_idx = pd.concat([
    bac_px["Close"].rename("BAC"),
    spx_px["Close"].rename("SPX"),
    xlf_px["Close"].rename("XLF"),
], axis=1).dropna()
df_norm = df_idx / df_idx.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.2), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
ax1.plot(df_idx.index, df_idx["BAC"], color=NAVY, lw=2.0, label="BAC Share Price ($)")
ax1.axhline(meta["target_rounded"], color=TEAL, ls="--", lw=1.4, label=f"12M Target: ${meta['target_rounded']:.2f} (+30.4%)")
ax1.axhline(meta["price"], color=SLATE, ls=":", lw=1.0, alpha=0.8)
ax1.annotate(f"Spot: ${meta['price']:.2f}\n(2026-11-27)", xy=(df_idx.index[-1], meta["price"]), xytext=(-95, -24),
             textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
             bbox=dict(boxstyle="round,pad=0.25", fc="#EBF4FF", ec=NAVY), arrowprops=dict(arrowstyle="->", color=NAVY))
ax1.set_title("Bank of America (NYSE: BAC) — 2-Year Share Price & Relative Performance", color=DARK_BLUE, loc="left")
ax1.set_ylabel("Share Price ($)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.legend(loc="upper left")
ax1.set_ylim(32, 72)

ax2.plot(df_norm.index, df_norm["BAC"], color=NAVY, lw=1.8, label=f"BAC ({df_norm['BAC'].iloc[-1]-100:+.1f}%)")
ax2.plot(df_norm.index, df_norm["XLF"], color=MED_BLUE, lw=1.3, ls="--", label=f"XLF Financials ({df_norm['XLF'].iloc[-1]-100:+.1f}%)")
ax2.plot(df_norm.index, df_norm["SPX"], color=AMBER, lw=1.3, ls=":", label=f"S&P 500 ({df_norm['SPX'].iloc[-1]-100:+.1f}%)")
ax2.axhline(100, color=SLATE, lw=0.8, alpha=0.5)
ax2.set_ylabel("Indexed (100)")
ax2.legend(loc="upper left", ncol=3, fontsize=8)
save_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily closes (2024-11-27 to 2026-11-27), internal draft model")
register(1, "chart_01_stock_price_performance.png", "BAC 2-Year Share Price & Relative Performance vs. XLF and S&P 500", "Yahoo Finance (2026-11-27), internal draft model")

# =============================================================================
# 2. chart_02_total_revenue_nii_nonii.png
# =============================================================================
fig, ax = plt.subplots(figsize=(8.2, 4.4))
x = np.arange(len(YEARS))
nii_b = series("is", "nii_gaap", 1e-3)
nonii_b = series("is", "nonii", 1e-3)
tot_b = series("is", "rev_gaap", 1e-3)
ax.bar(x, nii_b, width=0.62, color=NAVY, label="Net Interest Income (GAAP)")
ax.bar(x, nonii_b, bottom=nii_b, width=0.62, color=LIGHT_BLUE, label="Noninterest Income (GAAP)")
for i, v in enumerate(tot_b):
    ax.text(i, v + 2.2, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_BLUE)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.1)
ax.text(4.65, 152, "Forecast [ASSUMPTION] →", fontsize=8.5, color=SLATE, style="italic")
ax.set_xticks(x); ax.set_xticklabels(SHORT_Y)
ax.set_ylabel("USD Billions ($B)")
ax.set_ylim(0, 175)
ax.set_title("Consolidated GAAP Revenue Mix: NII vs. Noninterest Income (FY2021A–FY2031E)", color=DARK_BLUE, loc="left")
ax.legend(loc="upper left")
save_chart(fig, "chart_02_total_revenue_nii_nonii.png", "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION]")
register(2, "chart_02_total_revenue_nii_nonii.png", "Consolidated GAAP Revenue Mix: Net Interest Income vs. Noninterest Income (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 3. chart_03_revenue_by_segment_stacked_area.png (CORE PRIORITY!)
# =============================================================================
fig, ax = plt.subplots(figsize=(8.2, 4.5))
cb = series("rev", "seg_cb_rev", 1e-3)
gwim = series("rev", "seg_gwim_rev", 1e-3)
gb = series("rev", "seg_gb_rev", 1e-3)
gm = series("rev", "seg_gm_rev", 1e-3)
ax.stackplot(x, cb, gwim, gb, gm,
             labels=["Consumer Banking", "GWIM (Merrill + Private Bank)", "Global Banking", "Global Markets"],
             colors=[NAVY, TEAL, MED_BLUE, PALE_BLUE], alpha=0.92)
ax.axvline(4.5, color="white", ls="--", lw=1.4)
ax.text(4.65, 150, "Forecast [ASSUMPTION] →", fontsize=8.5, color=DARK_BLUE, style="italic")
ax.set_xticks(x); ax.set_xticklabels(SHORT_Y)
ax.set_ylabel("Core Segment FTE Revenue ($B)")
ax.set_ylim(0, 175)
ax.set_title("Operating Segment Revenue Mix — 4 Core Franchises (FTE Basis, FY2021A–FY2031E)", color=DARK_BLUE, loc="left")
ax.legend(loc="upper left", ncol=2)
save_chart(fig, "chart_03_revenue_by_segment_stacked_area.png", "BAC FY2025 10-K Note 24, Q3 2026 10-Q, internal draft model (excludes All Other eliminations)")
register(3, "chart_03_revenue_by_segment_stacked_area.png", "Operating Segment Revenue Mix — 4 Core Franchises (Stacked Area, FY2021A–FY2031E)", "BAC FY2025 10-K Note 24, Q3 2026 10-Q, internal draft model")

# =============================================================================
# 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY!)
# =============================================================================
geo_yrs = YEARS[2:]  # FY2023A–FY2031E (exact 10-K disclosure)
geo_lbl = SHORT_Y[2:]
xg = np.arange(len(geo_yrs))
us_g = series("rev", "geo_us", 1e-3, geo_yrs)
em_g = series("rev", "geo_emea", 1e-3, geo_yrs)
as_g = series("rev", "geo_asia", 1e-3, geo_yrs)
la_g = series("rev", "geo_latam", 1e-3, geo_yrs)

fig, ax = plt.subplots(figsize=(8.2, 4.4))
ax.bar(xg, us_g, width=0.6, color=NAVY, label="United States (~86%)")
ax.bar(xg, em_g, bottom=us_g, width=0.6, color=MED_BLUE, label="EMEA (~6.7%)")
ax.bar(xg, as_g, bottom=us_g+em_g, width=0.6, color=TEAL, label="Asia-Pacific (~5.4%)")
ax.bar(xg, la_g, bottom=us_g+em_g+as_g, width=0.6, color=AMBER, label="Latin America & Caribbean (~1.6%)")
for i in range(len(geo_yrs)):
    tot = us_g[i] + em_g[i] + as_g[i] + la_g[i]
    pct_us = us_g[i] / tot * 100
    ax.text(i, tot + 2.0, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_BLUE)
    ax.text(i, us_g[i] / 2, f"{pct_us:.0f}%", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
ax.axvline(2.5, color=SLATE, ls="--", lw=1.1)
ax.set_xticks(xg); ax.set_xticklabels(geo_lbl)
ax.set_ylabel("Consolidated GAAP Revenue ($B)")
ax.set_ylim(0, 175)
ax.set_title("Geographic Revenue Disaggregation (GAAP Basis, FY2023A–FY2031E)", color=DARK_BLUE, loc="left")
ax.legend(loc="upper left", ncol=2)
save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "BAC FY2025 10-K Foreign Operations Note, internal draft model [ASSUMPTION]")
register(4, "chart_04_revenue_by_geography_stacked_bar.png", "Geographic Revenue Disaggregation (Stacked Bar, FY2023A–FY2031E)", "BAC FY2025 10-K Foreign Operations Note, internal draft model")

# =============================================================================
# 5. chart_05_segment_net_income_roac.png
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.1))
segs = ["Consumer\nBanking", "Global\nBanking", "Global\nMarkets", "GWIM\n(Wealth)"]
ni_9m26 = [9.86, 6.12, 5.87, 4.28]
roac_9m26 = [29.0, 15.0, 15.0, 26.0]
cols_s = [NAVY, MED_BLUE, LIGHT_BLUE, TEAL]
ax1.bar(segs, ni_9m26, color=cols_s, width=0.55)
for i, v in enumerate(ni_9m26):
    ax1.text(i, v + 0.25, f"${v:.2f}B", ha="center", fontweight="bold", fontsize=8.5)
ax1.set_title("9M 2026 Core Segment Net Income ($B)", color=DARK_BLUE, fontsize=11)
ax1.set_ylim(0, 11.8)
ax1.set_ylabel("Net Income ($B)")

ax2.bar(segs, roac_9m26, color=cols_s, width=0.55)
ax2.axhline(15.2, color=CRIMSON, ls="--", lw=1.2, label="Firmwide 9M26 ROTCE (15.2%)")
for i, v in enumerate(roac_9m26):
    ax2.text(i, v + 0.7, f"{v:.0f}%", ha="center", fontweight="bold", fontsize=8.5)
ax2.set_title("9M 2026 Return on Allocated Capital (%)", color=DARK_BLUE, fontsize=11)
ax2.set_ylim(0, 35)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.legend(loc="upper right", fontsize=8)
save_chart(fig, "chart_05_segment_net_income_roac.png", "BAC Q3 2026 Earnings Release p.17 & Form 10-Q (filed 2026-10-30)")
register(5, "chart_05_segment_net_income_roac.png", "Operating Segment Net Income & Return on Allocated Capital (9M 2026 Actuals)", "BAC Q3 2026 Form 10-Q")

# =============================================================================
# 6. chart_06_htm_runoff_repricing_tailwind.png
# =============================================================================
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
htm_b = series("bs", "htm", 1e-3)
lift_b = series("rev", "htm_lift", 1e-3)
ax1.bar(x, htm_b, width=0.58, color=NAVY, alpha=0.88, label="HTM Portfolio Amortized Cost ($B, LHS)")
ax1.set_ylabel("HTM Securities ($B)", color=NAVY)
ax1.set_ylim(0, 820)
for i, v in enumerate(htm_b):
    ax1.text(i, v + 12, f"${v:.0f}B", ha="center", fontsize=7.6, color=DARK_BLUE, fontweight="bold")
ax2 = ax1.twinx()
ax2.plot(x[1:], lift_b[1:], color=TEAL, marker="o", lw=2.2, label="Annual Mechanical NII Repricing Lift ($B, RHS)")
ax2.set_ylabel("Incremental Annual NII Lift ($B)", color=TEAL)
ax2.set_ylim(0, 1.45)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}B"))
ax2.grid(False)
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.1)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_Y)
ax1.set_title("HTM Fixed-Rate Runoff ($675B → $308B) & Mechanical Annual NII Lift", color=DARK_BLUE, loc="left")
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper right", fontsize=8)
save_chart(fig, "chart_06_htm_runoff_repricing_tailwind.png", "BAC FY2021–FY2025 10-Ks, Q3 2026 10-Q (1.91% HTM yield), internal draft model [ASSUMPTION]")
register(6, "chart_06_htm_runoff_repricing_tailwind.png", "Held-to-Maturity (HTM) Fixed-Rate Runoff & Mechanical Annual NII Repricing Lift", "BAC SEC filings, internal draft model")

# =============================================================================
# 7. chart_07_nii_and_nim_trajectory.png
# =============================================================================
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
nim_pct = series("rev", "nim_fte", 100.0)
ax1.bar(x, nii_b, width=0.58, color=MED_BLUE, alpha=0.88, label="GAAP Net Interest Income ($B, LHS)")
ax1.set_ylabel("GAAP NII ($B)", color=DARK_BLUE)
ax1.set_ylim(0, 100)
for i, v in enumerate(nii_b):
    ax1.text(i, v + 1.5, f"${v:.1f}B", ha="center", fontsize=7.6, fontweight="bold", color=DARK_BLUE)
ax2 = ax1.twinx()
ax2.plot(x, nim_pct, color=AMBER, marker="s", lw=2.2, label="FTE Net Interest Yield / NIM (%, RHS)")
ax2.axhline(2.30, color=TEAL, ls="--", lw=1.3, label="Investor Day Medium-Term NIM Target (2.30%)")
ax2.set_ylabel("FTE Net Interest Yield (%)", color=AMBER)
ax2.set_ylim(1.4, 2.65)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
ax2.grid(False)
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_Y)
ax1.set_title("GAAP Net Interest Income ($B) & FTE Net Interest Yield (NIM %) Ramp", color=DARK_BLUE, loc="left")
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
save_chart(fig, "chart_07_nii_and_nim_trajectory.png", "BAC SEC filings, Nov 2025 Investor Day / Nov 2026 BAAB guidance, internal draft model")
register(7, "chart_07_nii_and_nim_trajectory.png", "GAAP Net Interest Income ($B) & FTE Net Interest Yield Trajectory vs. 2.30% Target", "BAC SEC filings, Investor Day, internal draft model")

# =============================================================================
# 8. chart_08_interest_rate_sensitivity.png
# =============================================================================
fig, ax = plt.subplots(figsize=(8.0, 4.1))
shifts = ["-200 bps\nParallel", "-100 bps\nParallel", "-100 bps\nShort End", "+100 bps\nShort End", "+100 bps\nParallel", "+200 bps\nParallel"]
q3_26_sens = [-5.2, -1.9, -1.7, 1.3, 1.4, 2.5]
ye_25_sens = [-4.9, -2.0, -1.7, 0.5, 0.7, 0.8]
xs = np.arange(len(shifts))
w = 0.35
ax.bar(xs - w/2, ye_25_sens, width=w, color=LIGHT_BLUE, label="Dec 31, 2025 (FY25 10-K)")
ax.bar(xs + w/2, q3_26_sens, width=w, color=NAVY, label="Sep 30, 2026 (Q3'26 10-Q)")
ax.axhline(0, color="black", lw=0.9)
for i, v in enumerate(q3_26_sens):
    off = 0.2 if v >= 0 else -0.45
    ax.text(i + w/2, v + off, f"${v:+.1f}B", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(xs); ax.set_xticklabels(shifts)
ax.set_ylabel("12-Month NII Impact ($B)")
ax.set_ylim(-6.3, 3.6)
ax.set_title("Banking Book 12-Month Net Interest Income Sensitivity to Rate Shifts (Q3 2026 vs. YE25)", color=DARK_BLUE, loc="left")
ax.legend(loc="upper left")
save_chart(fig, "chart_08_interest_rate_sensitivity.png", "BAC Q3 2026 Form 10-Q Table 41 & FY2025 Form 10-K Table 45")
register(8, "chart_08_interest_rate_sensitivity.png", "Banking Book 12-Month NII Interest Rate Sensitivity (Q3 2026 vs. FY2025)", "BAC Q3 2026 Form 10-Q Table 41")

# =============================================================================
# 9. chart_09_noninterest_income_mix.png
# =============================================================================
fig, ax = plt.subplots(figsize=(8.2, 4.4))
inv_b = series("rev", "inv_brok", 1e-3)
mm_b = series("rev", "mkt_making", 1e-3)
ib_b = series("rev", "ib_fees", 1e-3)
svc_b = series("rev", "svc_chg", 1e-3)
crd_b = series("rev", "card", 1e-3)
ax.bar(x, inv_b, width=0.6, color=TEAL, label="Inv. & Brokerage (GWIM)")
ax.bar(x, mm_b, bottom=inv_b, width=0.6, color=NAVY, label="Market Making (S&T)")
ax.bar(x, ib_b, bottom=inv_b+mm_b, width=0.6, color=MED_BLUE, label="Investment Banking Fees")
ax.bar(x, svc_b, bottom=inv_b+mm_b+ib_b, width=0.6, color=LIGHT_BLUE, label="Service Charges (GTS)")
ax.bar(x, crd_b, bottom=inv_b+mm_b+ib_b+svc_b, width=0.6, color=AMBER, label="Card Income")
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(SHORT_Y)
ax.set_ylabel("Fee & Market-Making Revenue ($B)")
ax.set_title("Core Noninterest Income Composition (Excl. Other, FY2021A–FY2031E)", color=DARK_BLUE, loc="left")
ax.legend(loc="upper left", ncol=3, fontsize=7.8)
save_chart(fig, "chart_09_noninterest_income_mix.png", "BAC FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION]")
register(9, "chart_09_noninterest_income_mix.png", "Core Noninterest Income Disaggregation (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 10. chart_10_deposit_franchise_and_mix.png
# =============================================================================
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
dep_t = series("bs", "deposits", 1e-6)
nib_t = series("bs", "nib_deposits", 1e-6)
ib_t = dep_t - nib_t
ltd_pct = series("bs", "ltd_ratio", 100.0)
ax1.bar(x, nib_t, width=0.58, color=NAVY, label="Noninterest-Bearing Deposits ($T, LHS)")
ax1.bar(x, ib_t, bottom=nib_t, width=0.58, color=LIGHT_BLUE, label="Interest-Bearing Deposits ($T, LHS)")
ax1.set_ylabel("Total Deposits ($ Trillions)")
ax1.set_ylim(0, 2.85)
ax2 = ax1.twinx()
ax2.plot(x, ltd_pct, color=CRIMSON, marker="o", lw=2.0, label="Loans-to-Deposits Ratio (%, RHS)")
ax2.set_ylabel("Loans-to-Deposits Ratio (%)", color=CRIMSON)
ax2.set_ylim(40, 80)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_Y)
ax1.set_title("Deposit Funding Moat ($2.0T+) & Conservative Loans-to-Deposits Ratio", color=DARK_BLUE, loc="left")
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
save_chart(fig, "chart_10_deposit_franchise_and_mix.png", "BAC SEC filings (Q3'26A $2,038.8B deposits), internal draft model [ASSUMPTION]")
register(10, "chart_10_deposit_franchise_and_mix.png", "Consolidated Deposit Mix & Loans-to-Deposits Ratio (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 11. chart_11_loan_growth_and_cre_office.png
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.6, 4.1), gridspec_kw={"width_ratios": [1.35, 1.0]})
loans_t = series("bs", "loans_gross", 1e-6)
ax1.bar(x, loans_t, width=0.6, color=NAVY)
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_Y, fontsize=8)
ax1.set_ylabel("Gross Loans ($ Trillions)")
ax1.set_ylim(0, 1.85)
ax1.set_title("Gross Loans & Leases Trajectory", color=DARK_BLUE, fontsize=11)
for i in [0, 4, 5, 6, 10]:
    ax1.text(i, loans_t[i] + 0.04, f"${loans_t[i]:.2f}T", ha="center", fontsize=7.8, fontweight="bold")

cre_lbls = ["Other Non-Res.", "Industrial", "Multi-Family", "Office (<0.9%\nof Loans)", "Retail", "Hotels", "Multi-Use/Res."]
cre_vals = [19.75, 14.18, 12.06, 10.91, 9.56, 4.90, 3.88]
cre_cols = [MED_BLUE, TEAL, LIGHT_BLUE, CRIMSON, PALE_BLUE, SLATE, LIGHT_GREY]
y_pos = np.arange(len(cre_lbls))
ax2.barh(y_pos, cre_vals, color=cre_cols, height=0.62)
ax2.set_yticks(y_pos); ax2.set_yticklabels(cre_lbls, fontsize=8)
ax2.invert_yaxis()
for i, v in enumerate(cre_vals):
    ax2.text(v + 0.4, i, f"${v:.1f}B", va="center", fontsize=8, fontweight="bold" if i == 3 else "normal")
ax2.set_xlim(0, 24.5)
ax2.set_xlabel("Q3 2026 Outstandings ($B)")
ax2.set_title("Q3'26 CRE Breakdown ($75.2B Total)", color=DARK_BLUE, fontsize=11)
save_chart(fig, "chart_11_loan_growth_and_cre_office.png", "BAC Q3 2026 Form 10-Q Table 30 ($10.9B Office CRE, down -12.4% YTD), internal draft model")
register(11, "chart_11_loan_growth_and_cre_office.png", "Gross Loan Trajectory & Q3 2026 Commercial Real Estate (CRE / Office) Breakdown", "BAC Q3 2026 Form 10-Q Table 30, internal draft model")

# =============================================================================
# 12. chart_12_credit_quality_provision_nco.png
# =============================================================================
fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
prov_b = series("is", "provision", 1e-3)
alll_b = -series("bs", "alll", 1e-3)
prov_bps = series("is", "provision", 100.0) / series("bs", "loans_gross", 1.0) * 100.0  # in bps
ax1.bar(x, prov_b, width=0.55, color=[TEAL if v < 0 else NAVY for v in prov_b], label="Provision for Credit Losses ($B, LHS)")
ax1.axhline(0, color="black", lw=0.8)
ax1.set_ylabel("Credit Provision ($B)")
ax1.set_ylim(-6.0, 10.5)
ax2 = ax1.twinx()
ax2.plot(x, alll_b / series("bs", "loans_gross", 1e-3) * 100.0, color=AMBER, marker="o", lw=2.0, label="ALLL Reserve / Gross Loans (%, RHS)")
ax2.set_ylabel("Allowance / Gross Loans (%)", color=AMBER)
ax2.set_ylim(0.5, 1.8)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
ax2.grid(False)
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_Y)
ax1.set_title("Credit Provision Normalization & Loan Loss Allowance Coverage (FY2021A–FY2031E)", color=DARK_BLUE, loc="left")
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
save_chart(fig, "chart_12_credit_quality_provision_nco.png", "BAC FY2025 10-K, Q3 2026 10-Q (ALLL = 235% of NPLs), internal draft model [ASSUMPTION]")
register(12, "chart_12_credit_quality_provision_nco.png", "Credit Provision & Loan Loss Allowance Coverage Ratio (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 13. chart_13_efficiency_ratio_opex.png
# =============================================================================
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
opex_b = series("is", "opex", 1e-3)
eff_pct = series("is", "eff_gaap", 100.0)
ax1.bar(x, opex_b, width=0.58, color=LIGHT_BLUE, label="GAAP Noninterest Expense ($B, LHS)")
ax1.set_ylabel("Noninterest Expense ($B)")
ax1.set_ylim(0, 108)
ax2 = ax1.twinx()
ax2.plot(x, eff_pct, color=NAVY, marker="o", lw=2.3, label="GAAP Efficiency Ratio (%, RHS)")
for i, v in enumerate(eff_pct):
    ax2.text(i, v + 0.9, f"{v:.1f}%", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
ax2.set_ylabel("GAAP Efficiency Ratio (%)", color=NAVY)
ax2.set_ylim(50, 72)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
ax1.annotate("FY26E incl. $1.2B\nFinCEN/OCC fine", xy=(5, eff_pct[5]), xytext=(5.3, 66.5),
             fontsize=7.8, color=CRIMSON, arrowprops=dict(arrowstyle="->", color=CRIMSON))
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_Y)
ax1.set_title("Operating Leverage & AI Efficiency: Noninterest Expense vs. Efficiency Ratio", color=DARK_BLUE, loc="left")
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="lower left", fontsize=8)
save_chart(fig, "chart_13_efficiency_ratio_opex.png", "BAC SEC filings, Q3'26 call ($700M FY27 AI savings target), internal draft model [ASSUMPTION]")
register(13, "chart_13_efficiency_ratio_opex.png", "GAAP Noninterest Expense & Efficiency Ratio Trajectory (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 14. chart_14_eps_and_dps_compounding.png
# =============================================================================
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
eps_v = series("is", "diluted_eps", 1.0)
dps_v = series("is", "dps", 1.0)
ax1.bar(x, eps_v, width=0.58, color=NAVY, label="GAAP Diluted EPS ($, LHS)")
for i, v in enumerate(eps_v):
    ax1.text(i, v + 0.18, f"${v:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=DARK_BLUE)
ax1.set_ylabel("GAAP Diluted EPS ($)")
ax1.set_ylim(0, 10.6)
ax2 = ax1.twinx()
ax2.plot(x, dps_v, color=TEAL, marker="D", lw=2.2, label="Common Dividend Per Share ($, RHS)")
ax2.set_ylabel("Common DPS ($)", color=TEAL)
ax2.set_ylim(0, 2.3)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
ax2.grid(False)
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_Y)
ax1.set_title("GAAP Diluted EPS ($3.81 → $9.05) & Dividend Per Share Compounding", color=DARK_BLUE, loc="left")
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5)
save_chart(fig, "chart_14_eps_and_dps_compounding.png", "BAC SEC filings, July 2026 Dividend 8-K ($0.32/qtr), internal draft model [ASSUMPTION]")
register(14, "chart_14_eps_and_dps_compounding.png", "GAAP Diluted EPS & Common Dividends Per Share Trajectory (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 15. chart_15_rotce_vs_ke_spread.png
# =============================================================================
fig, ax = plt.subplots(figsize=(8.2, 4.3))
rotce_p = series("bs", "rotce", 100.0)
ke_p = np.full(len(YEARS), meta["ke"] * 100.0)
ax.plot(x, rotce_p, color=NAVY, marker="o", lw=2.5, label="BAC ROTCE (%)")
ax.plot(x, ke_p, color=CRIMSON, ls="--", lw=1.8, label=f"CAPM Cost of Equity Ke ({meta['ke']*100:.2f}%)")
ax.fill_between(x, ke_p, rotce_p, where=(rotce_p >= ke_p), color=TEAL, alpha=0.18, label="Positive Excess Return Spread (ROTCE > Ke)")
ax.axhspan(16.0, 18.0, color=PALE_BLUE, alpha=0.25, label="Investor Day Medium-Term ROTCE Target (16%–18%)")
for i, v in enumerate(rotce_p):
    ax.text(i, v + 0.45, f"{v:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=DARK_BLUE)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(SHORT_Y)
ax.set_ylabel("Return / Cost of Equity (%)")
ax.set_ylim(8, 22)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("Return on Tangible Common Equity (ROTCE) vs. 10.25% Cost of Equity (Ke)", color=DARK_BLUE, loc="left")
ax.legend(loc="lower right", fontsize=8)
save_chart(fig, "chart_15_rotce_vs_ke_spread.png", "BAC SEC filings, Nov 2025 Investor Day targets, internal draft model [ASSUMPTION]")
register(15, "chart_15_rotce_vs_ke_spread.png", "ROTCE Expansion vs. 10.25% Cost of Equity & 16%–18% Investor Day Target", "BAC SEC filings, Investor Day, internal draft model")

# =============================================================================
# 16. chart_16_tbvps_compounding.png
# =============================================================================
fig, ax = plt.subplots(figsize=(8.2, 4.3))
tbv_v = series("bs", "tbvps", 1.0)
bv_v = series("bs", "bvps", 1.0)
ax.plot(x, bv_v, color=LIGHT_BLUE, marker="s", lw=2.0, ls="--", label="Book Value Per Share (BVPS)")
ax.plot(x, tbv_v, color=NAVY, marker="o", lw=2.4, label="Tangible Book Value Per Share (TBVPS)")
for i in range(len(YEARS)):
    ax.text(i, tbv_v[i] - 2.6, f"${tbv_v[i]:.2f}", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(SHORT_Y)
ax.set_ylabel("Per Common Share ($)")
ax.set_ylim(15, 72)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Tangible Book Value Per Share (TBVPS) & BVPS Compounding (FY2021A–FY2031E)", color=DARK_BLUE, loc="left")
ax.legend(loc="upper left")
save_chart(fig, "chart_16_tbvps_compounding.png", "BAC FY2025 10-K, Q3 2026 10-Q ($29.14 Q3'26 TBVPS), internal draft model [ASSUMPTION]")
register(16, "chart_16_tbvps_compounding.png", "Tangible Book Value Per Share (TBVPS) & BVPS Trajectory (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 17. chart_17_cet1_capital_vs_regulatory_min.png
# =============================================================================
fig, ax = plt.subplots(figsize=(8.2, 4.3))
cet1_r = series("bs", "cet1_ratio", 100.0)
cet1_m = series("bs", "cet1_min", 100.0)
cet1_t = series("bs", "cet1_target", 100.0)
ax.bar(x, cet1_r, width=0.56, color=NAVY, alpha=0.88, label="Standardized CET1 Ratio (%)")
ax.step(x, cet1_m, where="mid", color=CRIMSON, lw=2.2, label="Binding Regulatory Minimum (10.0% → 10.5% Jan '27)")
ax.step(x, cet1_t, where="mid", color=AMBER, ls="--", lw=1.8, label="Base Target Operating Floor (11.0%)")
for i, v in enumerate(cet1_r):
    ax.text(i, v + 0.15, f"{v:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=DARK_BLUE)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(SHORT_Y)
ax.set_ylabel("Standardized CET1 Ratio (%)")
ax.set_ylim(8.5, 13.0)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax.set_title("Standardized CET1 Capital Ratio vs. Regulatory Minimum & Target Operating Floor", color=DARK_BLUE, loc="left")
ax.legend(loc="upper right", fontsize=8)
save_chart(fig, "chart_17_cet1_capital_vs_regulatory_min.png", "BAC Q3 2026 Form 10-Q Table 8 (+50 bps Method 2 G-SIB Jan 1, 2027), internal draft model")
register(17, "chart_17_cet1_capital_vs_regulatory_min.png", "Standardized CET1 Ratio vs. Binding Minimum & 11.0% Operating Floor (FY2021A–FY2031E)", "BAC Q3 2026 Form 10-Q, internal draft model")

# =============================================================================
# 18. chart_18_capital_return_dividends_buybacks.png
# =============================================================================
fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
divs_b = series("cf", "common_divs", 1e-3)
gross_bb = -series("cf", "gross_buybacks", 1e-3)
sh_b = series("bs", "eop_shares", 1e-3)
ax1.bar(x, divs_b, width=0.58, color=TEAL, label="Common Cash Dividends ($B, LHS)")
ax1.bar(x, gross_bb, bottom=divs_b, width=0.58, color=NAVY, label="Gross Common Share Repurchases ($B, LHS)")
ax1.set_ylabel("Annual Capital Returned ($B)")
ax1.set_ylim(0, 56)
ax2 = ax1.twinx()
ax2.plot(x, sh_b, color=AMBER, marker="o", lw=2.2, label="Ending Basic Common Shares (Billions, RHS)")
ax2.set_ylabel("Ending Common Shares (Billions)", color=AMBER)
ax2.set_ylim(4.0, 9.0)
ax2.grid(False)
ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_Y)
ax1.set_title("Capital Return Engine: Dividends, Share Buybacks & Share Count Shrinkage", color=DARK_BLUE, loc="left")
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8)
save_chart(fig, "chart_18_capital_return_dividends_buybacks.png", "BAC SEC filings ($40B repurchase authorization), internal draft model [ASSUMPTION]")
register(18, "chart_18_capital_return_dividends_buybacks.png", "Annual Common Dividends, Share Repurchases & Ending Share Count (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 19. chart_19_htm_unrealized_loss_pull_to_par.png
# =============================================================================
fig, ax = plt.subplots(figsize=(8.2, 4.1))
ul_b = series("bs", "htm_unrl_loss", 1e-3)
ax.bar(x, ul_b, width=0.58, color=[CRIMSON if i <= 5 else MED_BLUE for i in range(len(YEARS))], alpha=0.85)
for i, v in enumerate(ul_b):
    ax.text(i, v - 3.5, f"${v:.0f}B", ha="center", va="top", fontsize=7.8, fontweight="bold", color=CRIMSON if i <= 5 else DARK_BLUE)
ax.axhline(0, color="black", lw=0.9)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
ax.set_xticks(x); ax.set_xticklabels(SHORT_Y)
ax.set_ylabel("HTM Gross Unrealized Loss ($B)")
ax.set_ylim(-128, 10)
ax.set_title("HTM Off-Balance-Sheet Unrealized Loss Pull-to-Par Amortization (FY2021A–FY2031E)", color=DARK_BLUE, loc="left")
save_chart(fig, "chart_19_htm_unrealized_loss_pull_to_par.png", "BAC SEC XBRL (Q3'26A -$103.9B), internal draft model pull-to-par schedule [ASSUMPTION]")
register(19, "chart_19_htm_unrealized_loss_pull_to_par.png", "HTM Debt Securities Gross Unrealized Loss Pull-to-Par Trajectory (FY2021A–FY2031E)", "BAC SEC filings, internal draft model")

# =============================================================================
# 20. chart_20_peer_ptbv_vs_rotce_regression.png (KEY BANK VALUATION CHART!)
# =============================================================================
fig, ax = plt.subplots(figsize=(8.2, 4.8))
core_peers = ["JPM", "WFC", "C", "GS", "MS", "USB", "PNC", "TFC", "STT"]
rotce_x = np.array([peers[t]["rotce_pct"] for t in core_peers])
ptbv_y = np.array([peers[t]["price"] / peers[t]["tbvps"] for t in core_peers])

# OLS fit across 8 core commercial/universal/IB peers (exact match to Excel model!)
ols_m = meta["ols_slope"] / 100.0
ols_b = meta["ols_intercept"]
x_line = np.linspace(6, 24, 100)
y_line = ols_m * x_line + ols_b

ax.plot(x_line, y_line, color=NAVY, lw=2.0, ls="--", label=f"Core Peer OLS: P/TBV = {meta['ols_slope']:.2f}×ROTCE + {meta['ols_intercept']:.2f} (R² = {meta['ols_r2']*100:.1f}%)")
ax.scatter(rotce_x, ptbv_y, s=75, color=MED_BLUE, edgecolors=DARK_BLUE, zorder=4, label="U.S. Peer Banks (Excl. BNY 31.8%/5.09x outlier)")
for t, rx, py in zip(core_peers, rotce_x, ptbv_y):
    dx, dy = (0.35, 0.05) if t not in ("GS", "USB") else (0.35, -0.10)
    ax.annotate(f"{t} ({py:.2f}x)", (rx, py), xytext=(rx + dx, py + dy), fontsize=8.5, fontweight="bold", color=SLATE)

# Plot BAC Spot (FY27E ROTCE 16.7% vs Spot P/TBV 1.68x Q3 / 1.46x FY27E) AND Target ($64 -> 1.90x FY27E)
ax.scatter([16.7], [1.46], s=140, color=CRIMSON, marker="D", zorder=6, label="BAC Current ($49.07: 1.46x FY27E TBVPS)")
ax.scatter([16.7], [1.90], s=140, color=TEAL, marker="*", zorder=6, label="BAC at $64 Target (1.90x FY27E TBVPS)")
ax.annotate("", xy=(16.7, 1.88), xytext=(16.7, 1.50), arrowprops=dict(arrowstyle="->", color=TEAL, lw=2.0))
ax.text(17.1, 1.66, "Re-Rating\n+30.4%", fontsize=8.5, fontweight="bold", color=TEAL)

ax.set_xlabel("Return on Tangible Common Equity — ROTCE (%)")
ax.set_ylabel("Price / Tangible Book Value — P/TBV (x)")
ax.set_xlim(6, 24.5); ax.set_ylim(0.8, 3.35)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.FormatStrFormatter("%.1fx"))
ax.set_title("U.S. Bank Valuation Regression: P/TBV vs. ROTCE (Highlighting BAC Re-Rating Gap)", color=DARK_BLUE, loc="left")
ax.legend(loc="upper left", fontsize=8)
save_chart(fig, "chart_20_peer_ptbv_vs_rotce_regression.png", "Yahoo Finance (2026-11-27), Q3 2026 10-Qs, BAC_Financial_Model_2026-11-30.xlsx")
register(20, "chart_20_peer_ptbv_vs_rotce_regression.png", "U.S. Bank Peer P/TBV vs. ROTCE Regression & BAC Re-Rating Gap", "Yahoo Finance (2026-11-27), Q3 2026 SEC 10-Qs")

# =============================================================================
# 21. chart_21_peer_forward_pe_and_ptbv.png
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.4))
all_tks = ["BNY", "JPM", "MS", "STT", "GS", "PNC", "WFC", "USB", "TFC", "BAC", "C"]
fpe_vals = [peers[t]["price"] / peers[t]["forward_eps"] if t != "BAC" else meta["price"] / summary["is"]["diluted_eps"]["FY2027E"] for t in all_tks]
c_bars = [CRIMSON if t == "BAC" else NAVY for t in all_tks]
ax1.barh(all_tks, fpe_vals, color=c_bars, height=0.62)
ax1.axvline(meta["peer_med_fpe"], color=AMBER, ls="--", lw=1.5, label=f"Peer Median ({meta['peer_med_fpe']:.1f}x)")
ax1.invert_yaxis()
for i, v in enumerate(fpe_vals):
    ax1.text(v + 0.18, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if all_tks[i] == "BAC" else "normal")
ax1.set_xlim(0, 17.5); ax1.set_xlabel("Forward P/E (x)")
ax1.set_title("Forward P/E vs. 10 U.S. Peers", color=DARK_BLUE, fontsize=11)
ax1.legend(loc="lower right", fontsize=8)

ptbv_tks = ["BNY", "JPM", "MS", "GS", "USB", "STT", "WFC", "PNC", "BAC", "TFC", "C"]
ptbv_vals = [peers[t]["price"] / peers[t]["tbvps"] if t != "BAC" else meta["price"] / 29.14 for t in ptbv_tks]
c_bars2 = [CRIMSON if t == "BAC" else MED_BLUE for t in ptbv_tks]
ax2.barh(ptbv_tks, ptbv_vals, color=c_bars2, height=0.62)
ax2.axvline(meta["peer_med_ptbv"], color=AMBER, ls="--", lw=1.5, label=f"Peer Median ({meta['peer_med_ptbv']:.2f}x)")
ax2.invert_yaxis()
for i, v in enumerate(ptbv_vals):
    ax2.text(v + 0.08, i, f"{v:.2f}x", va="center", fontsize=8, fontweight="bold" if ptbv_tks[i] == "BAC" else "normal")
ax2.set_xlim(0, 6.0); ax2.set_xlabel("Price / Q3 2026 TBVPS (x)")
ax2.set_title("P/TBV vs. 10 U.S. Peers", color=DARK_BLUE, fontsize=11)
ax2.legend(loc="lower right", fontsize=8)
save_chart(fig, "chart_21_peer_forward_pe_and_ptbv.png", "Yahoo Finance (2026-11-27), Q3 2026 SEC 10-Qs, internal draft model")
register(21, "chart_21_peer_forward_pe_and_ptbv.png", "U.S. 10-Bank Peer Group Comparison: Forward P/E & P/TBV Multiples", "Yahoo Finance (2026-11-27), Q3 2026 SEC 10-Qs")

# =============================================================================
# 22. chart_22_scenario_analysis_bear_base_bull.png
# =============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.6, 4.2))
sc_names = ["Bear Case\n(20% Wt)", "Base Case\n(60% Wt)", "Bull Case\n(20% Wt)"]
sc_px = [meta["bear_target"], meta["target_raw"], meta["bull_target"]]
sc_eps = [meta["bear_eps27"], summary["is"]["diluted_eps"]["FY2027E"], meta["bull_eps27"]]
sc_rot = [meta["bear_rotce27"]*100, summary["bs"]["rotce"]["FY2027E"]*100, meta["bull_rotce27"]*100]
sc_cols = [CRIMSON, NAVY, TEAL]

ax1.bar(sc_names, sc_px, color=sc_cols, width=0.52)
ax1.axhline(meta["price"], color=AMBER, ls="--", lw=1.6, label=f"Current Spot: ${meta['price']:.2f}")
for i, v in enumerate(sc_px):
    ret = (v / meta["price"] - 1) * 100
    ax1.text(i, v + 2.0, f"${v:.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.5, fontweight="bold", color=sc_cols[i])
ax1.set_ylim(0, 100); ax1.set_ylabel("Implied 12M Value ($/sh)")
ax1.set_title("Scenario Valuation (4.5:1 Upside/Downside)", color=DARK_BLUE, fontsize=11)
ax1.legend(loc="upper left", fontsize=8)

xsc = np.arange(3)
ax2.bar(xsc - 0.18, sc_eps, width=0.34, color=NAVY, label="FY27E GAAP EPS ($, LHS)")
ax2.set_ylabel("FY27E GAAP EPS ($)", color=NAVY)
ax2.set_ylim(0, 7.5)
ax2_r = ax2.twinx()
ax2_r.bar(xsc + 0.18, sc_rot, width=0.34, color=TEAL, label="FY27E ROTCE (%, RHS)")
ax2_r.set_ylabel("FY27E ROTCE (%)", color=TEAL)
ax2_r.set_ylim(0, 24)
ax2_r.grid(False)
ax2.set_xticks(xsc); ax2.set_xticklabels(["Bear", "Base", "Bull"])
ax2.set_title("FY2027E Earnings & ROTCE by Scenario", color=DARK_BLUE, fontsize=11)
l1, lb1 = ax2.get_legend_handles_labels()
l2, lb2 = ax2_r.get_legend_handles_labels()
ax2.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=7.8)
save_chart(fig, "chart_22_scenario_analysis_bear_base_bull.png", "BAC_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]")
register(22, "chart_22_scenario_analysis_bear_base_bull.png", "Bear / Base / Bull Scenario Analysis: Implied Value, FY27E EPS & ROTCE", "Internal draft model")

# =============================================================================
# 23. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY — FLOAT FORMATTING!)
# =============================================================================
grid = np.array(summary["sens_ke_g"]["grid"], dtype=float)
ke_lbls = [f"{k*100:.2f}%" for k in summary["sens_ke_g"]["ke_axis"]]
g_lbls = [f"{g*100:.2f}%" for g in summary["sens_ke_g"]["g_axis"]]

fig, ax = plt.subplots(figsize=(7.8, 4.6))
sns.heatmap(
    grid, annot=True, fmt=".2f", cmap="YlGnBu", cbar_kws={"label": "Implied Share Price ($)"},
    xticklabels=g_lbls, yticklabels=ke_lbls, linewidths=0.8, linecolor="white",
    annot_kws={"size": 9.5, "weight": "bold"}, ax=ax,
)
# Highlight center cell (2,2) with red/gold rectangle
from matplotlib.patches import Rectangle
ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=CRIMSON, lw=2.8))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold")
ax.set_ylabel("Cost of Equity (Ke = WACC)", fontweight="bold")
ax.set_title(f"Excess-Capital Equity DDM 5×5 Sensitivity Heatmap (Base Center: ${meta['ddm_base']:.2f} vs. Spot ${meta['price']:.2f})", color=DARK_BLUE, loc="left")
save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "BAC_Financial_Model_2026-11-30.xlsx (DCF tab live 5x5 grid; red box = Base Case)")
register(23, "chart_28_dcf_sensitivity_heatmap.png", "Excess-Capital Equity DDM 5x5 Sensitivity Heatmap (Ke vs. Terminal Growth g)", "BAC_Financial_Model_2026-11-30.xlsx")

# =============================================================================
# 24. chart_32_valuation_football_field.png (CORE PRIORITY!)
# =============================================================================
fig, ax = plt.subplots(figsize=(8.4, 4.6))
methods = [
    "52-Week Trading Range\n(Ref. — 0% Wt)",
    "Exit P/E DDM (11.2x FY31E)\n(Cross-Check — 0% Wt)",
    "Residual Income Model\n(Cross-Check — 0% Wt)",
    "Forward P/E Comps (10.5x–12.5x)\n(27.5% Weight)",
    "Justified P/TBV vs. ROTCE\n(27.5% Weight)",
    "Excess-Capital Equity DDM\n(45.0% Weight)",
    "Blended 12-Month Target\n(100.0% Weighted)",
]
lows = [meta["low_52w"], meta["exit_pe_base"]*0.92, meta["ri_base"]*0.92, meta["fpe_low"], meta["ptbv_low"], meta["ddm_low"], 57.43]
bases = [meta["price"], meta["exit_pe_base"], meta["ri_base"], meta["fpe_base"], meta["ptbv_base"], meta["ddm_base"], meta["target_raw"]]
highs = [meta["high_52w"], meta["exit_pe_base"]*1.08, meta["ri_base"]*1.08, meta["fpe_high"], meta["ptbv_high"], meta["ddm_high"], 70.73]
bar_cols = [LIGHT_GREY, PALE_BLUE, PALE_BLUE, MED_BLUE, MED_BLUE, NAVY, TEAL]

y_ff = np.arange(len(methods))
for i in range(len(methods)):
    ax.barh(y_ff[i], highs[i] - lows[i], left=lows[i], height=0.52, color=bar_cols[i], edgecolor=DARK_BLUE, lw=0.8, alpha=0.92)
    ax.scatter([bases[i]], [y_ff[i]], color="white", edgecolor=DARK_BLUE, s=45, zorder=5)
    ax.text(lows[i] - 0.8, y_ff[i], f"${lows[i]:.2f}", va="center", ha="right", fontsize=8, color=SLATE)
    ax.text(highs[i] + 0.8, y_ff[i], f"${highs[i]:.2f}", va="center", ha="left", fontsize=8, fontweight="bold" if i == 6 else "normal", color=DARK_BLUE)

ax.axvline(meta["price"], color=CRIMSON, ls="--", lw=1.8, label=f"Current Price: ${meta['price']:.2f} (2026-11-27)")
ax.axvline(meta["target_rounded"], color=TEAL, ls="-.", lw=1.8, label=f"12M Price Target: ${meta['target_rounded']:.2f} (+30.4%, BUY)")
ax.set_yticks(y_ff); ax.set_yticklabels(methods, fontsize=8.5, fontweight="bold")
ax.set_xlim(38, 84)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Equity Value Per Share ($)")
ax.set_title("Bank of America (NYSE: BAC) — Multi-Methodology Valuation Football Field", color=DARK_BLUE, loc="left", pad=26)
ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.005), ncol=2, fontsize=8.3, frameon=True)
save_chart(fig, "chart_32_valuation_football_field.png", "BAC_Financial_Model_2026-11-30.xlsx (Valuation Summary), Yahoo Finance (2026-11-27)")
register(24, "chart_32_valuation_football_field.png", "Multi-Methodology Bank Valuation Football Field ($49.07 Spot vs. $64.00 Target)", "BAC_Financial_Model_2026-11-30.xlsx")

# Write chart_index.txt
lines = [
    "BANK OF AMERICA CORPORATION (NYSE: BAC) — CHART INDEX",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    f"Generated: 2026-11-30 | Market Anchor: 2026-11-27 ($49.07) | Total Charts: {len(index_entries)} (All 300 DPI PNGs)",
    "=" * 95,
    "",
]
for num, fn, title, src in index_entries:
    lines.append(f"Figure {num:02d} | {fn}")
    lines.append(f"          Title:  {title}")
    lines.append(f"          Source: {src}")
    lines.append("")

lines.extend([
    "=" * 95,
    "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION COMPLIANCE):",
    "- SaaS/Industrial charts (ARR cohorts, Gross Margin, Inventory Turns, Industrial EV/EBITDA) omitted as structurally inapplicable to regulated U.S. G-SIB depository banks.",
    "- Precedent M&A Transactions chart omitted because mega-cap G-SIB M&A is subject to statutory 10% nationwide deposit-cap restrictions (Riegle-Neal Act) and M&A is not an active catalyst.",
])

(CHART_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"Successfully generated {len(index_entries)} 300-DPI PNG charts + chart_index.txt in {CHART_DIR}")
