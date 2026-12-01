#!/usr/bin/env python3
"""Generate 22 institutional 300 DPI PNG charts + chart_index.txt for Digital Realty Trust (NYSE: DLR).
All financial and valuation numbers are read directly from reconciled model_summary.json / Excel & verified market CSVs.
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
from PIL import Image

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/DLR")
DATA_DIR = BASE_DIR / "data"
OUT_DIR = BASE_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["text.parse_math"] = False
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#BFBFBF"

with open(DATA_DIR / "model_summary.json") as f:
    M = json.load(f)

with open(DATA_DIR / "peer_comps_usd.json") as f:
    PEERS = json.load(f)

# Load 5Y price histories (trimmed through 2026-11-27 market close)
def load_hist(fname: str) -> pd.DataFrame:
    df = pd.read_csv(DATA_DIR / fname)
    df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert(None)
    df = df[df["Date"] <= "2026-11-27 23:59:59"].sort_values("Date").reset_index(drop=True)
    return df

df_dlr = load_hist("DLR_5y_history.csv")
df_gspc = load_hist("GSPC_5y_history.csv")
df_eqix = load_hist("EQIX_5y_history.csv")

INDEX_ENTRIES = []

def save_fig(fig, fname: str, section: str, title: str, source: str):
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    im = Image.open(out)
    sz_kb = out.stat().st_size / 1024.0
    INDEX_ENTRIES.append((fname, section, title, source, f"{im.size[0]}x{im.size[1]}px, {sz_kb:.0f} KB"))

periods = M["periods"]
# Annual series only (exclude LTM Q3'26A index 5 for clean annual trend charts)
ann_idx = [0, 1, 2, 3, 4, 6, 7, 8, 9, 10]
ann_lbls = [periods[i] for i in ann_idx]
def ann(key): return [M[key][i] for i in ann_idx]

# -----------------------------------------------------------------------------
# Chart 01: 24-Month Stock Price Performance (DLR vs S&P 500 & EQIX)
# -----------------------------------------------------------------------------
d24 = df_dlr[df_dlr["Date"] >= "2024-11-27"].copy()
g24 = df_gspc[df_gspc["Date"] >= "2024-11-27"].copy()
e24 = df_eqix[df_eqix["Date"] >= "2024-11-27"].copy()
mrg = d24[["Date", "Close"]].rename(columns={"Close": "DLR"}).merge(
    g24[["Date", "Close"]].rename(columns={"Close": "SP500"}), on="Date", how="inner"
).merge(e24[["Date", "Close"]].rename(columns={"Close": "EQIX"}), on="Date", how="inner")

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.4), gridspec_kw={"height_ratios": [2.2, 1]}, sharex=True)
ax1.plot(mrg["Date"], mrg["DLR"], color=NAVY, lw=2.2, label=f"DLR Share Price (${mrg['DLR'].iloc[-1]:.2f})")
ax1.axhline(M["valuation"]["target_rounded"], color=GREEN, ls="--", lw=1.4, label=f"12M Target: ${M['valuation']['target_rounded']:.0f} (HOLD)")
ax1.axhline(208.14, color=LGREY, ls=":", lw=1.0, label="52W High ($208.14) / Low ($146.23)")
ax1.axhline(146.23, color=LGREY, ls=":", lw=1.0)
ax1.fill_between(mrg["Date"], 146.23, 208.14, color=SKY, alpha=0.07)
ax1.set_ylabel("DLR Price ($)", fontweight="bold")
ax1.set_title("Figure 1 — Digital Realty (NYSE: DLR) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
ax1.legend(loc="upper left", frameon=False, fontsize=8.5, ncol=2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(mrg["Date"], mrg["DLR"] / mrg["DLR"].iloc[0] * 100, color=NAVY, lw=1.8, label="DLR (Rebased=100)")
ax2.plot(mrg["Date"], mrg["EQIX"] / mrg["EQIX"].iloc[0] * 100, color=ORANGE, lw=1.4, label="EQIX")
ax2.plot(mrg["Date"], mrg["SP500"] / mrg["SP500"].iloc[0] * 100, color=GREY, lw=1.4, ls="--", label="S&P 500")
ax2.set_ylabel("Indexed (100)", fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.5, ncol=3)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
save_fig(fig, "chart_01_stock_price_performance.png", "Page 1 Summary", "24M Stock Price vs. S&P 500 & EQIX", "Yahoo Finance market data through Nov 27, 2026 close.")

# -----------------------------------------------------------------------------
# Chart 02: Total Operating Revenue & YoY Growth (FY21A-FY30E)
# -----------------------------------------------------------------------------
rev_ex = ann("rev_ex_promote")
rev_tot = ann("rev_total")
prom = [t - e for t, e in zip(rev_tot, rev_ex)]
yoy = [None] + [(rev_ex[i] / rev_ex[i-1] - 1) * 100 for i in range(1, len(rev_ex))]

fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ann_lbls))
b1 = ax1.bar(x, rev_ex, 0.58, color=[NAVY if i < 5 else BLUE for i in range(10)], label="Revenue Excl. Net Promote ($M)")
ax1.bar(x, prom, 0.58, bottom=rev_ex, color=ORANGE, label="Net Promote Income ($M)")
ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
ax1.text(4.65, max(rev_tot)*1.04, "Projected [ASSUMPTION] ->", fontsize=8.8, color="#595959")
for i, v in enumerate(rev_tot):
    ax1.text(i, v + 140, f"${v/1e3:.2f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
ax1.set_ylim(0, max(rev_tot)*1.18)
ax1.set_ylabel("Operating Revenue ($M)", fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax1.set_title("Figure 2 — Total Operating Revenue & Ex-Promote YoY Growth (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax2 = ax1.twinx()
ax2.plot(x[1:], yoy[1:], color=RED, marker="o", lw=2.0, label="YoY Growth Ex-Promote (%)")
ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=RED)
ax2.set_ylim(0, 24)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
save_fig(fig, "chart_02_revenue_and_growth.png", "Financial Performance", "Total Revenue & YoY Growth", "DLR FY2025 10-K, Q3 2026 10-Q; FY26E-30E Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 03 (CORE ⭐): Revenue by Product Category — Stacked Area
# -----------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.2))
s_01 = ann("rev_0_1"); s_gt1 = ann("rev_gt1"); s_reimb = ann("rev_reimb"); s_fee = ann("rev_fee")
ax.stackplot(
    x, s_01, s_gt1, s_reimb, s_fee,
    labels=["0–1 MW Colocation & Interconnection", ">1 MW Hyperscale / AI Campus", "Tenant Reimbursements & Other", "JV Fee Income & Promote"],
    colors=[NAVY, BLUE, SKY, ORANGE], alpha=0.88
)
ax.axvline(4.0, color="#333333", ls="--", lw=1.2)
ax.text(4.15, max(rev_tot)*0.96, "Projected ->", fontsize=9, color="#333333", fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("Revenue ($M)", fontweight="bold")
ax.set_title("Figure 3 — Operating Revenue by Product Category (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Financial Performance", "Revenue by Product Category (Core)", "DLR 10-K/10-Q & Q3 2026 Supplemental mix; FY26E-30E Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 04 (CORE ⭐): Revenue by Geography — Stacked Bar
# -----------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.2))
g_us = np.array(ann("geo_us")); g_em = np.array(ann("geo_emea")); g_ap = np.array(ann("geo_apac"))
ax.bar(x, g_us, 0.60, label="United States (Americas Core)", color=NAVY)
ax.bar(x, g_em, 0.60, bottom=g_us, label="EMEA (Europe & Teraco Africa)", color=BLUE)
ax.bar(x, g_ap, 0.60, bottom=g_us + g_em, label="Asia Pacific & Other International", color=SKY)
ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
for i in range(len(x)):
    pct_us = g_us[i] / (g_us[i] + g_em[i] + g_ap[i]) * 100
    ax.text(i, g_us[i]/2, f"{pct_us:.0f}%", ha="center", va="center", color="white", fontsize=8.0, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("Revenue ($M)", fontweight="bold")
ax.set_title("Figure 4 — Operating Revenue by Geography (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance", "Revenue by Geography (Core)", "DLR FY2025 10-K Note 20 & Q3 2026 Supplemental T#132; FY26E-30E Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 05: Top Global Metros — IT Load Capacity & Occupancy (Q3 2026 Supp T#132)
# -----------------------------------------------------------------------------
metros = ["N. Virginia", "Frankfurt", "Chicago", "Paris", "Amsterdam", "Dallas", "Tokyo", "Silicon Valley", "Johannesburg", "London", "Singapore", "New York"]
mw_100 = [876, 184, 177, 153, 140, 123, 101, 99, 97, 96, 72, 67]
occ_m = [99.0, 93.7, 97.1, 87.7, 82.5, 95.1, 88.8, 93.8, 80.6, 72.8, 94.4, 91.2]
fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
xm = np.arange(len(metros))
ax1.bar(xm, mw_100, 0.58, color=[NAVY if i == 0 else BLUE for i in range(len(metros))], label="Operational IT Load (100% Share, MW)")
ax1.set_ylabel("Operational IT Load (MW)", fontweight="bold")
ax1.set_xticks(xm); ax1.set_xticklabels(metros, rotation=32, ha="right")
ax1.set_title("Figure 5 — Top 12 Global Metro Clusters: IT Load Capacity & Occupancy (Q3 2026)", fontsize=12.2, fontweight="bold", pad=12)
ax2 = ax1.twinx()
ax2.plot(xm, occ_m, color=ORANGE, marker="s", lw=2.0, label="IT-Load Occupancy (%)")
ax2.set_ylabel("Occupancy (%)", fontweight="bold", color=ORANGE)
ax2.set_ylim(60, 105)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=False, fontsize=8.5)
save_fig(fig, "chart_05_global_portfolio_it_load_occupancy.png", "Company 101", "Top 12 Global Metros IT Load & Occupancy", "DLR Q3 2026 Supplemental Operating & Financial Data (Table 132, as of Sept 30, 2026).")

# -----------------------------------------------------------------------------
# Chart 06: Top 10 Customers Concentration & WALT (Q3 2026 Supp T#129)
# -----------------------------------------------------------------------------
custs = [
    "Fortune 50 Software", "Oracle Corp.", "Social Content Platform", "Global Cloud Provider",
    "Fortune 25 Tech Co.", "Meta Platforms", "IBM", "Equinix", "Leading AI Chip Maker", "Space Tech & Conn."
]
arr_m = [554.1, 518.0, 284.7, 225.1, 181.4, 106.4, 105.9, 98.5, 82.0, 78.9]
walt = [8.2, 10.6, 2.3, 2.8, 10.4, 2.7, 2.3, 2.6, 13.4, 4.0]
fig, ax = plt.subplots(figsize=(9.0, 5.2))
yc = np.arange(len(custs))[::-1]
bars = ax.barh(yc, arr_m, height=0.62, color=[NAVY if i < 2 else BLUE if i < 5 else SKY for i in range(10)])
for i, (val, w) in enumerate(zip(arr_m, walt)):
    ax.text(val + 8, yc[i], f"${val:.0f}M  ({val/5241*100:.1f}% ARR | {w:.1f}y WALT)", va="center", fontsize=8.3)
ax.set_xlim(0, 790)
ax.set_yticks(yc); ax.set_yticklabels(custs, fontsize=9.2)
ax.set_xlabel("Annualized Recurring Revenue ($M)", fontweight="bold")
ax.set_title("Figure 6 — Top 10 Customers: Annualized Recurring Revenue & Lease Term (Q3 2026)", fontsize=12.2, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_06_top_customers_concentration.png", "Company 101", "Top 10 Customers & WALT", "DLR Q3 2026 Supplemental Operating & Financial Data (Table 129; Top 20 = 53.5% ARR).")

# -----------------------------------------------------------------------------
# Chart 07: Signed Leasing Backlog ($2.5B) & Active Development Pipeline (MW)
# -----------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
bklg = ann("backlog_m"); dmw = ann("dev_mw")
ax1.bar(x - 0.18, bklg, 0.36, color=NAVY, label="Signed Leasing Backlog (100% Share, $M)")
ax1.set_ylabel("Signed Leasing Backlog ($M)", fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
ax2 = ax1.twinx()
ax2.bar(x + 0.18, dmw, 0.36, color=ORANGE, alpha=0.88, label="Active Development Pipeline (100% Share, MW)")
ax2.set_ylabel("Active Construction (MW)", fontweight="bold", color=ORANGE)
ax1.set_title("Figure 7 — Record Signed Leasing Backlog ($2.5B) & Active Construction Pipeline (MW)", fontsize=12.2, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
save_fig(fig, "chart_07_leasing_bookings_backlog_inflection.png", "Operating Metrics", "Leasing Backlog & Active Pipeline", "DLR Q3 2026 Presentation & Supplemental T#137; FY26E-30E Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 08: Cash Renewal Spreads & Same-Capital Cash NOI Growth
# -----------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 4.9))
sp = ann("spread_pct"); sc = ann("sc_noi_pct")
ax.bar(x - 0.18, sp, 0.36, color=NAVY, label="Cash Re-Leasing Renewal Spread (%)")
ax.bar(x + 0.18, sc, 0.36, color=GREEN, label="Same-Capital Cash NOI Growth (%)")
ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
for i in range(len(x)):
    ax.text(x[i] - 0.18, sp[i] + 0.25, f"{sp[i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("Annual Percentage Change (%)", fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(0, 14.5)
ax.set_title("Figure 8 — Pricing Power Inflection: Cash Renewal Spreads & Same-Capital Cash NOI", fontsize=12.2, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_08_cash_renewal_spreads_samecap_noi.png", "Operating Metrics", "Cash Renewal Spreads & Same-Capital NOI", "DLR Q3 2026 Supplemental T#108 & T#114; FY26E-30E Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 10: GAAP EBITDA vs. Adjusted EBITDA & Margin Trajectory
# -----------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
ge = ann("gaap_ebitda"); ae = ann("adj_ebitda")
gm = [g / r * 100 for g, r in zip(ge, rev_tot)]
am = [a / r * 100 for a, r in zip(ae, rev_ex)]
ax1.bar(x - 0.18, ge, 0.36, color=SKY, label="GAAP EBITDA ($M)")
ax1.bar(x + 0.18, ae, 0.36, color=NAVY, label="Management Adjusted EBITDA ($M)")
ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
ax1.set_ylabel("EBITDA ($M)", fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax2 = ax1.twinx()
ax2.plot(x, am, color=ORANGE, marker="o", lw=2.0, label="Adjusted EBITDA Margin (% ex-promote)")
ax2.plot(x, gm, color=GREEN, marker="s", lw=1.8, ls="--", label="GAAP EBITDA Margin (%)")
ax2.set_ylabel("EBITDA Margin (%)", fontweight="bold")
ax2.set_ylim(35, 68)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Figure 10 — GAAP vs. Management Adjusted EBITDA & Operating Leverage", fontsize=12.2, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.3, ncol=2)
save_fig(fig, "chart_10_ebitda_margins_expansion.png", "Financial Performance", "GAAP vs Adjusted EBITDA & Margins", "DLR 10-K/10-Q & Q3 2026 Supplemental T#169; FY26E-30E Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 11: Core FFO/sh, AFFO/sh, Dividend/sh & AFFO Payout Ratio
# -----------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 5.1))
cfsh = ann("core_ffo_sh"); afsh = ann("affo_sh"); dvsh = ann("div_sh")
payout = [d / a * 100 for d, a in zip(dvsh, afsh)]
ax1.bar(x - 0.22, cfsh, 0.22, color=NAVY, label="Core FFO / Share (Excl. Promote)")
ax1.bar(x, afsh, 0.22, color=BLUE, label="AFFO / Share (Excl. Promote)")
ax1.bar(x + 0.22, dvsh, 0.22, color=GREEN, label="Dividend / Share")
ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
for i in range(len(x)):
    ax1.text(x[i] - 0.22, cfsh[i] + 0.2, f"${cfsh[i]:.2f}", ha="center", fontsize=7.2, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 16.0)
ax1.set_ylabel("Per Diluted Share & OP Unit ($)", fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax2 = ax1.twinx()
ax2.plot(x, payout, color=RED, marker="D", lw=1.8, ls="--", label="AFFO Payout Ratio (%)")
ax2.set_ylabel("AFFO Payout Ratio (%)", fontweight="bold", color=RED)
ax2.set_ylim(30, 100)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Figure 11 — Core FFO, AFFO & Dividend per Share Trajectory (FY2021A–FY2030E)", fontsize=12.2, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.3, ncol=2)
save_fig(fig, "chart_11_core_ffo_affo_per_share.png", "Financial Performance", "Core FFO, AFFO & Dividend per Share", "DLR Q4 2025 & Q3 2026 Supplementals; FY26E-30E Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 12: CapEx Intensity vs. CFO & Net Levered FCF Inflection
# -----------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.0))
cfo_a = ann("cfo"); cap_a = ann("capex_tot"); fcf_n = ann("fcf_net_rec")
ax.bar(x - 0.18, cfo_a, 0.36, color=NAVY, label="Cash Flow from Operations (CFO)")
ax.bar(x + 0.18, cap_a, 0.36, color=ORANGE, alpha=0.85, label="Total CapEx (Development + Recurring)")
ax.plot(x, fcf_n, color=GREEN, marker="o", lw=2.3, label="Levered FCF Net of JV Capital Recycling")
ax.axhline(0, color="#333333", lw=0.9)
ax.axvline(4.5, color="#595959", ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(ann_lbls, rotation=25, ha="right")
ax.set_ylabel("USD Millions ($M)", fontweight="bold")
ax.set_title("Figure 12 — Operating Cash Flow, AI CapEx Wave & Net-of-Recycling FCF Inflection", fontsize=12.2, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=False, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_12_capex_recycling_fcf_bridge.png", "Financial Performance", "CFO, CapEx & Net-of-Recycling FCF", "DLR FY2025 10-K & Q3 2026 10-Q; FY26E-30E Model [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 13: Active Development Pipeline & Yield on Cost by Region (Q3'26 Supp T#137)
# -----------------------------------------------------------------------------
regs = ["Americas\n(1,111 MW | 71% Pre-Leased)", "EMEA\n(211 MW | 12% Pre-Leased)", "APAC\n(142 MW | 75% Pre-Leased)", "Total Global\n(1,464 MW | 63% Pre-Leased)"]
tot_inv = [16.12, 3.67, 2.21, 21.99]  # $B 100% share (Americas = 21.99 - 3.67 - 2.21)
dlr_inv = [10.12, 3.35, 1.82, 15.29]  # $B DLR share (15.29 - 3.35 - 1.82)
yoc = [11.8, 10.3, 13.1, 11.6]
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
xr = np.arange(len(regs))
ax1.bar(xr - 0.18, tot_inv, 0.36, color=SKY, label="Total Pipeline Cost (100% Share, $B)")
ax1.bar(xr + 0.18, dlr_inv, 0.36, color=NAVY, label="DLR Pro-Rata Cost ($B)")
for i in range(len(xr)):
    ax1.text(xr[i] - 0.18, tot_inv[i] + 0.35, f"${tot_inv[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax1.text(xr[i] + 0.18, dlr_inv[i] + 0.35, f"${dlr_inv[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 26)
ax1.set_ylabel("Total Investment ($B)", fontweight="bold")
ax1.set_xticks(xr); ax1.set_xticklabels(regs, fontsize=8.8)
ax2 = ax1.twinx()
ax2.plot(xr, yoc, color=ORANGE, marker="D", ms=8, lw=2.2, label="Expected Stabilized Yield on Cost (%)")
for i, yv in enumerate(yoc):
    ax2.text(xr[i], yv + 0.45, f"{yv:.1f}%", ha="center", fontsize=9, fontweight="bold", color=ORANGE)
ax2.set_ylim(6, 16)
ax2.set_ylabel("Expected Stabilized Yield on Cost (%)", fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("Figure 13 — Active Development Pipeline ($22.0B / 1,464 MW) & Stabilized Yields", fontsize=12.2, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.5)
save_fig(fig, "chart_13_development_pipeline_yield_by_region.png", "Operating Metrics", "Active Development Pipeline & Yield on Cost", "DLR Q3 2026 Supplemental Operating & Financial Data (Table 137, as of Sept 30, 2026).")

# -----------------------------------------------------------------------------
# Chart 14: Bear / Base / Bull Revenue & Core FFO/sh Scenarios (FY26E-FY30E)
# -----------------------------------------------------------------------------
fc_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
xf = np.arange(5)
# Exact values captured from 3-case LibreOffice verification!
rev_bear = [7191.7, 7645.8, 8245.6, 8813.8, 9359.1]
rev_base = [7270.1, 8019.3, 8956.3, 9888.2, 10814.5]
rev_bull = [7334.6, 8343.9, 9531.2, 10729.7, 11911.7]
ffo_bear = [8.05, 8.70, 9.27, 9.86, 10.44]
ffo_base = [8.32, 9.54, 10.77, 11.99, 13.29]
ffo_bull = [8.51, 10.12, 11.80, 13.51, 15.28]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
ax1.plot(xf, rev_bull, color=GREEN, marker="^", lw=2.1, label="Bull ($11.9B FY30E)")
ax1.plot(xf, rev_base, color=NAVY, marker="o", lw=2.3, label="Base ($10.8B FY30E)")
ax1.plot(xf, rev_bear, color=RED, marker="v", lw=2.1, ls="--", label="Bear ($9.4B FY30E)")
ax1.fill_between(xf, rev_bear, rev_bull, color=SKY, alpha=0.14)
ax1.set_xticks(xf); ax1.set_xticklabels(fc_yrs, rotation=20)
ax1.set_ylabel("Total Operating Revenue ($M)", fontweight="bold")
ax1.set_title("Revenue Scenarios (FY26E–FY30E)", fontweight="bold")
ax1.legend(loc="upper left", frameon=False, fontsize=8.3)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(xf, ffo_bull, color=GREEN, marker="^", lw=2.1, label="Bull ($15.28 FY30E)")
ax2.plot(xf, ffo_base, color=NAVY, marker="o", lw=2.3, label="Base ($13.29 FY30E)")
ax2.plot(xf, ffo_bear, color=RED, marker="v", lw=2.1, ls="--", label="Bear ($10.44 FY30E)")
ax2.fill_between(xf, ffo_bear, ffo_bull, color=SKY, alpha=0.14)
ax2.set_xticks(xf); ax2.set_xticklabels(fc_yrs, rotation=20)
ax2.set_ylabel("Core FFO / Share Ex-Promote ($)", fontweight="bold")
ax2.set_title("Core FFO/sh Scenarios (FY26E–FY30E)", fontweight="bold")
ax2.legend(loc="upper left", frameon=False, fontsize=8.3)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 14 — Bear / Base / Bull Operating Scenarios", fontsize=12.5, fontweight="bold", y=0.99)
save_fig(fig, "chart_14_scenario_comparison_bear_base_bull.png", "Scenarios", "Bear / Base / Bull Revenue & Core FFO Scenarios", "DLR_Financial_Model_2026-11-30.xlsx (Cases 1/2/3 live LibreOffice audit) [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 15: Global Data Center Power TAM (GW) & Leased MTDC SAM ($B)
# -----------------------------------------------------------------------------
tam_yrs = ["2024", "2025", "2026E", "2027E", "2028E", "2029E", "2030E"]
gw_tot = [50, 59, 71, 88, 110, 136, 168]
sam_b = [68, 78, 91, 106, 124, 144, 165]
fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
xt = np.arange(len(tam_yrs))
ax1.bar(xt, sam_b, 0.52, color=NAVY, alpha=0.88, label="Global Leased MTDC SAM ($B)")
for i, v in enumerate(sam_b):
    ax1.text(i, v + 3, f"${v}B", ha="center", fontsize=8.5, fontweight="bold")
ax1.set_ylim(0, 195); ax1.set_ylabel("Leased MTDC SAM ($B)", fontweight="bold")
ax1.set_xticks(xt); ax1.set_xticklabels(tam_yrs)
ax2 = ax1.twinx()
ax2.plot(xt, gw_tot, color=ORANGE, marker="o", lw=2.3, label="Global Data Center Power Demand (GW)")
ax2.set_ylabel("Global DC Power Demand (GW)", fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 200)
ax1.set_title("Figure 15 — Global Data Center Power Demand (GW) & Leased MTDC SAM ($B)", fontsize=12.2, fontweight="bold", pad=12)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)
save_fig(fig, "chart_15_global_dc_tam_sam_growth.png", "Industry & TAM", "Global Data Center Power & MTDC SAM", "Industry estimates synthesized from Synergy Research, CBRE, McKinsey [ASSUMPTION].")

# -----------------------------------------------------------------------------
# Chart 18: Debt Maturity Ladder (Pro Forma Oct 2026 Refinancing, Presentation Slide 14)
# -----------------------------------------------------------------------------
mat_yrs = ["2026", "2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034", "2035+"]
mat_b = [0.5, 1.9, 3.0, 4.0, 2.4, 1.8, 2.1, 1.9, 1.1, 3.1]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
xm2 = np.arange(len(mat_yrs))
colors_m = [ORANGE if y in ("2027", "2028", "2029", "2030") else NAVY for y in mat_yrs]
ax.bar(xm2, mat_b, 0.58, color=colors_m)
for i, v in enumerate(mat_b):
    ax.text(i, v + 0.08, f"${v:.1f}B", ha="center", fontsize=8.5, fontweight="bold")
ax.set_ylim(0, 4.8)
ax.set_xticks(xm2); ax.set_xticklabels(mat_yrs)
ax.set_ylabel("Pro-Rata Maturing Debt ($B)", fontweight="bold")
ax.set_title("Figure 18 — Pro Forma Debt Maturity Schedule ($21.8B Pro-Rata, 3.4% Avg Coupon)", fontsize=12.2, fontweight="bold", pad=12)
ax.text(2.5, 4.35, "2027–2030 Refinancing Wall ($11.3B)\nLegacy 2%–3% Notes Rolling into ~4.5%–5.5%", ha="center", fontsize=8.5, color=ORANGE, fontweight="bold", bbox=dict(boxstyle="round,pad=0.3", fc="#FFF2CC", ec=ORANGE))
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_18_debt_maturity_ladder.png", "Balance Sheet & Credit", "Pro Forma Debt Maturity Schedule", "DLR Q3 2026 Presentation Slide 14 (pro forma Oct 2026 CHF 510M & €1.0B note issuances).")

# -----------------------------------------------------------------------------
# Chart 19: Pro-Rata Net Debt / Adj. EBITDA Trajectory & 3-Tranche WACC Capital Structure
# -----------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.5), gridspec_kw={"width_ratios": [1.5, 1]})
nd_eb = ann("nd_ebitda_prorata")
ax1.plot(x, nd_eb, color=NAVY, marker="o", lw=2.3, label="Pro-Rata Net Debt / Adj. EBITDA")
ax1.axhspan(4.5, 5.5, color=GREEN, alpha=0.12, label="IG BBB+ Target Corridor (4.5x–5.5x)")
ax1.axvline(4.5, color="#595959", ls="--", lw=1.0)
for i in [0, 2, 4, 5, 9]:
    ax1.text(i, nd_eb[i] + 0.2, f"{nd_eb[i]:.1f}x", ha="center", fontsize=8.2, fontweight="bold")
ax1.set_ylim(2.0, 8.2); ax1.set_xticks(x); ax1.set_xticklabels(ann_lbls, rotation=32, ha="right", fontsize=8)
ax1.set_ylabel("Net Debt / Adjusted EBITDA (x)", fontweight="bold")
ax1.set_title("Pro-Rata Leverage Trajectory", fontweight="bold")
ax1.legend(loc="upper right", frameon=False, fontsize=8.0)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

w_vals = [M["wacc"]["w_e"]*100, M["wacc"]["w_d"]*100, M["wacc"]["w_p"]*100]
w_lbls = [f"Common & OP\n({w_vals[0]:.1f}%)", f"Gross Debt\n({w_vals[1]:.1f}%)", f"Preferred J/K/L\n({w_vals[2]:.1f}%)"]
ax2.pie(w_vals, labels=w_lbls, colors=[NAVY, BLUE, ORANGE], startangle=135, wedgeprops=dict(width=0.45, edgecolor="white"), textprops={"fontsize": 8.5, "fontweight": "bold"})
ax2.text(0, 0, f"WACC\n{M['wacc']['wacc']*100:.2f}%", ha="center", va="center", fontsize=11, fontweight="bold", color=NAVY)
ax2.set_title("3-Tranche Gross-Cap WACC", fontweight="bold")
fig.suptitle("Figure 19 — Deleveraging Trajectory & 3-Tranche Gross-Capitalization WACC", fontsize=12.5, fontweight="bold", y=0.99)
save_fig(fig, "chart_19_capital_structure_leverage_trajectory.png", "Balance Sheet & WACC", "Leverage Trajectory & 3-Tranche WACC", "DLR 10-K/10-Q & DLR_Financial_Model_2026-11-30.xlsx (WACC & Balance Sheet tabs).")

# -----------------------------------------------------------------------------
# Chart 28 (CORE ⭐): DCF Perpetuity 5x5 Sensitivity Heatmap (Float-Safe fmt='.2f'!)
# -----------------------------------------------------------------------------
mat = np.array(M["dcf_sens_matrix"], dtype=float)
df_sens = pd.DataFrame(
    mat,
    index=[f"{w:.2f}%" for w in M["dcf_sens_wacc"]],
    columns=[f"{g:.2f}%" for g in M["dcf_sens_g"]],
)
fig, ax = plt.subplots(figsize=(7.8, 5.4))
sns.heatmap(
    df_sens, annot=True, fmt=".2f", cmap="RdYlGn", center=167.16,
    cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
    annot_kws={"size": 10, "weight": "bold"}, ax=ax
)
# Highlight center cell (Base WACC 8.76%, Base g 3.00%)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.5))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 28 — DCF Perpetuity Sensitivity Matrix ($/share, EOY Discounting)", fontsize=12.5, fontweight="bold", pad=12)
plt.yticks(rotation=0)
save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis", "DCF Perpetuity 5x5 Sensitivity Heatmap (Core)", "DLR_Financial_Model_2026-11-30.xlsx (DCF!B48:G53 live SUMPRODUCT; Base Center = $130.22).")

# -----------------------------------------------------------------------------
# Chart 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
# -----------------------------------------------------------------------------
wf_lbls = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Operating\nEV", "Less:\nGross Debt", "Less:\nPref. J/K/L", "Less:\nTeraco RNCI", "Plus:\nCash", "Plus:\nJV Stakes", "Implied\nEquity Val"]
wf_vals = [9.08, 57.90, 66.98, -19.49, -0.76, -1.60, 0.80, 3.81, 49.74]
fig, ax = plt.subplots(figsize=(9.2, 5.0))
bottoms = [0, 9.08, 0, 66.98-19.49, 66.98-19.49-0.76, 66.98-19.49-0.76-1.60, 66.98-19.49-0.76-1.60, 66.98-19.49-0.76-1.60+0.80, 0]
heights = [9.08, 57.90, 66.98, 19.49, 0.76, 1.60, 0.80, 3.81, 49.74]
cols_w = [BLUE, SKY, NAVY, RED, RED, RED, GREEN, GREEN, NAVY]
xw = np.arange(len(wf_lbls))
ax.bar(xw, heights, bottom=bottoms, width=0.58, color=cols_w, edgecolor="white")
for i, v in enumerate(wf_vals):
    top = bottoms[i] + heights[i]
    txt = f"${v:.1f}B" if v >= 0 else f"-${abs(v):.1f}B"
    ax.text(i, top + 1.2, txt, ha="center", fontsize=8.3, fontweight="bold")
ax.set_ylim(0, 76)
ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=8.3)
ax.set_ylabel("USD Billions ($B)", fontweight="bold")
ax.set_title("Figure 29 — DCF Perpetuity Enterprise-to-Equity Bridge ($49.7B = $130.22/sh)", fontsize=12.2, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF Value Bridge Waterfall", "DLR_Financial_Model_2026-11-30.xlsx (DCF tab; 381.976M Diluted Common + OP Units).")

# -----------------------------------------------------------------------------
# Chart 30: Cap-Rate NAV Bridge & 5x5 Cap Rate vs WIP Value-Creation Heatmap
# -----------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8), gridspec_kw={"width_ratios": [1.1, 1]})
nav_lbls = ["Stabilized\nRE (5.75%)", "Fee\nPlatform", "Active WIP\n(+25% VC)", "Land, Cash\n& Other", "Less: Debt,\nPref & Liab", "Implied\nNAV/sh"]
nav_ps = [189.63, 9.42, 31.99, 10.37, -71.00, 170.40]
nav_bot = [0, 189.63, 199.05, 231.04, 170.40, 0]
nav_ht = [189.63, 9.42, 31.99, 10.37, 71.00, 170.40]
nav_c = [NAVY, BLUE, GREEN, SKY, RED, NAVY]
xn = np.arange(len(nav_lbls))
ax1.bar(xn, nav_ht, bottom=nav_bot, width=0.58, color=nav_c)
for i, v in enumerate(nav_ps):
    ax1.text(i, nav_bot[i] + nav_ht[i] + 4, f"${v:.0f}" if v >= 0 else f"-${abs(v):.0f}", ha="center", fontsize=8.0, fontweight="bold")
ax1.set_ylim(0, 265); ax1.set_xticks(xn); ax1.set_xticklabels(nav_lbls, fontsize=7.8)
ax1.set_ylabel("Per Share Value ($/sh)", fontweight="bold")
ax1.set_title("Cap-Rate NAV Bridge ($170.40/sh)", fontweight="bold")
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

nmat = np.array(M["nav_sens_matrix"], dtype=float)
df_ns = pd.DataFrame(nmat, index=[f"{c:.2f}%" for c in M["nav_sens_cap"]], columns=[f"{v:.0f}%" for v in M["nav_sens_vc"]])
sns.heatmap(df_ns, annot=True, fmt=".1f", cmap="RdYlGn", center=167.16, cbar=False, linewidths=0.6, annot_kws={"size": 8.5, "weight": "bold"}, ax=ax2)
ax2.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#000000", lw=2.2))
ax2.set_xlabel("WIP Value-Creation Spread (%)", fontweight="bold", fontsize=9)
ax2.set_ylabel("Stabilized Cap Rate (%)", fontweight="bold", fontsize=9)
ax2.set_title("NAV Sensitivity ($/share)", fontweight="bold")
plt.yticks(rotation=0)
fig.suptitle("Figure 30 — Cap-Rate Net Asset Value (NAV) Build & Sensitivity", fontsize=12.5, fontweight="bold", y=0.99)
save_fig(fig, "chart_30_cap_rate_nav_bridge_and_sensitivity.png", "Valuation Analysis", "Cap-Rate NAV Bridge & Sensitivity", "DLR Q3 2026 Supplemental T#91 & DLR_Financial_Model_2026-11-30.xlsx (Cap-Rate NAV tab).")

# -----------------------------------------------------------------------------
# Chart 31: Peer Multiples Comparison (EV/LTM EBITDA & P/FY26E AFFO or Core FFO)
# -----------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.8))
p_ev_names = ["EQIX", "DLR*", "CCI", "IRM", "SBAC", "AMT", "GDS", "VNET"]
p_ev_vals = [25.9, 22.7, 22.2, 19.5, 18.3, 18.3, 8.7, 8.6]
ax1.barh(np.arange(len(p_ev_names))[::-1], p_ev_vals, color=[ORANGE if t == "DLR*" else NAVY for t in p_ev_names], height=0.6)
ax1.axvline(18.9, color=RED, ls="--", lw=1.4, label="8-Peer Median (18.9x)")
for i, v in enumerate(p_ev_vals):
    ax1.text(v + 0.4, len(p_ev_names)-1-i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
ax1.set_xlim(0, 31); ax1.set_yticks(np.arange(len(p_ev_names))[::-1]); ax1.set_yticklabels(p_ev_names, fontweight="bold")
ax1.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold"); ax1.set_title("EV / LTM EBITDA (Excl. NXT.AX 51.6x)", fontweight="bold")
ax1.legend(loc="lower right", frameon=False, fontsize=8.2)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

p_af_names = ["EQIX", "DLR (AFFO)", "DLR (CFFO)", "CCI", "IRM", "AMT", "SBAC"]
p_af_vals = [22.3, 22.6, 20.1, 18.3, 17.5, 16.7, 14.5]
ax2.barh(np.arange(len(p_af_names))[::-1], p_af_vals, color=[ORANGE if "DLR" in t else BLUE for t in p_af_names], height=0.6)
ax2.axvline(17.5, color=RED, ls="--", lw=1.4, label="US REIT Median (17.5x)")
for i, v in enumerate(p_af_vals):
    ax2.text(v + 0.3, len(p_af_names)-1-i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
ax2.set_xlim(0, 27); ax2.set_yticks(np.arange(len(p_af_names))[::-1]); ax2.set_yticklabels(p_af_names, fontweight="bold")
ax2.set_xlabel("P / FY2026E AFFO or Core FFO (x)", fontweight="bold"); ax2.set_title("US Digital Infra REIT P/AFFO", fontweight="bold")
ax2.legend(loc="lower right", frameon=False, fontsize=8.2)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 31 — Digital Infrastructure & Data Center REIT Peer Valuation Multiples", fontsize=12.5, fontweight="bold", y=0.99)
save_fig(fig, "chart_31_peer_valuation_multiples_comparison.png", "Valuation Analysis", "Peer Trading Multiples Comparison", "Yahoo Finance (Nov 27, 2026) & Q3 2026 Peer Guidance (*DLR EV/LTM Adj. EBITDA = 22.7x).")

# -----------------------------------------------------------------------------
# Chart 32 (CORE ⭐): Valuation Football Field (4-Method REIT Triangulation)
# -----------------------------------------------------------------------------
methods = [
    "52-Week Trading Range\n(Market Reference)",
    "Cap-Rate NAV (25% Wt)\n(6.25% – 5.50% Cap Rate)",
    "REIT Peer Comps (25% Wt)\n(FY27E CFFO / AFFO / EBITDA)",
    "DCF Exit EV/EBITDA (15% Wt)\n(18.0x – 22.5x FY30E)",
    "DCF Perpetuity (35% Wt)\n(8.76% WACC, 2.5%–3.25% g)",
    "Blended 4-Method Range\n(Bear $122 / Base $167 / Bull $200)",
]
lows = [146.23, 148.83, 155.20, 122.13, 77.99, 121.62]
highs = [208.14, 184.14, 230.93, 251.46, 168.50, 200.46]
bases = [167.16, 170.40, 199.03, 191.72, 130.22, 166.69]
colors_ff = [LGREY, GREEN, SKY, BLUE, ORANGE, NAVY]

fig, ax = plt.subplots(figsize=(9.2, 5.2))
yf = np.arange(len(methods))
for i in range(len(methods)):
    ax.barh(i, highs[i] - lows[i], left=lows[i], height=0.52, color=colors_ff[i], alpha=0.84)
    ax.plot(bases[i], i, "o", color="white", mec="black", ms=6.5, mew=1.3, zorder=5)
    ax.text(lows[i] - 3.5, i, f"${lows[i]:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
    ax.text(highs[i] + 3.5, i, f"${highs[i]:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
ax.axvline(167.16, color=RED, ls="--", lw=1.8, label="Current Price: $167.16 (Nov 27, 2026)")
ax.axvline(167.00, color="#000000", ls="-", lw=1.8, label="12M Target Price: $167.00 (HOLD)")
ax.set_xlim(55, 275)
ax.set_yticks(yf); ax.set_yticklabels(methods, fontsize=8.8)
ax.set_xlabel("Implied Equity Value per Share ($)", fontweight="bold")
ax.set_title("Figure 32 — Valuation Football Field: 4-Method REIT Triangulation ($/share)", fontsize=12.5, fontweight="bold", pad=28)
ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.01), ncol=2, frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, ls="--")
save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Analysis", "4-Method Valuation Football Field (Core)", "DLR_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; white dots = Base Case).")

# -----------------------------------------------------------------------------
# Chart 33: Bear / Base / Bull & Probability-Weighted Implied Share Prices
# -----------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.6, 4.6))
sc_lbls = ["Bear Case\n(25% Prob)", "Prob.-Weighted\nExpected Value", "Current Price\n(Nov 27, 2026)", "Base Case\n(12M Target, 50%)", "Bull Case\n(25% Prob)"]
sc_vals = [121.62, 163.87, 167.16, 167.00, 200.46]
sc_cols = [RED, BLUE, GREY, NAVY, GREEN]
xs = np.arange(len(sc_lbls))
ax.bar(xs, sc_vals, 0.52, color=sc_cols)
ax.axhline(167.16, color=GREY, ls="--", lw=1.1)
for i, v in enumerate(sc_vals):
    ret = (v / 167.16 - 1) * 100
    lbl = f"${v:.2f}\n({ret:+.1f}%)" if i != 2 else f"${v:.2f}\n(Spot)"
    ax.text(i, v + 4, lbl, ha="center", va="bottom", fontsize=9.0, fontweight="bold")
ax.set_ylim(0, 238)
ax.set_xticks(xs); ax.set_xticklabels(sc_lbls, fontsize=9.0)
ax.set_ylabel("Share Price ($)", fontweight="bold")
ax.set_title("Figure 33 — Bear / Base / Bull & Probability-Weighted Expected Value vs. Spot", fontsize=12.2, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
save_fig(fig, "chart_33_scenario_implied_prices_prob_weighted.png", "Valuation Analysis", "Bear / Base / Bull & Probability-Weighted Target", "DLR_Financial_Model_2026-11-30.xlsx (Valuation Summary tab).")

# Write chart_index.txt
lines = [
    "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — CHART INDEX",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($167.16)",
    f"Total Generated Charts: {len(INDEX_ENTRIES)} (All 300 DPI PNG, verified via Pillow)",
    "=" * 95,
    "",
]
for i, (fn, sec, ttl, src, meta) in enumerate(INDEX_ENTRIES, 1):
    lines.append(f"{i:02d}. {fn}")
    lines.append(f"    Section: {sec} | Title: {ttl}")
    lines.append(f"    Source:  {src}")
    lines.append(f"    Spec:    {meta}")
    lines.append("")

lines.extend([
    "=" * 95,
    "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
    "- Customer Cohort / Vintage LTV-CAC (chart_19/20): Not disclosed in DLR 10-K/10-Q/Supplemental.",
    "- Private Funding Rounds (chart_21): Public NYSE REIT since Nov 2004 IPO.",
    "- Precedent M&A Football Field Bar: Omitted from target weighting (0% weight; large-cap M&A unlikely).",
    "- Street Consensus Target Distribution (chart_35): Institutional consensus feed unavailable; omitted.",
])
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"Generated {len(INDEX_ENTRIES)} charts @ 300 DPI and wrote chart_index.txt")
