#!/usr/bin/env python3
"""
Generate 20 Institutional-Quality 300 DPI Charts for Kinsale Capital Group, Inc. (NYSE: KNSL)
Initiating Coverage Report (Report Date: 2026-11-30 | Market Close: 2026-11-27)
All data sourced 100% from recalculated KNSL_Financial_Model_2026-11-30.xlsx (model_summary.json),
SEC EDGAR filings (FY23/FY25 10-K, Q3 2026 10-Q), and yfinance 2026-11-27 close.
"""

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/KNSL")
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

MODEL = json.loads((DATA_DIR / "model_summary.json").read_text())
PEERS = json.loads((DATA_DIR / "peer_comps_verified.json").read_text())

# Institutional color palette
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LBLUE = "#8FAADC"
TEAL = "#2A9D8F"
AMBER = "#D97706"
CORAL = "#C0392B"
SLATE = "#595959"
LGREY = "#D9D9D9"
GREEN = "#2E7D32"
PURPLE = "#6A4C93"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#DDDDDD",
})

INDEX_LINES = [
    "KINSALE CAPITAL GROUP, INC. (NYSE: KNSL) — INITIATING COVERAGE CHART INDEX",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    "=" * 95,
    "",
]


def save_chart(fig, fname, title, source_text):
    fig.text(0.01, 0.01, f"Source: {source_text} | DRAFT — Internal Analyst Review Only", fontsize=7.5, color="#555555", style="italic")
    fig.tight_layout(rect=[0.0, 0.035, 1.0, 0.96])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    INDEX_LINES.append(f"{fname:52s} | {title}")
    print(f"Generated {fname}")


# Helper arrays for annual series (FY21A–FY31E, excluding 9M26A)
YRS_11 = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
YRS_9  = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

def arr(section, key, yrs=YRS_11):
    return [MODEL[section][key][y] for y in yrs]


# ------------------------------------------------------------------------------
# CHART 01: 5-Year Stock Price & Relative Total Return Performance vs S&P 500 & KIE
# ------------------------------------------------------------------------------
knsl_h = pd.read_csv(DATA_DIR / "knsl_price_history.csv", index_col=0, parse_dates=True)
spx_h  = pd.read_csv(DATA_DIR / "gspc_price_history.csv", index_col=0, parse_dates=True)
kie_h  = pd.read_csv(DATA_DIR / "kie_price_history.csv", index_col=0, parse_dates=True)
df_p = pd.DataFrame({"KNSL": knsl_h["Close"], "SPX": spx_h["Close"], "KIE": kie_h["Close"]}).dropna()
df_p.index = pd.to_datetime(df_p.index, utc=True).tz_convert(None)
rebased = df_p / df_p.iloc[0] * 100.0

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 6.2), gridspec_kw={"height_ratios": [1.3, 1.0]}, sharex=True)
ax1.plot(df_p.index, df_p["KNSL"], color=NAVY, lw=2.0, label=f"KNSL Close (${MODEL['headline']['price']:.2f})")
ax1.axhline(MODEL["headline"]["target_rounded"], color=CORAL, ls="--", lw=1.4, label=f"12M Target Price (${MODEL['headline']['target_rounded']:.0f}, HOLD)")
ax1.axhspan(MODEL["headline"]["wk52_low"], MODEL["headline"]["wk52_high"], color=LBLUE, alpha=0.14, label=f"52W Range (${MODEL['headline']['wk52_low']:.0f}–${MODEL['headline']['wk52_high']:.0f})")
ax1.set_title("Kinsale Capital Group (NYSE: KNSL) — 5-Year Share Price & Relative Performance", color=NAVY, pad=10)
ax1.set_ylabel("Share Price (USD)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.legend(loc="upper left", ncol=2)

ax2.plot(rebased.index, rebased["KNSL"], color=NAVY, lw=1.9, label=f"KNSL ({rebased['KNSL'].iloc[-1]-100:+.0f}%)")
ax2.plot(rebased.index, rebased["KIE"], color=TEAL, lw=1.5, label=f"SPDR S&P Insurance ETF — KIE ({rebased['KIE'].iloc[-1]-100:+.0f}%)")
ax2.plot(rebased.index, rebased["SPX"], color=AMBER, lw=1.5, ls="--", label=f"S&P 500 ({rebased['SPX'].iloc[-1]-100:+.0f}%)")
ax2.set_ylabel("Indexed Price (Nov 2021 = 100)")
ax2.legend(loc="upper left", ncol=3)
save_chart(fig, "chart_01_stock_price_performance.png", "KNSL 5-Year Stock Price & Relative Performance vs. KIE & S&P 500", "Yahoo Finance daily closes (2021-11-29 to 2026-11-27); Analyst Model")

# ------------------------------------------------------------------------------
# CHART 02: GWP, NWP, NEP Trajectory & Net Retention Ratio (FY21A–FY31E)
# ------------------------------------------------------------------------------
x = np.arange(len(YRS_11))
w = 0.27
fig, ax1 = plt.subplots(figsize=(9.5, 5.2))
ax1.bar(x - w, arr("rev_model", "gwp"), width=w, color=NAVY, label="Gross Written Premiums (GWP)")
ax1.bar(x,     arr("rev_model", "nwp"), width=w, color=BLUE, label="Net Written Premiums (NWP)")
ax1.bar(x + w, arr("rev_model", "nep"), width=w, color=LBLUE, label="Net Earned Premiums (NEP)")
ax1.axvline(4.5, color=SLATE, ls=":", lw=1.2)
ax1.text(4.6, max(arr("rev_model", "gwp")) * 0.96, "Forecast →", fontsize=8.5, color=SLATE, fontweight="bold")
ax1.set_ylabel("Premiums ($ Millions)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(x)
ax1.set_xticklabels(YRS_11, rotation=25)
ax1.set_title("Premium Volume Trajectory & Reinsurance Retention Inflection (FY21A–FY31E)", color=NAVY, pad=10)

ax2 = ax1.twinx()
ret = [v * 100 for v in arr("rev_model", "retention")]
ax2.plot(x, ret, color=AMBER, marker="o", lw=2.2, ms=5.5, label="Net Retention Ratio (NWP / GWP, RHS)")
ax2.set_ylabel("Net Retention Ratio (%)")
ax2.set_ylim(72, 92)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)

h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2)
save_chart(fig, "chart_02_gwp_nwp_nep_trajectory.png", "GWP, NWP & NEP Growth Trajectory with Net Retention Ratio (FY21A–FY31E)", "KNSL FY23/FY25 10-K, Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 03 (CORE PRIORITY): GWP by Underwriting Bucket (Stacked Area, FY23A–FY31E)
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 5.2))
b_prop = arr("rev_model", "comm_prop", YRS_9)
b_egc  = arr("rev_model", "exc_gen_cas", YRS_9)
b_sbc  = arr("rev_model", "sb_const", YRS_9)
b_spec = arr("rev_model", "spec_niche", YRS_9)
b_pers = arr("rev_model", "personal", YRS_9)

ax.stackplot(
    YRS_9, b_spec, b_egc, b_sbc, b_prop, b_pers,
    labels=["Specialty Niche & Other Commercial (17 Divs.)", "Excess & General Casualty", "Small Business & Construction", "Commercial Property", "Personal Lines"],
    colors=[NAVY, BLUE, TEAL, AMBER, LGREY], alpha=0.90
)
ax.axvline(2.5, color="#333333", ls="--", lw=1.2)
ax.text(2.6, 2620, "Forecast (Base Case) →", fontsize=8.5, fontweight="bold", color="#333333")
for idx in [0, 2, 3, 4, 8]:
    tot = b_prop[idx] + b_egc[idx] + b_sbc[idx] + b_spec[idx] + b_pers[idx]
    ax.text(idx, tot + 45, f"${tot:,.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 3100)
ax.set_ylabel("Gross Written Premiums ($ Millions)")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Gross Written Premiums by Underwriting Bucket (FY23A–FY31E Base Case)", color=NAVY, pad=10)
ax.legend(loc="upper left", ncol=2)
save_chart(fig, "chart_03_gwp_by_bucket.png", "[CORE] Gross Written Premiums by Underwriting Bucket (FY23A–FY31E)", "KNSL FY25 10-K Note 15, Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 04 (CORE PRIORITY): U.S. Geographic GWP Breakdown by State (FY23A–FY25A)
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.8, 5.0))
st_yrs = ["FY2023A", "FY2024A", "FY2025A"]
states_data = {
    "California (19.7% FY25)": [295.2, 352.1, 388.6],
    "Florida (15.3%)": [266.2, 291.8, 302.6],
    "Texas (14.0%)": [198.8, 250.2, 276.7],
    "New York (4.5%)": [66.5, 80.1, 88.9],
    "Next 6 States (LA/CO/NJ/WA/PA/IL, 14.9%)": [246.5, 289.1, 295.6],
    "All Other 40 States + DC/PR/USVI (31.6%)": [495.7, 607.0, 624.8],
}
st_cols = [NAVY, BLUE, TEAL, AMBER, PURPLE, LBLUE]
bottom = np.zeros(3)
for (lbl, vals), col in zip(states_data.items(), st_cols):
    ax.bar(st_yrs, vals, bottom=bottom, width=0.52, color=col, label=lbl)
    for i, v in enumerate(vals):
        if v > 150:
            ax.text(i, bottom[i] + v / 2, f"${v:.0f}M\n({v/sum(d[i] for d in states_data.values())*100:.1f}%)",
                    ha="center", va="center", color="white", fontsize=8, fontweight="bold")
    bottom += np.array(vals)
for i, tot in enumerate(bottom):
    ax.text(i, tot + 30, f"${tot:,.1f}M", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=NAVY)
ax.set_ylim(0, 2250)
ax.set_ylabel("Gross Written Premiums ($ Millions)")
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Geographic GWP Concentration by Top U.S. States (FY23A–FY25A)", color=NAVY, pad=10)
ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1.0), fontsize=8.5)
save_chart(fig, "chart_04_gwp_by_state_geography.png", "[CORE] U.S. Geographic GWP Distribution by State (FY23A–FY25A)", "KNSL FY2025 Form 10-K (Item 1, p. 5)")

# ------------------------------------------------------------------------------
# CHART 05: 9M 2026 Underwriting Division YoY Divergence (Property vs Casualty/Niche)
# ------------------------------------------------------------------------------
divs = [
    ("Commercial Property ($214.1M)", -29.8),
    ("Personal Lines ($38.2M)", -16.1),
    ("Construction ($104.0M)", -10.3),
    ("Management Liability ($12.9M)", -9.1),
    ("Professional Liability ($24.1M)", -8.3),
    ("Small Business Casualty ($152.4M)", -3.8),
    ("Small Business Property ($76.9M)", 1.3),
    ("General Casualty ($160.4M)", 3.4),
    ("Allied Health ($78.2M)", 4.1),
    ("Excess Casualty ($219.9M)", 5.6),
    ("Products Liability ($57.0M)", 5.6),
    ("Energy ($37.8M)", 9.1),
    ("Environmental ($26.6M)", 10.9),
    ("Commercial Auto ($43.2M)", 18.5),
    ("Entertainment ($65.3M)", 20.6),
    ("Aviation ($10.3M)", 35.7),
    ("Agribusiness Cas. ($13.6M)", 40.2),
]
fig, ax = plt.subplots(figsize=(9.2, 5.8))
labels_d = [d[0] for d in divs]
vals_d = [d[1] for d in divs]
colors_d = [CORAL if v < 0 else (TEAL if v >= 15 else NAVY) for v in vals_d]
y_pos = np.arange(len(divs))
ax.barh(y_pos, vals_d, color=colors_d, height=0.68)
ax.axvline(0, color="#333333", lw=1.0)
for i, v in enumerate(vals_d):
    ax.text(v + (0.8 if v >= 0 else -0.8), i, f"{v:+.1f}%", va="center", ha="left" if v >= 0 else "right", fontsize=8.5, fontweight="bold", color=colors_d[i])
ax.set_yticks(y_pos)
ax.set_yticklabels(labels_d, fontsize=8.5)
ax.set_xlim(-38, 48)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_title("9M 2026 GWP Growth Divergence by Underwriting Division (YoY %)", color=NAVY, pad=10)
ax.set_xlabel("9M 2026 vs. 9M 2025 Gross Written Premium Growth (%)")
save_chart(fig, "chart_05_commercial_property_vs_casualty_divergence.png", "9M 2026 Underwriting Division YoY Growth Divergence", "KNSL Q3 2026 Form 10-Q (p. 40); excludes Agribusiness Prop. (+262% off $4M base)")

# ------------------------------------------------------------------------------
# CHART 06: Quarterly Inflection Q1 2025 – Q3 2026 (GWP/NWP Growth & Combined Ratio)
# ------------------------------------------------------------------------------
q_lbls = ["Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
q_gwp  = [484.3, 555.5, 486.3, 451.1, 482.0, 527.6, 462.9]
q_nwp  = [381.7, 458.7, 405.1, 370.6, 403.3, 452.5, 399.1]
q_cr   = [82.1, 75.8, 74.9, 71.7, 77.4, 75.5, 75.4]

fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
xq = np.arange(len(q_lbls))
ax1.bar(xq - 0.18, q_gwp, width=0.34, color=NAVY, label="Quarterly GWP ($M)")
ax1.bar(xq + 0.18, q_nwp, width=0.34, color=BLUE, label="Quarterly NWP ($M)")
ax1.set_ylabel("Quarterly Written Premiums ($M)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(xq)
ax1.set_xticklabels(q_lbls)
ax1.set_ylim(0, 660)
ax1.set_title("Quarterly Progression (Q1 2025 – Q3 2026): Written Premiums & Combined Ratio", color=NAVY, pad=10)

ax2 = ax1.twinx()
ax2.plot(xq, q_cr, color=CORAL, marker="s", lw=2.2, ms=6, label="Combined Ratio (%, RHS)")
for i, v in enumerate(q_cr):
    ax2.text(i, v + 0.9, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=CORAL)
ax2.set_ylabel("Combined Ratio (%)")
ax2.set_ylim(65, 88)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", ncol=3)
save_chart(fig, "chart_06_quarterly_gwp_nwp_combined_ratio.png", "Quarterly Progression (Q1 2025 – Q3 2026): GWP, NWP & Combined Ratio", "KNSL Q4 2025 – Q3 2026 Quarterly Earnings Releases (SEC Form 8-K)")

# ------------------------------------------------------------------------------
# CHART 07: Combined Ratio Decomposition (FY21A–FY31E)
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 5.2))
cay = [v * 100 for v in arr("rev_model", "cay_ex_cat")]
cat = [v * 100 for v in arr("rev_model", "cat_ratio")]
ppd = [v * 100 for v in arr("rev_model", "ppd_ratio")]
exp = [v * 100 for v in arr("rev_model", "exp_ratio")]
cr  = [v * 100 for v in arr("rev_model", "comb_ratio")]

x = np.arange(len(YRS_11))
ax.bar(x, cay, width=0.58, color=NAVY, label="CAY Loss Ratio ex-CAT")
ax.bar(x, cat, bottom=cay, width=0.58, color=CORAL, label="CAT Loss Ratio")
ax.bar(x, exp, bottom=np.array(cay)+np.array(cat), width=0.58, color=BLUE, label="Underwriting Expense Ratio")
ax.bar(x, ppd, width=0.58, color=TEAL, label="Favorable Prior-Year Dev. (PPD)")
ax.plot(x, cr, color=AMBER, marker="o", lw=2.3, ms=6, label="Net Combined Ratio (Headline)")
for i, v in enumerate(cr):
    ax.text(i, v + 1.8, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color="#222222")
ax.axhline(100, color="#666666", ls=":", lw=1.0)
ax.axvline(4.5, color=SLATE, ls="--", lw=1.1)
ax.set_ylim(-8, 95)
ax.set_xticks(x)
ax.set_xticklabels(YRS_11, rotation=25)
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("% of Net Earned Premiums + Fee Income")
ax.set_title("Combined Ratio Anatomy: CAY Loss, CAT, Reserve Releases & Expense Moat (FY21A–FY31E)", color=NAVY, pad=10)
ax.legend(loc="lower right", ncol=3, fontsize=8)
save_chart(fig, "chart_07_combined_ratio_decomposition.png", "Combined Ratio Decomposition: CAY ex-CAT, CAT, PPD & Expense Ratio (FY21A–FY31E)", "KNSL FY23/FY25 10-K, Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 08: Expense Ratio Structural Advantage vs Specialty P&C / E&S Industry
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.8, 4.8))
peers_exp = [
    ("Kinsale Capital (FY25A)", 20.8, NAVY),
    ("Kinsale Capital (9M26A)", 21.6, BLUE),
    ("Progressive (PGR, Personal)", 20.5, LBLUE),
    ("Chubb (CB, Global P&C)", 25.8, SLATE),
    ("Arch Capital (ACGL)", 28.4, SLATE),
    ("W.R. Berkley (WRB)", 28.5, SLATE),
    ("Skyward Specialty (SKWD)", 28.9, SLATE),
    ("Selective Insurance (SIGI)", 31.4, AMBER),
    ("Markel Insurance (MKL)", 33.8, AMBER),
    ("RLI Corp. (RLI)", 36.2, CORAL),
]
lbls_e = [p[0] for p in peers_exp]
vals_e = [p[1] for p in peers_exp]
cols_e = [p[2] for p in peers_exp]
yp = np.arange(len(peers_exp))
ax.barh(yp, vals_e, color=cols_e, height=0.65)
for i, v in enumerate(vals_e):
    ax.text(v + 0.4, i, f"{v:.1f}%", va="center", ha="left", fontsize=9, fontweight="bold", color=cols_e[i])
ax.set_yticks(yp)
ax.set_yticklabels(lbls_e)
ax.invert_yaxis()
ax.set_xlim(0, 42)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xlabel("Underwriting Expense Ratio (%)")
ax.set_title("Kinsale's Structural Cost Moat: ~10–15 Pt Expense Ratio Advantage vs. Commercial E&S Peers", color=NAVY, pad=10)
save_chart(fig, "chart_08_expense_ratio_moat_vs_peers.png", "KNSL Expense Ratio Structural Advantage vs. Commercial & E&S Peers", "KNSL FY25 10-K/Q3'26 10-Q; Peer FY2025 SEC Form 10-K Filings")

# ------------------------------------------------------------------------------
# CHART 09: Cash & Invested Assets Compounding + Net Investment Income & Yield
# ------------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 5.2))
ci_a = arr("rev_model", "cash_inv")
nii  = arr("rev_model", "nii")
yld  = [v * 100 for v in arr("rev_model", "port_yield")]
x = np.arange(len(YRS_11))
ax1.bar(x, [v / 1000.0 for v in ci_a], width=0.55, color=LBLUE, alpha=0.85, label="Cash & Invested Assets ($B, LHS)")
ax1.set_ylabel("Cash & Invested Assets ($ Billions)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.1f}B"))
ax1.set_xticks(x)
ax1.set_xticklabels(YRS_11, rotation=25)
ax1.axvline(4.5, color=SLATE, ls=":", lw=1.2)
ax1.set_title("Float Compounding Engine: Invested Assets ($B), NII ($M) & Portfolio Yield (%)", color=NAVY, pad=10)

ax2 = ax1.twinx()
ax2.plot(x, nii, color=NAVY, marker="o", lw=2.3, ms=6, label="Net Investment Income ($M, RHS)")
for i in [0, 2, 4, 5, 6, 10]:
    ax2.text(i, nii[i] + 15, f"${nii[i]:.0f}M\n({yld[i]:.1f}%)", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
ax2.set_ylabel("Net Investment Income ($ Millions)")
ax2.set_ylim(0, 540)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left")
save_chart(fig, "chart_09_float_investment_portfolio_nii.png", "Invested Assets Compounding, Net Investment Income & Portfolio Yield (FY21A–FY31E)", "KNSL FY23/FY25 10-K, Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 10: Q3 2026 Investment Portfolio Allocation ($5.49B Cash & Invested Assets)
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.8, 5.0))
alloc_lbls = [
    "Corporate & Other Bonds ($1,732M | 31.5%)",
    "Residential MBS ($1,656M | 30.2%)",
    "Equity Securities ($779M | 14.2%)",
    "Asset-Backed Securities ($531M | 9.7%)",
    "Commercial MBS ($499M | 9.1%)",
    "Cash & Equivalents ($161M | 2.9%)",
    "Municipal Bonds ($79M | 1.4%)",
    "Real Estate & U.S. Treasuries ($55M | 1.0%)",
]
alloc_vals = [1732.0, 1655.8, 779.2, 531.3, 498.7, 160.5, 78.8, 55.5]
alloc_cols = [NAVY, BLUE, TEAL, AMBER, PURPLE, LBLUE, SLATE, LGREY]
yp = np.arange(len(alloc_vals))
ax.barh(yp, alloc_vals, color=alloc_cols, height=0.68)
for i, v in enumerate(alloc_vals):
    ax.text(v + 25, i, f"${v:,.1f}M ({v/sum(alloc_vals)*100:.1f}%)", va="center", fontsize=8.5, fontweight="bold", color="#222222")
ax.set_yticks(yp)
ax.set_yticklabels([l.split(" (")[0] for l in alloc_lbls])
ax.invert_yaxis()
ax.set_xlim(0, 2250)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
ax.set_title("Q3 2026 Cash & Invested Assets Composition ($5.49B | Avg Credit: AA- | Duration: 4.4 Yrs)", color=NAVY, pad=10)
save_chart(fig, "chart_10_investment_portfolio_mix_q3_2026.png", "Q3 2026 Investment Portfolio Asset Allocation ($5.49B)", "KNSL Q3 2026 Form 10-Q Note 2 (Fair Value as of September 30, 2026)")

# ------------------------------------------------------------------------------
# CHART 11: Earnings Engine — Underwriting Income vs. Net Investment Income
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 5.0))
uwi = arr("rev_model", "uw_income")
nii = arr("rev_model", "nii")
x = np.arange(len(YRS_11))
ax.bar(x, uwi, width=0.58, color=NAVY, label="Underwriting Income (Non-GAAP)")
ax.bar(x, nii, bottom=uwi, width=0.58, color=TEAL, label="Net Investment Income (NII)")
for i in range(len(YRS_11)):
    tot = uwi[i] + nii[i]
    pct_nii = nii[i] / tot * 100
    ax.text(i, tot + 14, f"${tot:,.0f}M\n({pct_nii:.0f}% NII)", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#222222")
ax.axvline(4.5, color=SLATE, ls="--", lw=1.1)
ax.set_ylim(0, 1080)
ax.set_xticks(x)
ax.set_xticklabels(YRS_11, rotation=25)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_ylabel("Pre-Tax Operating Earnings ($ Millions)")
ax.set_title("Dual Earnings Engine: Underwriting Profit & Rising NII Share (FY21A–FY31E)", color=NAVY, pad=10)
ax.legend(loc="upper left")
save_chart(fig, "chart_11_underwriting_income_vs_nii_mix.png", "Pre-Tax Operating Earnings Mix: Underwriting Income vs. NII (FY21A–FY31E)", "KNSL FY23/FY25 10-K, Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 12: Diluted Operating EPS & Operating ROE Trajectory (FY21A–FY31E)
# ------------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 5.1))
opeps = arr("is", "op_eps")
geps  = arr("is", "gaap_eps")
oproe = [v * 100 for v in arr("is", "op_roe")]
x = np.arange(len(YRS_11))
ax1.bar(x - 0.17, opeps, width=0.34, color=NAVY, label="Diluted Operating EPS (Non-GAAP, LHS)")
ax1.bar(x + 0.17, geps,  width=0.34, color=LBLUE, label="Diluted GAAP EPS (LHS)")
ax1.set_ylabel("Diluted EPS ($/share)")
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(x)
ax1.set_xticklabels(YRS_11, rotation=25)
ax1.set_ylim(0, 44)
ax1.axvline(4.5, color=SLATE, ls=":", lw=1.2)
ax1.set_title("Diluted EPS Compounding & Operating ROE Normalization (FY21A–FY31E)", color=NAVY, pad=10)

ax2 = ax1.twinx()
ax2.plot(x, oproe, color=AMBER, marker="o", lw=2.3, ms=6, label="Operating ROE (%, RHS)")
for i in [0, 2, 4, 5, 6, 10]:
    ax2.text(i, oproe[i] + 1.0, f"{oproe[i]:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=AMBER)
ax2.set_ylabel("Operating Return on Equity (%)")
ax2.set_ylim(10, 38)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2)
save_chart(fig, "chart_12_gaap_vs_operating_eps_roe.png", "Diluted Operating & GAAP EPS vs. Operating ROE (FY21A–FY31E)", "KNSL FY23/FY25 10-K, Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 13: BVPS Compounding & AOCI Pull-to-Par Evolution (FY21A–FY31E)
# ------------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 5.0))
bvps = arr("bs", "bvps")
aoci = arr("bs", "aoci")
x = np.arange(len(YRS_11))
ax1.bar(x, bvps, width=0.55, color=NAVY, label="Book Value Per Share (BVPS, LHS)")
for i, v in enumerate(bvps):
    ax1.text(i, v + 3, f"${v:.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
ax1.set_ylabel("Book Value Per Share ($/sh)")
ax1.set_ylim(0, 215)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(x)
ax1.set_xticklabels(YRS_11, rotation=25)
ax1.axvline(4.5, color=SLATE, ls=":", lw=1.2)
ax1.set_title("Book Value Per Share Compounding (~99.8% Tangible) & AOCI Pull-to-Par (FY21A–FY31E)", color=NAVY, pad=10)

ax2 = ax1.twinx()
ax2.plot(x, aoci, color=CORAL, marker="D", lw=2.0, ms=5.5, label="Accumulated Other Comp. Income / (Loss) ($M, RHS)")
ax2.axhline(0, color="#666666", ls="--", lw=0.9)
ax2.set_ylabel("AOCI ($ Millions)")
ax2.set_ylim(-240, 80)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left")
save_chart(fig, "chart_13_bvps_tbvps_compounding.png", "BVPS Compounding & AFS Fixed-Income AOCI Pull-to-Par (FY21A–FY31E)", "KNSL FY23/FY25 10-K, Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 14: Capital Allocation Inflection — Buybacks, Dividends & Operating Cash Flow
# ------------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 5.1))
bb  = [-v for v in arr("cf", "buybacks")]
div = [-v for v in arr("cf", "dividends")]
cfo = arr("cf", "cfo")
x = np.arange(len(YRS_11))
ax1.bar(x, bb,  width=0.55, color=NAVY, label="Share Repurchases ($M, LHS)")
ax1.bar(x, div, bottom=bb, width=0.55, color=TEAL, label="Common Cash Dividends ($M, LHS)")
for i in range(4, len(YRS_11)):
    tot = bb[i] + div[i]
    ax1.text(i, tot + 10, f"${tot:.0f}M", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax1.set_ylabel("Capital Returned to Stockholders ($M)")
ax1.set_ylim(0, 480)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax1.set_xticks(x)
ax1.set_xticklabels(YRS_11, rotation=25)
ax1.axvline(4.5, color=SLATE, ls=":", lw=1.2)
ax1.set_title("Capital Return Inflection: Accelerated Buybacks Funded by $1B+ Annual CFO", color=NAVY, pad=10)

ax2 = ax1.twinx()
ax2.plot(x, cfo, color=AMBER, marker="o", lw=2.2, ms=6, label="Operating Cash Flow — CFO ($M, RHS)")
ax2.set_ylabel("Operating Cash Flow ($M)")
ax2.set_ylim(0, 1450)
ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2.grid(False)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left")
save_chart(fig, "chart_14_capital_allocation_buyback_inflection.png", "Capital Return Inflection: Buybacks, Dividends & Operating Cash Flow (FY21A–FY31E)", "KNSL FY23/FY25 10-K, Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 15: Wholesale Broker Distribution Concentration & Underwriting Submission Funnel
# ------------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
brk_lbls = ["RSG Specialty\n(Ryan Specialty)", "AmWINS\nBrokerage", "CRC Commercial\nSolutions", "All Other Indep.\nBrokers", "Aspera\n(Owned)"]
brk_vals = [18.8, 17.1, 11.7, 51.2, 1.2]
brk_cols = [NAVY, BLUE, TEAL, LBLUE, AMBER]
ax1.barh(np.arange(len(brk_lbls)), brk_vals, color=brk_cols, height=0.6)
for i, v in enumerate(brk_vals):
    ax1.text(v + 0.8, i, f"{v:.1f}%", va="center", fontsize=8.8, fontweight="bold", color="#222222")
ax1.set_yticks(np.arange(len(brk_lbls)))
ax1.set_yticklabels(brk_lbls, fontsize=8.5)
ax1.invert_yaxis()
ax1.set_xlim(0, 62)
ax1.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax1.set_title("FY2025 Wholesale Broker Mix\n(Top 3 = 47.6% of GWP | 0% MGA)", color=NAVY, fontsize=11)

fn_lbls = ["Total Submissions\n(incl. Unsolicited)", "Solicited\nSubmissions", "Total Quotes\nIssued (72%)", "Policies Bound\n(7.6% Bind Rate)"]
fn_vals = [988, 751, 711, 75]
fn_cols = [LBLUE, BLUE, NAVY, TEAL]
ax2.bar(np.arange(len(fn_lbls)), fn_vals, color=fn_cols, width=0.56)
for i, v in enumerate(fn_vals):
    ax2.text(i, v + 22, f"{v:,}K", ha="center", va="bottom", fontsize=9, fontweight="bold", color=fn_cols[i])
ax2.set_xticks(np.arange(len(fn_lbls)))
ax2.set_xticklabels(fn_lbls, fontsize=8)
ax2.set_ylim(0, 1150)
ax2.set_ylabel("Annual Volume (Thousands)")
ax2.set_title("FY2025 Proprietary Tech Underwriting Funnel\n(~340 Underwriters | 100% Richmond HQ)", color=NAVY, fontsize=11)
save_chart(fig, "chart_15_wholesale_broker_concentration.png", "FY2025 Wholesale Broker Concentration & Underwriting Submission Funnel", "KNSL FY2025 Form 10-K (Item 1, pp. 5–6)")

# ------------------------------------------------------------------------------
# CHART 16: Reinsurance Program & Capitalization Cushion (NWP / Equity Ratio)
# ------------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
# Left: NWP / Stockholders' Equity ratio (FY21A–FY31E) vs Target 0.86x
nwp_eq = arr("bs", "nwp_to_eq")
x = np.arange(len(YRS_11))
ax1.bar(x, nwp_eq, width=0.58, color=[NAVY if i < 5 else BLUE for i in range(11)])
ax1.axhline(0.86, color=CORAL, ls="--", lw=1.5, label="Target Capital Ratio (0.86x)")
ax1.axhline(1.00, color=AMBER, ls=":", lw=1.3, label="Traditional P&C 1:1 Benchmark")
ax1.set_xticks(x)
ax1.set_xticklabels([y.replace("FY", "'") for y in YRS_11], fontsize=8)
ax1.set_ylim(0, 1.45)
ax1.set_ylabel("NWP / Stockholders' Equity (x)")
ax1.set_title("Conservative Capitalization Ratio\n(A.M. Best 'A' Excellent Cushion)", color=NAVY, fontsize=11)
ax1.legend(loc="upper right", fontsize=8)

# Right: Top Reinsurers Credit Profile ($M Recoverable at YE2025)
reins_nm = ["Munich Re (A+)", "General Re (A++)", "Swiss Re (A+)", "SCOR Re (A)", "Hannover Re (A+)", "Arch Re (A+)", "Odyssey Re (A+)"]
reins_v  = [95.8, 46.3, 37.9, 30.8, 24.6, 23.8, 23.0]
ax2.barh(np.arange(len(reins_nm)), reins_v, color=TEAL, height=0.62)
for i, v in enumerate(reins_v):
    ax2.text(v + 1.5, i, f"${v:.1f}M", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax2.set_yticks(np.arange(len(reins_nm)))
ax2.set_yticklabels(reins_nm, fontsize=8.5)
ax2.invert_yaxis()
ax2.set_xlim(0, 118)
ax2.set_xlabel("Reinsurance Recoverable ($M)")
ax2.set_title("Top 7 Reinsurers (100% Rated A- or Better)\n2026 Cat Tower: $400M xs $100M XOL", color=NAVY, fontsize=11)
save_chart(fig, "chart_16_reinsurance_tower_retention.png", "Capitalization Cushion (NWP/Equity) & Top Reinsurer Credit Profile", "KNSL FY2025 Form 10-K (p. 9), Q3 2026 10-Q (p. 47), Analyst Model")

# ------------------------------------------------------------------------------
# CHART 17: Specialty P&C Peer Valuation — P/BV vs. ROE Scatter & OLS Regression
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.2, 5.3))
peer_tkrs = ["WRB", "RLI", "PLMR", "SKWD", "MKL", "ACGL", "CB", "PGR", "SIGI"]
roes = np.array([PEERS[t]["roe"] for t in peer_tkrs])
pbvs = np.array([PEERS[t]["pbv"] for t in peer_tkrs])

# OLS fit from model_summary
slope = MODEL["valuation_methods"]["justified_pbv"]["ols_slope"]
inter = MODEL["valuation_methods"]["justified_pbv"]["ols_int"]
r2    = MODEL["valuation_methods"]["justified_pbv"]["ols_r2"]
x_line = np.linspace(8, 36, 100)
y_line = inter + slope * (x_line / 100.0)

ax.plot(x_line, y_line, color=NAVY, ls="--", lw=1.8, label=f"9-Peer OLS Fit: P/BV = {inter:.2f} + {slope:.1f}×ROE (R² = {r2*100:.1f}%)")
ax.scatter(roes, pbvs, s=85, color=BLUE, edgecolor="white", linewidth=1.2, zorder=4, label="Specialty P&C / E&S Peers (9)")
for t, rx, py in zip(peer_tkrs, roes, pbvs):
    dx, dy = (0.5, 0.12) if t not in ("ACGL", "SIGI") else (0.5, -0.22)
    ax.annotate(f"{t} ({py:.2f}x)", (rx, py), xytext=(rx + dx, py + dy), fontsize=8.5, fontweight="bold", color="#333333")

# Plot KNSL Current (Q3'26 P/BV 4.88x vs 25.6% 9M26 Op ROE) AND KNSL FY27E Model Target (3.81x vs 23.3% FY27E Op ROE)
ax.scatter([25.6], [4.88], s=140, color=CORAL, marker="*", zorder=6, label="KNSL Current ($416.04: 4.88x P/BV | 25.6% 9M26 Op ROE)")
ax.scatter([23.3], [3.81], s=110, color=GREEN, marker="D", zorder=6, label="KNSL At $394 Target (3.81x FY27E BV | 23.3% FY27E Op ROE)")
ax.annotate("KNSL Current (4.88x)", (25.6, 4.88), xytext=(26.2, 4.95), fontsize=9, fontweight="bold", color=CORAL)
ax.annotate("KNSL Target (3.81x FY27E)", (23.3, 3.81), xytext=(24.2, 3.45), fontsize=8.5, fontweight="bold", color=GREEN,
            arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.0))

ax.set_xlim(7, 36)
ax.set_ylim(0.8, 5.5)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.1f}x"))
ax.set_xlabel("Return on Equity (ROE, %)")
ax.set_ylabel("Price / Book Value (P/BV, x)")
ax.set_title("Specialty P&C Valuation Matrix: P/BV vs. Return on Equity (2026-11-27)", color=NAVY, pad=10)
ax.legend(loc="upper left", fontsize=8.2)
save_chart(fig, "chart_17_peer_pbv_vs_roe_regression.png", "Specialty P&C Peer P/BV vs. ROE OLS Regression & KNSL Positioning", "Yahoo Finance (2026-11-27), KNSL Q3 2026 10-Q, Analyst Model")

# ------------------------------------------------------------------------------
# CHART 18: Specialty P&C Peer Forward P/E Benchmarking
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.2, 4.9))
pe_list = [(t, PEERS[t]["forward_pe"]) for t in peer_tkrs] + [("KNSL\n(Model FY27E)", 416.04 / MODEL["is"]["op_eps"]["FY27E"])]
pe_list.sort(key=lambda z: z[1], reverse=True)
plbls = [z[0] for z in pe_list]
pvals = [z[1] for z in pe_list]
pcols = [CORAL if "KNSL" in z[0] else (NAVY if z[0] in ("RLI", "WRB", "PLMR") else BLUE) for z in pe_list]
med_pe = np.median([PEERS[t]["forward_pe"] for t in peer_tkrs])
ax.bar(np.arange(len(pe_list)), pvals, color=pcols, width=0.62)
ax.axhline(med_pe, color=AMBER, ls="--", lw=1.7, label=f"9-Peer Median Fwd P/E ({med_pe:.1f}x)")
ax.axhline(17.5, color=TEAL, ls=":", lw=1.5, label="Applied KNSL Base Target Multiple (17.5x)")
for i, v in enumerate(pvals):
    ax.text(i, v + 0.4, f"{v:.1f}x", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#222222")
ax.set_xticks(np.arange(len(pe_list)))
ax.set_xticklabels(plbls, fontsize=8.5)
ax.set_ylim(0, 29.5)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
ax.set_ylabel("Forward Price / Earnings (x)")
ax.set_title("Specialty P&C Peer Forward P/E Multiples (as of 2026-11-27)", color=NAVY, pad=10)
ax.legend(loc="upper right")
save_chart(fig, "chart_18_peer_forward_pe_benchmark.png", "Specialty P&C Peer Forward P/E Multiple Benchmarking", "Yahoo Finance Consensus Forward EPS (2026-11-27); KNSL Model FY27E Op. EPS")

# ------------------------------------------------------------------------------
# CHART 28 (CORE PRIORITY): DCF / Equity DDM 5x5 Two-Way Sensitivity Heatmap
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.8, 5.2))
sens = MODEL["sensitivity"]
grid = np.array(sens["grid"])
ke_lbls = [f"{v*100:.2f}%" for v in sens["ke_vals"]]
g_lbls  = [f"{v*100:.2f}%" for v in sens["g_vals"]]
sns.heatmap(
    grid, annot=True, fmt=".1f", cmap="RdYlGn", center=MODEL["headline"]["price"],
    xticklabels=g_lbls, yticklabels=ke_lbls, linewidths=0.8, linecolor="white",
    cbar_kws={"label": "Implied Share Price (USD) — Centered on Current Price ($416.04)"},
    annot_kws={"size": 10.5, "weight": "bold"}, ax=ax
)
# Highlight Base center cell (2,2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", labelpad=8)
ax.set_ylabel("Cost of Equity Discount Rate (Ke)", fontweight="bold", labelpad=8)
ax.set_title("Excess-Capital Equity DDM Sensitivity ($/sh): Ke vs. Terminal g", color=NAVY, pad=12, fontsize=11.5)
save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "[CORE] Excess-Capital Equity DDM 5x5 Two-Way Sensitivity Heatmap (Ke vs. g)", "KNSL Financial Model (DCF!B66:F70); Base Case Center = $423.40 (Ke=9.34%, g=4.00%)")

# ------------------------------------------------------------------------------
# CHART 32 (CORE PRIORITY): Valuation Football Field
# ------------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 5.6))
vm = MODEL["valuation_methods"]
ff_rows = [
    ("Excess-Capital Equity DDM\n(50% Wt | ±50bps Ke, ±25bps g)", vm["ddm_perp"]["low"], vm["ddm_perp"]["base"], vm["ddm_perp"]["high"], NAVY),
    ("Justified P/BV vs. Op. ROE\n(25% Wt | 50% Gordon / 50% OLS)", vm["justified_pbv"]["low"], vm["justified_pbv"]["base"], vm["justified_pbv"]["high"], BLUE),
    ("Forward P/E Trading Comps\n(25% Wt | 15.5x–19.5x FY27E)", vm["fwd_pe"]["low"], vm["fwd_pe"]["base"], vm["fwd_pe"]["high"], TEAL),
    ("Cross-Check: DDM Exit P/E\n(0% Wt | 16.5x FY31E NI ±8%)", vm["exit_pe_cc"]["low"], vm["exit_pe_cc"]["base"], vm["exit_pe_cc"]["high"], SLATE),
    ("Cross-Check: Residual Income\n(0% Wt | EOY at Ke ±8%)", vm["residual_inc_cc"]["low"], vm["residual_inc_cc"]["base"], vm["residual_inc_cc"]["high"], SLATE),
    ("Scenario Range (Bear–Bull)\n(25% / 50% / 25% Prob.-Wtd)", 286.06, MODEL["headline"]["prob_wtd_ev"], 509.46, PURPLE),
    ("52-Week NYSE Trading Range\n(Reference | 2025–2026)", MODEL["headline"]["wk52_low"], MODEL["headline"]["price"], MODEL["headline"]["wk52_high"], LBLUE),
]
yp = np.arange(len(ff_rows))
for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
    ax.barh(i, hi - lo, left=lo, height=0.50, color=col, alpha=0.84, edgecolor="white")
    ax.plot(mid, i, marker="D", color="white", markeredgecolor="#111111", ms=6.5, zorder=5)
    ax.text(lo - 5, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color="#222222")
    ax.text(hi + 5, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color="#222222")
    ax.text(mid, i - 0.32, f"${mid:.0f}", va="bottom", ha="center", fontsize=7.8, fontweight="bold", color=col)

ax.axvline(MODEL["headline"]["price"], color=CORAL, ls="--", lw=1.9, label=f"Current Price: ${MODEL['headline']['price']:.2f} (2026-11-27)")
ax.axvline(MODEL["headline"]["target_rounded"], color=GREEN, ls="-", lw=2.0, label=f"12M Blended Target: ${MODEL['headline']['target_rounded']:.0f} (HOLD, {MODEL['headline']['implied_return']*100:+.1f}%)")
ax.set_yticks(yp)
ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.5)
ax.invert_yaxis()
ax.set_xlim(235, 565)
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_xlabel("Implied Common Equity Value Per Share (USD)")
ax.set_title("Kinsale Capital Group (NYSE: KNSL) — Multi-Methodology Valuation Football Field", color=NAVY, pad=28)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.08), ncol=2, fontsize=8.6)
save_chart(fig, "chart_32_valuation_football_field.png", "[CORE] Multi-Methodology Valuation Football Field", "KNSL Financial Model (Valuation Summary!A6:D12), Yahoo Finance (2026-11-27)")

# Write chart_index.txt
INDEX_LINES.extend([
    "",
    "=" * 95,
    "OMITTED NON-DISCLOSED CHARTS (NO-FABRICATION COMPLIANCE):",
    "- Customer/Policy Cohort Retention Curves & LTV/CAC: Not disclosed in SEC 10-K/10-Q filings (P&C insurer).",
    "- International / Non-U.S. Revenue Mix: Omitted — Kinsale operates 100% in U.S. (50 states + DC/PR/USVI).",
    "- Precedent M&A Deal Comps: Omitted — Pure-play organic E&S compounder; M&A is not an active catalyst.",
    f"Total Charts Generated: 20 PNG files at 300 DPI.",
])
(CHART_DIR / "chart_index.txt").write_text("\n".join(INDEX_LINES) + "\n")
print("Wrote chart_index.txt (20 charts)")
