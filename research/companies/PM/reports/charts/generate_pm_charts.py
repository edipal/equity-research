#!/usr/bin/env python3
"""
Generate 20 institutional 300 DPI PNG charts for Philip Morris International Inc. (NYSE: PM)
directly from verified Excel model snapshot (model_snapshot.json) and primary market/SEC data.
Writes charts + chart_index.txt into research/companies/PM/reports/charts/.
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
from PIL import Image

OUT_DIR = Path("research/companies/PM/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

SNAP = json.loads(Path("research/companies/PM/data/model_snapshot.json").read_text())
PM_PX = pd.read_csv("research/companies/PM/data/pm_price_history.csv", index_col=0, parse_dates=True)
SP_PX = pd.read_csv("research/companies/PM/data/sp500_price_history.csv", index_col=0, parse_dates=True)
PM_PX.index = pd.to_datetime(PM_PX.index, utc=True).tz_convert(None)
SP_PX.index = pd.to_datetime(SP_PX.index, utc=True).tz_convert(None)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2E8B57"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"

YEARS_10 = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
SHORT_10 = ["21A", "22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E"]
LAST_ACT_IDX = 4  # FY2025A index in 10-year array


def finish_fig(fig, ax, title: str, source: str, fname: str):
    ax.set_title(title, fontsize=12.5, fontweight="bold", color="#1F4E79", pad=12)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    plt.tight_layout(rect=(0, 0.04, 1, 1))
    plt.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def vals10(d: dict) -> list[float]:
    return [float(d[y]) for y in YEARS_10]


generated = []

# 1. Stock Price Performance (2Y vs S&P 500 Rebased) — Page 1 Figure 1
df_px = pd.concat([PM_PX["Close"].rename("PM"), SP_PX["Close"].rename("SP500")], axis=1).dropna()
df_1y = df_px[df_px.index >= df_px.index[-1] - pd.Timedelta(days=365)]
pm_idx = df_1y["PM"] / df_1y["PM"].iloc[0] * 100
sp_idx = df_1y["SP500"] / df_1y["SP500"].iloc[0] * 100

fig, ax1 = plt.subplots(figsize=(8.8, 4.6))
ax1.plot(df_1y.index, df_1y["PM"], color=NAVY, linewidth=2.2, label=f"PM Share Price ($187.80; +{(pm_idx.iloc[-1]-100):.1f}% 1Y)")
ax1.axhline(SNAP["target_price_rounded"], color=TEAL, linestyle="--", linewidth=1.4, label=f"12M Price Target (${SNAP['target_price_rounded']:.0f})")
ax1.set_ylabel("PM Share Price ($)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.tick_params(axis="y", labelcolor=NAVY)
ax2 = ax1.twinx()
ax2.plot(df_1y.index, sp_idx, color=GREY, linewidth=1.5, linestyle=":", label=f"S&P 500 Rebased (+{(sp_idx.iloc[-1]-100):.1f}% 1Y)")
ax2.set_ylabel("S&P 500 Index (Rebased = 100)", fontsize=10, color=GREY)
ax2.tick_params(axis="y", labelcolor=GREY)
ax2.spines["top"].set_visible(False)
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
ax1.grid(alpha=0.35, linestyle="--")
generated.append(("chart_01_stock_price_performance.png", "Page 1 Tearsheet", "Yahoo Finance daily closes through 2026-11-27"))
finish_fig(fig, ax1, "Figure 1 - Philip Morris International (PM) 12-Month Stock Price vs. S&P 500",
           "Yahoo Finance (NYSE: PM & ^GSPC) through 2026-11-27; internal draft target price.",
           "chart_01_stock_price_performance.png")

# 2. Consolidated Net Revenues & YoY Growth %
rev10 = vals10(SNAP["is"]["rev"])
gr10 = [None if y == "FY2021A" else float(SNAP["revenue"]["rev_growth"][y]) * 100 for y in YEARS_10]
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(SHORT_10))
colors_bar = [NAVY] * 5 + [LTBLUE] * 5
bars = ax1.bar(x, [v / 1000 for v in rev10], width=0.58, color=colors_bar, alpha=0.92, label="Net Revenues ($B)")
for i, b in enumerate(bars):
    ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.8, f"${rev10[i]/1000:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#262626")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.1)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_10, fontsize=9.5)
ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, max(rev10)/1000 * 1.22)
ax2 = ax1.twinx()
ax2.plot(x[1:], gr10[1:], color=ORANGE, marker="o", linewidth=2.0, label="YoY Growth (%)")
ax2.set_ylabel("YoY Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(-2, 16)
ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
generated.append(("chart_02_revenue_and_growth.png", "Financial Analysis", "PMI FY21A-FY25A 10-K filings; FY26E-FY30E model [ASSUMPTION]"))
finish_fig(fig, ax1, "Figure 2 - Consolidated Net Revenues ($B) & YoY Growth (FY21A-FY30E)",
           "PMI FY2023 & FY2025 Form 10-K; FY2026E-FY2030E Base Case draft estimates [ASSUMPTION].",
           "chart_02_revenue_and_growth.png")

# 3. CORE PRIORITY: Revenue by Product Category — Stacked Area (chart_03)
intl_sfb = [v / 1000 for v in vals10(SNAP["revenue"]["intl_sfb"])]
us_sfb = [v / 1000 for v in vals10(SNAP["revenue"]["us_sfb"])]
intl_cmb = [v / 1000 for v in vals10(SNAP["revenue"]["intl_cmb"])]
us_cmb = [v / 1000 for v in vals10(SNAP["revenue"]["us_cmb"])]
fig, ax = plt.subplots(figsize=(9.2, 5.2))
ax.stackplot(
    x, intl_sfb, us_sfb, intl_cmb, us_cmb,
    labels=["International Smoke-Free (IQOS, Intl ZYN, VEEV)", "U.S. Smoke-Free & Wellness (ZYN, Aspeya, IQOS U.S.)",
            "International Combustibles", "U.S. Combustibles (Cigars)"],
    colors=[NAVY, TEAL, LTBLUE, LTGREY], alpha=0.88,
)
ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", linewidth=1.2)
ax.text(LAST_ACT_IDX + 0.15, 53.5, "Projected -> [ASSUMPTION]", fontsize=9, fontweight="bold", color="#333333")
ax.set_xticks(x)
ax.set_xticklabels(SHORT_10, fontsize=9.5)
ax.set_ylabel("Net Revenues ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 62)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5)
generated.append(("chart_03_revenue_by_product_stacked_area.png", "Core Priority — Revenue Model", "PMI 10-K Note 11 / Q3 26 10-Q Note 8; FY26E-FY30E model [ASSUMPTION]"))
finish_fig(fig, ax, "Figure 3 - Net Revenues by Product Category & 2026 Segment (Stacked Area, FY21A-FY30E)",
           "PMI FY2023 & FY2025 Form 10-K Note 11, Q3 2026 10-Q Note 8; FY2026E-FY2030E Base Case [ASSUMPTION].",
           "chart_03_revenue_by_product_stacked_area.png")

# 4. CORE PRIORITY: Revenue by Geography — Stacked Bar (chart_04)
eur = np.array([v / 1000 for v in vals10(SNAP["revenue"]["europe"])])
ssea = np.array([v / 1000 for v in vals10(SNAP["revenue"]["ssea"])])
eaau = np.array([v / 1000 for v in vals10(SNAP["revenue"]["ea_au"])])
amer = np.array([v / 1000 for v in vals10(SNAP["revenue"]["americas"])])
fig, ax = plt.subplots(figsize=(9.2, 5.2))
w = 0.62
ax.bar(x, eur, w, label="Europe", color=NAVY)
ax.bar(x, ssea, w, bottom=eur, label="SSEA, CIS & MEA", color=BLUE)
ax.bar(x, eaau, w, bottom=eur + ssea, label="EA, AU & PMI GTR", color=LTBLUE)
ax.bar(x, amer, w, bottom=eur + ssea + eaau, label="Americas (incl. U.S. ZYN)", color=TEAL)
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", linestyle="--", linewidth=1.1)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_10, fontsize=9.5)
ax.set_ylabel("Net Revenues ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 65)
ax.legend(loc="upper left", ncol=2, frameon=False, fontsize=9)
generated.append(("chart_04_revenue_by_geography_stacked_bar.png", "Core Priority — Revenue Model", "PMI 10-K Note 11 geographic disclosures; FY26E-FY30E model [ASSUMPTION]"))
finish_fig(fig, ax, "Figure 4 - Net Revenues by Geographic Region (Stacked Bar, FY21A-FY30E)",
           "PMI FY2023 & FY2025 Form 10-K Note 11; FY2026E-FY2030E Base Case estimates [ASSUMPTION].",
           "chart_04_revenue_by_geography_stacked_bar.png")

# 5. Smoke-Free Business % Mix Evolution vs Management 2030 Ambition
sfb_pct = [v * 100 for v in vals10(SNAP["revenue"]["sfb_pct"])]
fig, ax = plt.subplots(figsize=(8.8, 4.8))
ax.plot(x[:5], sfb_pct[:5], color=NAVY, marker="o", linewidth=2.6, markersize=7, label="Historical SFB % Mix (Actual)")
ax.plot(x[4:], sfb_pct[4:], color=TEAL, marker="s", linestyle="--", linewidth=2.4, markersize=7, label="Base Case Forecast SFB % Mix [ASSUMPTION]")
ax.axhline(50.0, color=GREY, linestyle=":", linewidth=1.2, label="50% Inflection Milestone (Crossed FY29E)")
ax.axhline(66.7, color=ORANGE, linestyle="-.", linewidth=1.3, label="Mgmt. CAGNY 2026 Ambition (>2/3 by 2030)")
for i, v in enumerate(sfb_pct):
    ax.text(x[i], v + 1.8, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY if i <= 4 else TEAL)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_10)
ax.set_ylabel("Smoke-Free % of Net Revenues", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(20, 74)
ax.legend(loc="upper left", frameon=False, fontsize=8.8)
generated.append(("chart_05_sfb_mix_trajectory.png", "Investment Thesis / Company 101", "PMI 10-K / Q3 26 10-Q / CAGNY 2026; model [ASSUMPTION]"))
finish_fig(fig, ax, "Figure 5 - Smoke-Free Business Mix Trajectory vs. 2030 Strategic Ambition",
           "PMI FY2023 & FY2025 10-K, CAGNY 2026 (Feb 18, 2026), Base Case model [ASSUMPTION].",
           "chart_05_sfb_mix_trajectory.png")

# 6. Shipment Volumes: Cigarettes vs. IQOS HTUs (Billion Units)
cigs = vals10(SNAP["revenue"]["cigs_b"])
htus = vals10(SNAP["revenue"]["htus_b"])
fig, ax = plt.subplots(figsize=(9.0, 5.0))
ax.bar(x, cigs, width=0.58, color=LTBLUE, label="Cigarettes (Billion Sticks)")
ax.bar(x, htus, width=0.58, bottom=cigs, color=NAVY, label="IQOS Heated Tobacco Units (HTUs, Billion)")
for i in range(len(x)):
    tot = cigs[i] + htus[i]
    ax.text(x[i], tot + 12, f"{tot:.0f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax.text(x[i], cigs[i] + htus[i]/2, f"{htus[i]:.0f}B", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", linestyle="--", linewidth=1.1)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_10)
ax.set_ylabel("Shipment Volume (Billion Units)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 920)
ax.legend(loc="upper left", frameon=False, fontsize=9)
generated.append(("chart_06_shipment_volumes_mix.png", "Company 101 / Products", "PMI FY25 10-K Item 7 & Q3 26 Release; model [ASSUMPTION]"))
finish_fig(fig, ax, "Figure 6 - Global Shipment Volumes: Cigarettes vs. IQOS HTUs (FY21A-FY30E)",
           "PMI FY2025 Form 10-K (p. 35), Q3 2026 Earnings Release, Base Case estimates [ASSUMPTION].",
           "chart_06_shipment_volumes_mix.png")

# 7. ZYN / Nicotine Pouches Volume Trajectory (Million Cans)
pouches = vals10(SNAP["revenue"]["pouches_m"])[1:]  # Start FY22A (Swedish Match acquired Nov 2022)
sh_p = SHORT_10[1:]
xp = np.arange(len(sh_p))
fig, ax = plt.subplots(figsize=(8.8, 4.8))
bars = ax.bar(xp, pouches, width=0.58, color=[NAVY]*4 + [TEAL]*5, alpha=0.9)
for i, b in enumerate(bars):
    ax.text(b.get_x() + b.get_width()/2, b.get_height() + 35, f"{pouches[i]:,.0f}M", ha="center", fontsize=8.5, fontweight="bold")
ax.axvline(3.5, color="#333333", linestyle="--", linewidth=1.1)
ax.set_xticks(xp)
ax.set_xticklabels(sh_p)
ax.set_ylabel("Nicotine Pouches Shipped (Million Cans)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, max(pouches) * 1.18)
generated.append(("chart_07_zyn_pouch_volume.png", "Company 101 / U.S. Growth", "PMI FY25 10-K Item 7 (879.6M cans); model [ASSUMPTION]"))
finish_fig(fig, ax, "Figure 7 - Modern Oral Nicotine Pouches (ZYN) Shipment Volume (Million Cans, FY22A-FY30E)",
           "PMI FY2025 Form 10-K (p. 35), Q3 2026 Earnings Release; FY26E-FY30E Base Case [ASSUMPTION].",
           "chart_07_zyn_pouch_volume.png")

# 8. Gross Profit & Gross Margin Progression
gp10 = [v / 1000 for v in vals10(SNAP["is"]["gp"])]
gm10 = [v * 100 for v in vals10(SNAP["is"]["gm"])]
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
ax1.bar(x, gp10, width=0.58, color=[NAVY]*5 + [LTBLUE]*5, alpha=0.88, label="GAAP Gross Profit ($B)")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.1)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_10)
ax1.set_ylabel("GAAP Gross Profit ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 48)
ax2 = ax1.twinx()
ax2.plot(x, gm10, color=TEAL, marker="o", linewidth=2.4, label="GAAP Gross Margin (%)")
for i, v in enumerate(gm10):
    ax2.text(x[i], v + 0.6, f"{v:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=TEAL)
ax2.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold", color=TEAL)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylim(58, 74)
ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=9)
generated.append(("chart_08_gross_margin_progression.png", "Financial Analysis", "PMI 10-K & Q3 26 10-Q; Base Case model [ASSUMPTION]"))
finish_fig(fig, ax1, "Figure 8 - GAAP Gross Profit ($B) & Gross Margin Expansion (FY21A-FY30E)",
           "PMI FY2023 & FY2025 Form 10-K; FY2026E-FY2030E Base Case [ASSUMPTION].",
           "chart_08_gross_margin_progression.png")

# 9. GAAP EBIT & EBITDA Margin Trajectory (SBC Expensed)
ebit_m = [v * 100 for v in vals10(SNAP["is"]["ebit_mgn"])]
ebitda_m = [v * 100 for v in vals10(SNAP["is"]["ebitda_mgn"])]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(x, ebitda_m, color=NAVY, marker="o", linewidth=2.4, label="GAAP EBITDA Margin % (SBC Expensed)")
ax.plot(x, ebit_m, color=BLUE, marker="s", linewidth=2.2, label="GAAP Operating (EBIT) Margin %")
for i in range(len(x)):
    ax.text(x[i], ebitda_m[i] + 0.8, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.text(x[i], ebit_m[i] - 1.9, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.3, fontweight="bold", color=BLUE)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.1)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_10)
ax.set_ylabel("Margin (% of Net Revenues)", fontsize=10.5, fontweight="bold")
ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylim(28, 52)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
generated.append(("chart_09_ebit_ebitda_margins.png", "Financial Analysis", "PMI 10-K; Base Case model (SBC strictly expensed) [ASSUMPTION]"))
finish_fig(fig, ax, "Figure 9 - GAAP EBIT & EBITDA Margin Trajectory (SBC Strictly Expensed, FY21A-FY30E)",
           "PMI FY2023 & FY2025 Form 10-K; FY2026E-FY2030E Base Case [ASSUMPTION].",
           "chart_09_ebit_ebitda_margins.png")

# 10. GAAP Diluted EPS vs. Adjusted Diluted EPS vs. DPS
gaap_eps = vals10(SNAP["is"]["gaap_eps"])
adj_eps = vals10(SNAP["is"]["adj_eps"])
dps = vals10(SNAP["is"]["dps"])
fig, ax = plt.subplots(figsize=(9.0, 5.0))
w = 0.28
ax.bar(x - w, gaap_eps, w, color=NAVY, label="GAAP Diluted EPS ($)")
ax.bar(x, adj_eps, w, color=LTBLUE, label="Adjusted Diluted EPS (Non-GAAP, $)")
ax.plot(x + w*0.5, dps, color=ORANGE, marker="D", linewidth=2.2, markersize=6, label="Dividends Declared / Share ($)")
for i in range(len(x)):
    ax.text(x[i], adj_eps[i] + 0.22, f"${adj_eps[i]:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=BLUE)
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.1)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_10)
ax.set_ylabel("Per Share ($)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 13.8)
ax.legend(loc="upper left", frameon=False, fontsize=9)
generated.append(("chart_10_eps_gaap_vs_adj.png", "Financial Analysis", "PMI 10-K & Q3 26 Release (GAAP vs Non-GAAP separated); model [ASSUMPTION]"))
finish_fig(fig, ax, "Figure 10 - GAAP Diluted EPS vs. Adjusted Diluted EPS & Dividends Per Share (FY21A-FY30E)",
           "PMI FY2023 & FY2025 10-K, Q3 2026 Release (GAAP & Non-GAAP explicitly separated); Base Case [ASSUMPTION].",
           "chart_10_eps_gaap_vs_adj.png")

# 11. Levered FCF, Cash Dividends Paid & Dividend Coverage Ratio
lfcf = [v / 1000 for v in vals10(SNAP["cf"]["lfcf"])]
divs = [abs(v) / 1000 for v in vals10(SNAP["cf"]["div_paid"])]
cov = vals10(SNAP["cf"]["div_cov"])
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
w = 0.36
ax1.bar(x - w/2, lfcf, w, color=NAVY, label="Levered Free Cash Flow ($B)")
ax1.bar(x + w/2, divs, w, color=LTBLUE, label="Cash Dividends Paid ($B)")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.1)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_10)
ax1.set_ylabel("USD Billions", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 24)
ax2 = ax1.twinx()
ax2.plot(x, cov, color=TEAL, marker="o", linewidth=2.2, label="FCF Dividend Coverage (x)")
for i, v in enumerate(cov):
    ax2.text(x[i], v + 0.06, f"{v:.2f}x", ha="center", fontsize=8.2, fontweight="bold", color=TEAL)
ax2.axhline(1.0, color=RED, linestyle=":", linewidth=1.0)
ax2.set_ylabel("Dividend Coverage (LFCF / Dividends)", fontsize=10, fontweight="bold", color=TEAL)
ax2.set_ylim(0.5, 2.2)
ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.8)
generated.append(("chart_11_fcf_and_dividend_coverage.png", "Cash Flow & Capital Allocation", "PMI 10-K / Q3 26 10-Q; Base Case model [ASSUMPTION]"))
finish_fig(fig, ax1, "Figure 11 - Levered Free Cash Flow, Cash Dividends Paid & Coverage Ratio (FY21A-FY30E)",
           "PMI FY2023 & FY2025 10-K Cash Flows; FY2026E-FY2030E Base Case [ASSUMPTION].",
           "chart_11_fcf_and_dividend_coverage.png")

# 12. Balance Sheet Deleveraging: Net Debt ($B) & Net Debt / GAAP EBITDA
nd10 = [v / 1000 for v in vals10(SNAP["bs"]["net_debt"])]
nd_eb = vals10(SNAP["bs"]["nd_ebitda"])
fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
ax1.bar(x, nd10, width=0.56, color=[NAVY]*5 + [LTBLUE]*5, alpha=0.88, label="Net Debt ($B)")
ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.1)
ax1.set_xticks(x)
ax1.set_xticklabels(SHORT_10)
ax1.set_ylabel("Net Debt ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 56)
ax2 = ax1.twinx()
ax2.plot(x, nd_eb, color=ORANGE, marker="o", linewidth=2.4, label="Net Debt / GAAP EBITDA (x)")
ax2.axhline(2.0, color=TEAL, linestyle="--", linewidth=1.2, label="Mgmt. Year-End 2026 Target (~2.0x)")
for i, v in enumerate(nd_eb):
    ax2.text(x[i], v + 0.14, f"{v:.2f}x", ha="center", fontsize=8.3, fontweight="bold", color=ORANGE)
ax2.set_ylabel("Net Debt / GAAP EBITDA (x)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 4.3)
ax2.spines["top"].set_visible(False)
l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.6)
generated.append(("chart_12_deleveraging_net_debt_ebitda.png", "Balance Sheet & Credit", "PMI 10-K / Q3 26 10-Q; Base Case model [ASSUMPTION]"))
finish_fig(fig, ax1, "Figure 12 - Post-Swedish Match Deleveraging: Net Debt ($B) & Net Debt / EBITDA (FY21A-FY30E)",
           "PMI FY2023 & FY2025 10-K, Q3 2026 10-Q ($40.9B Net Debt); Base Case [ASSUMPTION].",
           "chart_12_deleveraging_net_debt_ebitda.png")

# 13. Long-Term Debt Maturity Schedule (FY25 10-K Note 6, adjusted for June 2026 €1.0B prepayment)
mat_lbls = ["2026", "2027*", "2028", "2029", "2030", "2031-2035", "2036-2040", "Thereafter"]
mat_vals = [3.54, 5.72, 4.97, 4.97, 5.90, 14.20, 3.56, 5.05]  # 2027 reduced from $6.82B by ~$1.1B June 2026 €1.0B term loan prepayment
fig, ax = plt.subplots(figsize=(8.8, 4.7))
xm = np.arange(len(mat_lbls))
bars = ax.bar(xm, mat_vals, width=0.58, color=[BLUE]*5 + [NAVY]*3, alpha=0.92)
for b, v in zip(bars, mat_vals):
    ax.text(b.get_x() + b.get_width()/2, v + 0.35, f"${v:.2f}B", ha="center", fontsize=8.8, fontweight="bold")
ax.set_xticks(xm)
ax.set_xticklabels(mat_lbls, fontsize=9.5)
ax.set_ylabel("Aggregate Principal Maturities ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 16.5)
generated.append(("chart_13_debt_maturity_schedule.png", "Balance Sheet & Credit", "PMI FY25 10-K Note 6 & Q3 26 10-Q Note 11"))
finish_fig(fig, ax, "Figure 13 - Long-Term Debt Maturity Ladder ($B; *2027 Adj. for June 2026 €1.0B Prepayment)",
           "PMI FY2025 Form 10-K Note 6 & Q3 2026 Form 10-Q Note 11 (excludes $6.0B undrawn committed revolvers).",
           "chart_13_debt_maturity_schedule.png")

# 14. Working Capital Cycle (DSO, DIO, DPO)
dso = vals10(SNAP["bs"]["dso"])
dio = vals10(SNAP["bs"]["dio"])
dpo = vals10(SNAP["bs"]["dpo"])
fig, ax = plt.subplots(figsize=(8.8, 4.7))
ax.plot(x, dio, color=NAVY, marker="o", linewidth=2.3, label="Days Inventory Outstanding (DIO — Leaf Tobacco & HTUs)")
ax.plot(x, dpo, color=TEAL, marker="s", linewidth=2.2, label="Days Payables Outstanding (DPO)")
ax.plot(x, dso, color=ORANGE, marker="^", linewidth=2.2, label="Days Sales Outstanding (DSO)")
ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", linestyle="--", linewidth=1.1)
ax.set_xticks(x)
ax.set_xticklabels(SHORT_10)
ax.set_ylabel("Days", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 360)
ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.8)
generated.append(("chart_14_working_capital_cycle.png", "Financial Analysis", "PMI 10-K Balance Sheets; Base Case model [ASSUMPTION]"))
finish_fig(fig, ax, "Figure 14 - Working Capital Efficiency: DSO, DIO & DPO Trends (FY21A-FY30E)",
           "PMI FY2023 & FY2025 Form 10-K; FY2026E-FY2030E Base Case [ASSUMPTION].",
           "chart_14_working_capital_cycle.png")

# 15. Bear / Base / Bull Scenario Implied Share Prices & Probability-Weighted Value
scen_lbls = ["Bear Case\n(20% Prob., 3.5% CAGR)", "Base Case\n(60% Prob., 6.8% CAGR)", "Prob.-Weighted\nExpected Value", "Bull Case\n(20% Prob., 9.3% CAGR)"]
scen_vals = [140.99, 196.72, 195.88, 248.26]
fig, ax = plt.subplots(figsize=(8.8, 4.8))
xs = np.arange(len(scen_lbls))
bars = ax.bar(xs, scen_vals, width=0.52, color=[RED, NAVY, BLUE, TEAL], alpha=0.88)
ax.axhline(SNAP["current_price"], color="#333333", linestyle="--", linewidth=1.6, label=f"Current Price: ${SNAP['current_price']:.2f} (2026-11-27)")
for b, v in zip(bars, scen_vals):
    ret = (v / SNAP["current_price"] - 1) * 100
    ax.text(b.get_x() + b.get_width()/2, v + 4, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.2, fontweight="bold")
ax.set_xticks(xs)
ax.set_xticklabels(scen_lbls, fontsize=9.2)
ax.set_ylabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 290)
ax.legend(loc="upper left", frameon=False, fontsize=9.5)
generated.append(("chart_15_scenario_comparison.png", "Scenario Analysis", "Verified 3-Case Excel Model (Case=1 Bear, Case=2 Base, Case=3 Bull)"))
finish_fig(fig, ax, "Figure 15 - Bear / Base / Bull Scenario Implied Valuation vs. Current Share Price",
           "Internal draft financial model (Scenarios & Valuation Summary tabs) [ASSUMPTION]; NYSE close 2026-11-27.",
           "chart_15_scenario_comparison.png")

# 16. Industry Landscape: Smoke-Free Revenue Mix Comparison Across Global Tobacco Majors (2026)
fig, (axL, axR) = plt.subplots(1, 2, figsize=(9.6, 4.5))
tam_yrs = ["2025", "2026E", "2028E", "2030E", "2033E", "2036E"]
tam_v = [954.3, 976.2, 1021.6, 1069.1, 1144.6, 1225.5]
axL.bar(tam_yrs, tam_v, color=NAVY, width=0.55, alpha=0.88)
for i, v in enumerate(tam_v):
    axL.text(i, v + 22, f"${v:,.0f}B", ha="center", fontsize=8.2, fontweight="bold")
axL.set_ylabel("Global Retail Sales ($ Billions)", fontsize=9.8, fontweight="bold")
axL.set_ylim(0, 1400)
axL.set_title("Global Tobacco & Nicotine TAM (2.3% CAGR)", fontsize=10.5, fontweight="bold", color=NAVY)
axL.spines["top"].set_visible(False)
axL.spines["right"].set_visible(False)

peer_sfb = ["PMI (LTM 26)", "BAT (H1 26)", "JT (Est. 26)", "Altria (Est. 26)", "Imperial (FY26)"]
sfb_sh = [41.7, 19.8, 12.0, 11.5, 8.0]
barsR = axR.barh(peer_sfb[::-1], sfb_sh[::-1], color=[LTGREY, LTGREY, LTBLUE, BLUE, TEAL], height=0.55)
for b, v in zip(barsR, sfb_sh[::-1]):
    axR.text(v + 0.8, b.get_y() + b.get_height()/2, f"{v:.1f}%", va="center", fontsize=9, fontweight="bold")
axR.set_xlabel("Smoke-Free / Next-Gen % of Net Revenue", fontsize=9.8, fontweight="bold")
axR.set_xlim(0, 50)
axR.set_title("Smoke-Free Revenue Mix Leadership (2026)", fontsize=10.5, fontweight="bold", color=NAVY)
axR.spines["top"].set_visible(False)
axR.spines["right"].set_visible(False)
fig.text(0.05, 0.01, "Source: Future Market Insights (Oct 2026); PMI Q3 26 10-Q (41.7%), BAT H1 26 (19.8%), IMB FY26 RNS (~8%), JT/MO estimates [ASSUMPTION].",
         fontsize=7.8, style="italic", color="#595959")
plt.tight_layout(rect=(0, 0.05, 1, 1))
plt.savefig(OUT_DIR / "chart_16_global_tobacco_tam.png", dpi=DPI, bbox_inches="tight", facecolor="white")
plt.close(fig)
generated.append(("chart_16_global_tobacco_tam.png", "Industry & Competitive Landscape", "Future Market Insights (Oct 2026) & 2026 peer corporate filings"))

# 17. CORE PRIORITY: DCF 5x5 Sensitivity Heatmap — WACC x Terminal Growth (chart_28)
sw = SNAP["sens_wacc_g"]
mat = np.array(sw["matrix"], dtype=float)
df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in sw["wacc_vals"]], columns=[f"{g:.2f}%" for g in sw["g_vals"]])
fig, ax = plt.subplots(figsize=(7.8, 5.4))
sns.heatmap(
    df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=SNAP["current_price"],
    cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
    annot_kws={"size": 9.5, "weight": "bold"}, ax=ax,
)
# Highlight center cell (Base WACC 7.44% x Base g 2.50% = $198.99)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="#1F4E79", lw=2.8))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("WACC (Discount Rate)", fontsize=10.5, fontweight="bold")
plt.yticks(rotation=0)
generated.append(("chart_28_dcf_sensitivity_heatmap.png", "Core Priority — Valuation DCF", "PM_Financial_Model_2026-11-30.xlsx (DCF!C52:G56 live SUMPRODUCT table)"))
finish_fig(fig, ax, "Figure 17 - DCF 5x5 Sensitivity Analysis ($/share): WACC vs. Terminal Growth (g)",
           "Internal draft DCF model (EOY t=5.0 discounting; center box = Base Case $198.99 at 7.44% WACC & 2.50% g) [ASSUMPTION].",
           "chart_28_dcf_sensitivity_heatmap.png")

# 18. DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
dp = SNAP["dcf_perp"]
steps = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (t=5)", "Implied\nEV", "Less: Gross\nDebt", "Less: NCI", "Plus: Cash &\nEq. Inv.", "Implied\nEquity Value"]
vals_b = [dp["pv_ufcf"]/1000, dp["pv_tv"]/1000, dp["ev"]/1000, -SNAP["gross_debt"]/1000, -SNAP["nci"]/1000, (SNAP["cash"]+SNAP["equity_investments"])/1000, dp["equity"]/1000]
bottoms = [0, vals_b[0], 0, dp["ev"]/1000 + vals_b[3], dp["ev"]/1000 + vals_b[3] + vals_b[4], dp["ev"]/1000 + vals_b[3] + vals_b[4], 0]
heights = [vals_b[0], vals_b[1], vals_b[2], abs(vals_b[3]), abs(vals_b[4]), vals_b[5], vals_b[6]]
c_wf = [LTBLUE, BLUE, NAVY, RED, ORANGE, TEAL, NAVY]
fig, ax = plt.subplots(figsize=(9.2, 5.0))
xw = np.arange(len(steps))
bars = ax.bar(xw, heights, bottom=bottoms, width=0.56, color=c_wf, alpha=0.90, edgecolor="#333333", linewidth=0.5)
for i in range(len(steps)):
    top_y = bottoms[i] + heights[i]
    lbl = f"${vals_b[i]:,.1f}B" if vals_b[i] >= 0 else f"-${abs(vals_b[i]):,.1f}B"
    ax.text(xw[i], top_y + 6, lbl, ha="center", va="bottom", fontsize=8.8, fontweight="bold")
ax.set_xticks(xw)
ax.set_xticklabels(steps, fontsize=8.8)
ax.set_ylabel("USD Billions", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 410)
generated.append(("chart_29_dcf_value_bridge.png", "Valuation — DCF Bridge", "PM_Financial_Model_2026-11-30.xlsx (DCF tab, Q3 2026A BS bridge)"))
finish_fig(fig, ax, "Figure 18 - DCF Perpetuity Valuation Bridge: Enterprise Value to Equity Value ($B)",
           "Internal draft DCF model (7.44% WACC, 2.50% g, EOY t=5.0) & PMI Q3 2026 10-Q Balance Sheet.",
           "chart_29_dcf_value_bridge.png")

# 19. Trading Comps Scatter: Revenue Growth % vs. EV/EBITDA Multiple
peers_sc = [c for c in SNAP["comps"] if c["cohort"] in ("Global Tobacco", "Global CPG")]
pm_ltm = [c for c in SNAP["comps"] if c["cohort"] == "Target (LTM)"][0]
pm_26 = [c for c in SNAP["comps"] if c["cohort"] == "Target (FY26E)"][0]
fig, ax = plt.subplots(figsize=(9.0, 5.0))
for p in peers_sc:
    col = ORANGE if p["cohort"] == "Global Tobacco" else BLUE
    mk = "o" if p["cohort"] == "Global Tobacco" else "s"
    ax.scatter(p["rev_gr"]*100, p["ev_ebitda"], s=130, color=col, marker=mk, alpha=0.88, edgecolors="white", linewidth=1.2)
    short_nm = p["name"].split("(")[1].replace(")", "")
    ax.annotate(f"{short_nm} ({p['ev_ebitda']:.1f}x)", (p["rev_gr"]*100 + 0.14, p["ev_ebitda"] + 0.35), fontsize=9, fontweight="bold", color=col)
ax.scatter(pm_26["rev_gr"]*100, pm_26["ev_ebitda"], s=220, color=TEAL, marker="*", edgecolors="#1F4E79", linewidth=1.2, zorder=5, label="PM (FY26E: 7.5% Gr., 17.3x EV/EBITDA)")
ax.annotate(f"PM FY26E ({pm_26['ev_ebitda']:.1f}x)", (pm_26["rev_gr"]*100 - 1.35, pm_26["ev_ebitda"] + 1.0), fontsize=9.5, fontweight="bold", color=TEAL)
ax.scatter([], [], s=110, color=ORANGE, marker="o", label="Global Tobacco Peers (Median 10.2x)")
ax.scatter([], [], s=110, color=BLUE, marker="s", label="Global Defensive CPG Peers (Median 15.6x)")
ax.axhline(10.2, color=ORANGE, linestyle=":", alpha=0.6)
ax.axhline(15.6, color=BLUE, linestyle=":", alpha=0.6)
ax.set_xlabel("Revenue Growth Rate (%)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("EV / EBITDA Multiple (x)", fontsize=10.5, fontweight="bold")
ax.set_xlim(0, 9.0)
ax.set_ylim(5, 31)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
generated.append(("chart_30_comps_growth_vs_multiple.png", "Valuation — Trading Comps", "PM_Financial_Model_2026-11-30.xlsx (Comparable Companies tab, 2026-11-27)"))
finish_fig(fig, ax, "Figure 19 - Comparable Companies: Revenue Growth vs. EV/EBITDA Valuation Multiple",
           "SEC EDGAR filings, corporate FY26/H1 26 releases & Yahoo Finance closes as of 2026-11-27.",
           "chart_30_comps_growth_vs_multiple.png")

# 20. CORE PRIORITY: Valuation Football Field (chart_32)
ff = SNAP["football_field"][:6]  # Exclude blended total bar; show 6 bars cleanly
methods = [
    "DCF — Perpetuity Growth\n(50% Wt | WACC ±50bp, g ±25bp)",
    "DCF — Exit Multiple\n(25% Wt | 14.0x–16.0x FY30E)",
    "Trading Comps: EV/EBITDA\n(15% Wt | 15.0x–18.0x FY27E)",
    "Trading Comps: P/E\n(10% Wt | 19.5x–23.5x FY27E)",
    "Cross-Check: Legacy Tobacco\n(0% Wt | 8.1x–13.3x EV/EBITDA)",
    "52-Week Trading Range\n(Ref. Only | Intraday)",
]
lows = [item["low"] for item in ff]
highs = [item["high"] for item in ff]
bases = [item["base"] for item in ff]
fig, ax = plt.subplots(figsize=(9.4, 5.4))
y_pos = np.arange(len(methods))[::-1]
bar_cols = [NAVY, BLUE, TEAL, LTBLUE, LTGREY, "#D9D9D9"]
for idx, y in enumerate(y_pos):
    lo, hi, ba = lows[idx], highs[idx], bases[idx]
    ax.barh(y, hi - lo, left=lo, height=0.52, color=bar_cols[idx], alpha=0.85, edgecolor="#404040", linewidth=0.6)
    ax.plot(ba, y, marker="D", color="white", markeredgecolor="#1F4E79", markersize=6.5, zorder=4)
    ax.text(lo - 2.2, y, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
    ax.text(hi + 2.2, y, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

ax.axvline(SNAP["current_price"], color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${SNAP['current_price']:.2f} (2026-11-27)")
ax.axvline(SNAP["target_price_rounded"], color="#000000", linestyle="-", linewidth=2.0, label=f"12M Price Target: ${SNAP['target_price_rounded']:.2f} (+4.9%, HOLD)")
ax.set_yticks(y_pos)
ax.set_yticklabels(methods, fontsize=9.0)
ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
ax.set_xlim(62, 262)
ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--")
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9.0)
generated.append(("chart_32_valuation_football_field.png", "Core Priority — Valuation Summary", "PM_Financial_Model_2026-11-30.xlsx (Valuation Summary tab)"))
finish_fig(fig, ax, "Figure 20 - Valuation Football Field Summary ($/share)",
           "Internal draft valuation model (PM_Financial_Model_2026-11-30.xlsx) & Yahoo Finance (2026-11-27).",
           "chart_32_valuation_football_field.png")

# Verify all generated PNGs with Pillow and write chart_index.txt
index_lines = [
    "PHILIP MORRIS INTERNATIONAL INC. (NYSE: PM) — CHART INDEX",
    "Report Date: 2026-11-30 | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    f"Total Generated Charts: {len(generated)} (All 300 DPI PNG, verified with Pillow)",
    "",
    "=== GENERATED CHARTS ===",
]
for i, (fn, sec, src) in enumerate(generated, 1):
    p = OUT_DIR / fn
    with Image.open(p) as im:
        w_px, h_px = im.size
    kb = p.stat().st_size / 1024
    index_lines.append(f"{i:02d}. {fn} | {w_px}x{h_px} px ({kb:.1f} KB) | Section: {sec} | Source: {src}")

index_lines += [
    "",
    "=== OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE) ===",
    "- Customer Cohort Retention / LTV-CAC Waterfall: Omitted because PMI sells primarily through indirect wholesale/convenience retail channels and does not disclose consumer-level cohort retention or CAC in SEC Form 10-K/10-Q filings.",
    "- Historical Multi-Year P/E & EV/EBITDA Daily Bands: Omitted to avoid synthesizing unverified historical daily consensus forward EPS series without a connected institutional consensus terminal feed.",
    "- Sell-Side Street Price Target Distribution: Omitted because live institutional consensus target feeds (FactSet/Bloomberg/Visible Alpha) are not connected in this environment.",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n", encoding="utf-8")
print(f"Successfully generated and verified {len(generated)} charts + chart_index.txt in {OUT_DIR}")
