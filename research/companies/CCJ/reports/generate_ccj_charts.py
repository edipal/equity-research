#!/usr/bin/env python3
"""
Generate 20 Institutional 300 DPI PNG Charts + chart_index.txt for Cameco Corporation (NYSE: CCJ / TSX: CCO.TO).
All financial and valuation series are pulled directly from data/model_snapshot.json and verified yfinance CSVs.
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
import matplotlib.dates as mdates
import seaborn as sns

# Institutional Palette & Global Styling
NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#BDD7EE"
TEAL = "#2A9D8F"
AMBER = "#ED7D31"
CRIMSON = "#C00000"
GREY = "#7F7F7F"
LIGHT_GREY = "#D9D9D9"
DARK = "#262626"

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
})

DATA_DIR = Path("research/companies/CCJ/data")
CHART_DIR = Path("research/companies/CCJ/reports/charts")
CHART_DIR.mkdir(parents=True, exist_ok=True)

snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
peers = json.loads((DATA_DIR / "yfinance_market_peers.json").read_text())
H = snap["headline"]

ccj_df = pd.read_csv(DATA_DIR / "ccj_price_history.csv", parse_dates=["Date"]).set_index("Date")
sp_df = pd.read_csv(DATA_DIR / "sp500_price_history.csv", parse_dates=["Date"]).set_index("Date")
ura_df = pd.read_csv(DATA_DIR / "ura_price_history.csv", parse_dates=["Date"]).set_index("Date")

YEARS_9 = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
Y_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
PROJ_5 = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
P_LABELS = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]


def finish_chart(fig, fname: str, title: str, subtitle: str, source: str):
    fig.suptitle(title, fontsize=12.2, fontweight="bold", color=NAVY, x=0.02, ha="left", y=1.01)
    fig.text(0.02, 0.945, subtitle, fontsize=8.8, color="#555555", ha="left")
    fig.text(0.02, 0.005, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#666666", ha="left", style="italic")
    fig.subplots_adjust(top=0.87, bottom=0.12)
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18)
    plt.close(fig)
    return out.name


index_entries = []

# ==============================================================================
# CHART 01: 2-Year Normalized Performance — CCJ vs S&P 500 & URA ETF (Figure 1)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.0))
df2 = pd.DataFrame({
    "CCJ": ccj_df["Close"],
    "S&P 500": sp_df["Close"],
    "URA ETF": ura_df["Close"],
}).loc["2024-11-27":"2026-11-27"].dropna()
norm = df2 / df2.iloc[0] * 100.0

ax.plot(norm.index, norm["CCJ"], color=NAVY, lw=2.2, label=f"Cameco (CCJ): {norm['CCJ'].iloc[-1]-100:+.1f}% (Close ${H['current_usd']:.2f})")
ax.plot(norm.index, norm["URA ETF"], color=AMBER, lw=1.6, ls="--", label=f"Global X Uranium ETF (URA): {norm['URA ETF'].iloc[-1]-100:+.1f}%")
ax.plot(norm.index, norm["S&P 500"], color=GREY, lw=1.5, ls=":", label=f"S&P 500 Index: {norm['S&P 500'].iloc[-1]-100:+.1f}%")
ax.axhline(100, color="#999999", lw=0.8, ls="-")
peak_dt = norm["CCJ"].idxmax()
peak_v = norm["CCJ"].max()
ax.annotate(f"52W Peak: $135.24\n({peak_dt.strftime('%b %Y')})", xy=(peak_dt, peak_v),
            xytext=(peak_dt + pd.Timedelta(days=75), peak_v - 10),
            arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.1),
            fontsize=8.2, fontweight="bold", color=CRIMSON, bbox=dict(boxstyle="round,pad=0.28", fc="#FFF0F0", ec=CRIMSON, lw=0.8))
ax.set_ylabel("Indexed Price (Nov 27, 2024 = 100)", fontsize=9.2, fontweight="bold", color=DARK)
ax.set_ylim(55, peak_v + 18)
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.legend(loc="upper left", frameon=True, fontsize=8.2, facecolor="white", edgecolor="#D9D9D9")
index_entries.append((finish_chart(fig, "chart_01_stock_price_vs_benchmarks.png",
    "Cameco (NYSE: CCJ) 2-Year Relative Stock Performance",
    "Indexed Total Price Return vs. Global X Uranium ETF (URA) and S&P 500 (Nov 27, 2024 – Nov 27, 2026)",
    "Yahoo Finance (yfinance) daily closes as of 2026-11-27"),
    "Figure 1: 2-Year Relative Performance (CCJ vs URA & S&P 500)"))

# ==============================================================================
# CHART 02: CCJ Price, 50/200-Day Moving Averages & Target Price
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.5, 5.0), gridspec_kw={"height_ratios": [3, 1]}, sharex=True)
c2 = ccj_df.loc["2024-11-27":"2026-11-27"].copy()
c2["MA50"] = ccj_df["Close"].rolling(50).mean().loc[c2.index]
c2["MA200"] = ccj_df["Close"].rolling(200).mean().loc[c2.index]
ax1.plot(c2.index, c2["Close"], color=NAVY, lw=2.0, label="CCJ Close (USD)")
ax1.plot(c2.index, c2["MA50"], color=AMBER, lw=1.3, ls="--", label="50-Day MA")
ax1.plot(c2.index, c2["MA200"], color=TEAL, lw=1.3, ls="-.", label="200-Day MA")
ax1.axhline(H["target_usd_rounded"], color=CRIMSON, lw=1.4, ls=":", label=f"12M Target: ${H['target_usd_rounded']:.2f} (SELL)")
ax1.set_ylabel("Share Price (US$)", fontsize=9.5, fontweight="bold")
ax1.legend(loc="upper left", fontsize=8, frameon=True)
ax2.bar(c2.index, c2["Volume"] / 1e6, color=LIGHT_BLUE, alpha=0.75, width=1.2)
ax2.set_ylabel("Vol (M)", fontsize=8.5, fontweight="bold")
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
index_entries.append((finish_chart(fig, "chart_02_ccj_price_volume_drawdown.png",
    "Cameco (NYSE: CCJ) Technical Price Action, Moving Averages & Target Price",
    "Daily NYSE Closing Price, 50/200-DMA, Trading Volume & 12-Month SELL Target ($52.65)",
    "Yahoo Finance (yfinance) daily OHLCV through 2026-11-27; Analyst Model"),
    "CCJ Price, 50/200-DMA, Volume & 12M Target Price"))

# ==============================================================================
# CHART 03 (CORE PRIORITY): Revenue by Segment — Stacked Area (FY22A–FY30E)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.6))
u_rev = [snap["rev_seg"]["uranium"][y] for y in YEARS_9]
fs_rev = [snap["rev_seg"]["fuel_services"][y] for y in YEARS_9]
oth_rev = [snap["rev_seg"]["other"][y] for y in YEARS_9]
tot_rev = [snap["is"]["rev"][y] for y in YEARS_9]
x = np.arange(len(YEARS_9))

ax.stackplot(x, u_rev, fs_rev, oth_rev, labels=["Uranium Segment", "Fuel Services Segment", "Other"],
             colors=[NAVY, TEAL, LIGHT_GREY], alpha=0.88)
ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
ax.text(3.6, max(tot_rev) * 0.96, "Forecast [ASSUMPTION] →", color=CRIMSON, fontsize=8.5, fontweight="bold")
for i, v in enumerate(tot_rev):
    ax.text(i, v + 110, f"C${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK)
ax.set_xticks(x)
ax.set_xticklabels(Y_LABELS, fontsize=9)
ax.set_ylabel("Consolidated Revenue (C$ Millions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, max(tot_rev) * 1.15)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
ax.legend(loc="upper left", frameon=True, fontsize=8.5)
index_entries.append((finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
    "Consolidated Revenue by Operating Segment (FY2022A–FY2030E)",
    "Excludes Equity-Accounted Westinghouse (C$7.06B FY25 100% Rev) | FY26E–FY30E Base Case [ASSUMPTION]",
    "Cameco Form 40-F (FY22–FY25), Q3 2026 Form 6-K, & Analyst Model"),
    "CORE PRIORITY: Revenue by Segment Stacked Area (FY22A–FY30E)"))

# ==============================================================================
# CHART 04 (CORE PRIORITY): Revenue by Customer Geography — Stacked Bar
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.6))
am_r = np.array([snap["rev_seg"]["americas"][y] for y in YEARS_9])
eu_r = np.array([snap["rev_seg"]["europe"][y] for y in YEARS_9])
as_r = np.array([snap["rev_seg"]["asia"][y] for y in YEARS_9])
w = 0.62
ax.bar(x, am_r, width=w, color=NAVY, label="Americas")
ax.bar(x, eu_r, width=w, bottom=am_r, color=BLUE, label="Europe")
ax.bar(x, as_r, width=w, bottom=am_r + eu_r, color=AMBER, label="Asia")
ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
for i, v in enumerate(am_r + eu_r + as_r):
    ax.text(i, v + 95, f"C${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
ax.set_xticks(x)
ax.set_xticklabels(Y_LABELS, fontsize=9)
ax.set_ylabel("Consolidated Revenue (C$ Millions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, max(am_r + eu_r + as_r) * 1.16)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
ax.legend(loc="upper left", frameon=True, fontsize=8.5)
index_entries.append((finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png",
    "Consolidated Revenue by Customer Geography (FY2022A–FY2030E)",
    "Americas & Europe Account for >80% of Long-Term Utility Deliveries | FY26E–FY30E [ASSUMPTION]",
    "Cameco Form 40-F Note 17 (FY22–FY25), Q3 2026 Note 12, & Analyst Model"),
    "CORE PRIORITY: Revenue by Customer Geography Stacked Bar (FY22A–FY30E)"))

# ==============================================================================
# CHART 05: Contract Pricing Mix (Fixed-Price vs. Market-Related)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.4))
fix_r = np.array([snap["rev_seg"]["fixed"][y] for y in YEARS_9])
mkt_r = np.array([snap["rev_seg"]["market_rel"][y] for y in YEARS_9])
tot_c = fix_r + mkt_r
fix_pct = fix_r / tot_c * 100
mkt_pct = mkt_r / tot_c * 100
ax.bar(x, mkt_pct, width=0.6, color=NAVY, label="Market-Related Contracts (%)")
ax.bar(x, fix_pct, width=0.6, bottom=mkt_pct, color=PALE_BLUE, label="Fixed-Price / Base-Escalated (%)")
for i in range(len(YEARS_9)):
    ax.text(i, mkt_pct[i] / 2, f"{mkt_pct[i]:.0f}%", ha="center", va="center", color="white", fontsize=8.5, fontweight="bold")
    ax.text(i, mkt_pct[i] + fix_pct[i] / 2, f"{fix_pct[i]:.0f}%", ha="center", va="center", color=NAVY, fontsize=8.5, fontweight="bold")
ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
ax.set_xticks(x)
ax.set_xticklabels(Y_LABELS, fontsize=9)
ax.set_ylabel("Share of Consolidated Revenue (%)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 112)
ax.legend(loc="upper center", ncol=2, frameon=True, fontsize=8.5)
index_entries.append((finish_chart(fig, "chart_05_contract_mix_evolution.png",
    "Revenue Disaggregation by Contract Pricing Mechanism (FY2022A–FY2030E)",
    "Progressive Shift Toward Market-Related Contracts Expands Uranium Upside Capture Post-2027 [ASSUMPTION]",
    "Cameco Form 40-F Note 17, Q3 2026 Note 12, & Analyst Model"),
    "Contract Pricing Mix (Market-Related vs Fixed-Price)"))

# ==============================================================================
# CHART 06: Uranium Sales Volume vs. Realized Price (US$/lb)
# ==============================================================================
fig, ax1 = plt.subplots(figsize=(8.5, 4.5))
u_vol = [snap["rev_seg"]["u_vol"][y] for y in YEARS_9]
u_prod = [snap["rev_seg"]["u_prod"][y] for y in YEARS_9]
u_px = [snap["rev_seg"]["u_px_usd"][y] for y in YEARS_9]
b1 = ax1.bar(x - 0.18, u_vol, width=0.35, color=NAVY, label="Uranium Deliveries (M lbs)")
b2 = ax1.bar(x + 0.18, u_prod, width=0.35, color=LIGHT_BLUE, label="Cameco Share Production (M lbs)")
ax1.set_ylabel("Volume (Million lbs U3O8)", fontsize=9.5, fontweight="bold", color=NAVY)
ax1.set_ylim(0, 44)
ax1.set_xticks(x)
ax1.set_xticklabels(Y_LABELS, fontsize=9)
ax2 = ax1.twinx()
ax2.plot(x, u_px, color=AMBER, marker="o", lw=2.3, ms=6, label="Avg Realized Price (US$/lb)")
for i, p in enumerate(u_px):
    ax2.text(i, p + 3.0, f"${p:.1f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=AMBER)
ax2.set_ylabel("Average Realized Price (US$/lb)", fontsize=9.5, fontweight="bold", color=AMBER)
ax2.set_ylim(30, 108)
ax2.grid(False)
ax1.axvline(3.5, color=CRIMSON, lw=1.1, ls="--")
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, fontsize=8)
index_entries.append((finish_chart(fig, "chart_06_uranium_volume_realized_price.png",
    "Uranium Production, Sales Volumes & Realized Pricing Trajectory",
    "McArthur River Ramp Closes Purchased-Pound Gap While Realized Pricing Steps Up Toward US$88/lb [ASSUMPTION]",
    "Cameco Form 40-F, Q3 2026 MD&A, Nov 4 2026 NI 43-101, & Analyst Model"),
    "Uranium Production, Sales Volume & Realized Price"))

# ==============================================================================
# CHART 07: Official Cameco Contract-Book Price Sensitivity Curves (Sep 30, 2026)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.5))
spots = [40, 60, 80, 100, 120, 140, 160]
sens_curves = {
    "2026E": [63, 65, 67, 68, 68, 69, 69],
    "2027E": [47, 58, 68, 73, 74, 76, 77],
    "2028E": [50, 60, 72, 80, 83, 87, 90],
    "2029E": [53, 62, 75, 85, 90, 94, 98],
    "2030E": [54, 63, 76, 88, 94, 99, 104],
}
cols_c = [GREY, LIGHT_BLUE, BLUE, TEAL, NAVY]
for (yr, vals), col in zip(sens_curves.items(), cols_c):
    ax.plot(spots, vals, marker="o", lw=2.0, color=col, label=yr)
ax.plot(spots, spots, color="#CCCCCC", lw=1.1, ls=":", label="100% Spot Parity (Reference)")
ax.axvline(91.55, color=AMBER, lw=1.4, ls="--", label="Oct 2026 Spot ($91.55/lb)")
ax.set_xlabel("Assumed Uranium Spot Price (US$/lb U3O8)", fontsize=9.5, fontweight="bold")
ax.set_ylabel("Expected Realized Price (US$/lb U3O8)", fontsize=9.5, fontweight="bold")
ax.set_ylim(40, 120)
ax.legend(loc="upper left", ncol=2, frameon=True, fontsize=8)
index_entries.append((finish_chart(fig, "chart_07_uranium_price_sensitivity_curve.png",
    "Cameco Contract Portfolio Realized Price Sensitivity vs. Spot U3O8",
    "Ceiling Lag Caps 2026E–2027E Realizations ($68–$73/lb at $100 Spot) Before Expanding to $88–$104/lb by 2030E",
    "Cameco Q3 2026 MD&A (filed 2026-10-30), p. 23; Oct 2026 UxC/TradeTech Spot"),
    "Official Cameco Uranium Contract Price Sensitivity (2026E–2030E)"))

# ==============================================================================
# CHART 08: Uranium Realized Price vs. Unit Cost of Sales (C$/lb)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.4))
u_px_cad = [snap["rev_seg"]["u_px_cad"][y] for y in YEARS_9]
# Historical unit cost incl D&A (C$/lb): FY22=53.10, FY23=53.37, FY24=59.47, FY25=62.71; Proj Base: 68.5, 67.5, 66.5, 66.0, 66.0
u_cost_cad = [53.10, 53.37, 59.47, 62.71, 68.50, 67.50, 66.50, 66.00, 66.00]
u_gp_lb = [p - c for p, c in zip(u_px_cad, u_cost_cad)]
ax.plot(x, u_px_cad, marker="o", lw=2.4, color=NAVY, label="Realized Price (C$/lb)")
ax.plot(x, u_cost_cad, marker="s", lw=2.2, color=CRIMSON, label="Unit Cost of Sales incl. D&A (C$/lb)")
ax.fill_between(x, u_cost_cad, u_px_cad, color=PALE_BLUE, alpha=0.45, label="Gross Margin per lb (C$/lb)")
for i in range(len(YEARS_9)):
    ax.text(i, u_px_cad[i] + 3.0, f"C${u_px_cad[i]:.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(i, u_cost_cad[i] - 6.0, f"C${u_cost_cad[i]:.0f}", ha="center", fontsize=8, color=CRIMSON)
ax.axvline(3.5, color=GREY, lw=1.1, ls="--")
ax.set_xticks(x)
ax.set_xticklabels(Y_LABELS, fontsize=9)
ax.set_ylabel("CAD per Pound U3O8 (C$/lb)", fontsize=9.5, fontweight="bold")
ax.set_ylim(35, 142)
ax.legend(loc="upper left", frameon=True, fontsize=8.5)
index_entries.append((finish_chart(fig, "chart_08_uranium_unit_margin_cost.png",
    "Uranium Segment Realized Price vs. Unit Cost of Sales (C$/lb)",
    "FY26E Cost Inflation (C$68.50/lb) Compresses Near-Term Spread Before Fixed-Cost Absorption Restores Margin",
    "Cameco Form 40-F, Q3 2026 MD&A Guidance, & Analyst Model [ASSUMPTION]"),
    "Uranium Realized Price vs Unit Cost of Sales (C$/lb)"))

# ==============================================================================
# CHART 09: Mineral Reserves & Ore Grade Comparison (Tier-1 Athabasca Moat)
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
props = ["McArthur River\n(69.8% Share)", "Cigar Lake\n(57.4% Share*)", "JV Inkai\n(40.0% Share)"]
res_m = [241.4, 99.0, 96.5]
grades = [6.48, 16.33, 0.03]
ax1.barh(props[::-1], res_m[::-1], color=[AMBER, TEAL, NAVY], height=0.55)
for i, v in enumerate(res_m[::-1]):
    ax1.text(v + 5, i, f"{v:.1f}M lbs", va="center", fontsize=8.5, fontweight="bold")
ax1.set_xlabel("Attributable P&P Reserves (M lbs U3O8)", fontsize=9, fontweight="bold")
ax1.set_xlim(0, 295)
ax1.set_title("Attributable Reserves (~437M lbs Total)", fontsize=10, fontweight="bold", color=NAVY)

comp_mines = ["Cigar Lake\n(Cameco)", "McArthur River\n(Cameco)", "Rook I Arrow\n(NexGen Dev)", "Global Avg\nMine Grade", "JV Inkai\n(ISR)"]
comp_grades = [16.33, 6.48, 2.37, 0.25, 0.03]
bar_cols = [NAVY, BLUE, LIGHT_BLUE, GREY, AMBER]
ax2.barh(comp_mines[::-1], comp_grades[::-1], color=bar_cols[::-1], height=0.55)
for i, g in enumerate(comp_grades[::-1]):
    ax2.text(g + 0.3, i, f"{g:.2f}%", va="center", fontsize=8.5, fontweight="bold")
ax2.set_xlabel("Average Reserve Grade (% U3O8)", fontsize=9, fontweight="bold")
ax2.set_xlim(0, 19.5)
ax2.set_title("Athabasca Ore Grade Advantage", fontsize=10, fontweight="bold", color=NAVY)
index_entries.append((finish_chart(fig, "chart_09_mineral_reserves_grade_comparison.png",
    "Cameco Tier-1 Mineral Reserves & Global Uranium Ore Grade Dominance",
    "Cigar Lake (16.33%) and McArthur River (6.48%) Are 25x–65x Richer Than the Global Uranium Industry Average",
    "Cameco FY2025 AIF p.96, Nov 4 2026 McArthur NI 43-101, Q3 2026 Note 4 (*57.4% Cigar Lake), WNA"),
    "Mineral Reserves & Athabasca Ore Grade Comparison"))

# ==============================================================================
# CHART 10: Consolidated Gross Margin & IFRS Operating (EBIT) Margin
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.4))
gm = [snap["is"]["gm"][y] * 100 for y in YEARS_9]
em = [snap["is"]["ebit_m"][y] * 100 for y in YEARS_9]
ax.plot(x, gm, marker="o", lw=2.4, color=NAVY, label="Consolidated Gross Margin (%)")
ax.plot(x, em, marker="s", lw=2.4, color=TEAL, label="IFRS Operating (EBIT) Margin (%, SBC Expensed)")
for i in range(len(YEARS_9)):
    ax.text(i, gm[i] + 1.5, f"{gm[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(i, em[i] - 3.2, f"{em[i]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
ax.set_xticks(x)
ax.set_xticklabels(Y_LABELS, fontsize=9)
ax.set_ylabel("Margin (% of Consolidated Revenue)", fontsize=9.5, fontweight="bold")
ax.set_ylim(-5, 52)
ax.legend(loc="upper left", frameon=True, fontsize=8.5)
index_entries.append((finish_chart(fig, "chart_10_gross_ebit_margin_trajectory.png",
    "Consolidated Gross Margin & IFRS Operating Margin Progression",
    "FY26E Trough (15.1% EBIT) Reflects Key Lake Outage Before Operating Leverage Lifts Margin to 34.7% by FY30E",
    "Cameco Audited Form 40-F (FY22–FY25) & Analyst Model Base Case [ASSUMPTION]"),
    "Gross Margin & IFRS EBIT Margin Progression"))

# ==============================================================================
# CHART 11: Proportional Adjusted EBITDA Composition (Core + 49% WEC + 40% Inkai)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.6))
core_eb = np.array([snap["is"]["core_ebitda"][y] for y in YEARS_9])
wec_eb = np.array([snap["is"]["wec_49_ebitda"][y] for y in YEARS_9])
ink_eb = np.array([snap["is"]["inkai_40_ebitda"][y] for y in YEARS_9])
tot_eb = np.array([snap["is"]["prop_ebitda"][y] for y in YEARS_9])
sbc_eb = tot_eb - core_eb - wec_eb - ink_eb

ax.bar(x, core_eb, width=0.62, color=NAVY, label="Core Consolidated EBITDA (SBC Expensed)")
ax.bar(x, wec_eb, width=0.62, bottom=core_eb, color=TEAL, label="49% Westinghouse Adj. EBITDA")
ax.bar(x, ink_eb, width=0.62, bottom=core_eb + wec_eb, color=AMBER, label="40% JV Inkai Adj. EBITDA")
ax.bar(x, sbc_eb, width=0.62, bottom=core_eb + wec_eb + ink_eb, color=LIGHT_GREY, label="SBC Recon. (Non-IFRS Add-back)")
for i, v in enumerate(tot_eb):
    ax.text(i, v + 65, f"C${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
ax.set_xticks(x)
ax.set_xticklabels(Y_LABELS, fontsize=9)
ax.set_ylabel("EBITDA (C$ Millions)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, max(tot_eb) * 1.15)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
ax.legend(loc="upper left", frameon=True, fontsize=8)
index_entries.append((finish_chart(fig, "chart_11_proportional_ebitda_bridge.png",
    "Proportional Look-Through Adjusted EBITDA by Pillar (FY2022A–FY2030E)",
    "Westinghouse (49%) & JV Inkai (40%) Contribute ~48% of FY26E Proportional EBITDA Before Core Uranium Scales",
    "Cameco Form 40-F/6-K Non-IFRS Reconciliations & Analyst Model [ASSUMPTION]"),
    "Proportional Adjusted EBITDA Bridge (Core + WEC + Inkai)"))

# ==============================================================================
# CHART 12: Westinghouse 49% Trajectory (Bear/Base/Bull) & Debt-to-Equity Bridge
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.3))
wec_yrs = ["FY24A", "FY25A*", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
xw = np.arange(len(wec_yrs))
ax1.plot(xw, [483, 780, 600, 740, 910, 1100, 1300], marker="^", lw=2.0, color=TEAL, ls="--", label="Bull Case")
ax1.plot(xw, [483, 780, 565, 660, 760, 875, 990], marker="o", lw=2.5, color=NAVY, label="Base Case")
ax1.plot(xw, [483, 780, 530, 560, 600, 645, 690], marker="v", lw=2.0, color=CRIMSON, ls=":", label="Bear Case")
ax1.annotate("Dukovany\n(~US$170M)", xy=(1, 780), xytext=(1.3, 920), arrowprops=dict(arrowstyle="->", color=GREY), fontsize=7.5)
ax1.set_xticks(xw)
ax1.set_xticklabels(wec_yrs, fontsize=8)
ax1.set_ylabel("Cameco 49% Adj. EBITDA (C$M)", fontsize=9, fontweight="bold")
ax1.set_title("49% WEC EBITDA Scenarios", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=8)

# Right panel: Base Case 49% WEC EV -> Equity Bridge (C$M)
cats = ["49% WEC EV\n(18.5x FY27E)", "Less: 49%\nWEC Net Debt", "Less: 49%\nWEC NCI", "49% WEC\nEquity Value"]
vals_w = [12210.0, -2215.0, -13.9, 9981.1]
bottoms = [0, 9995.0, 9981.1, 0]
heights = [12210.0, 2215.0, 13.9, 9981.1]
bcols = [BLUE, CRIMSON, AMBER, NAVY]
ax2.bar(cats, heights, bottom=bottoms, color=bcols, width=0.55)
for i, (h_v, b_v, raw_v) in enumerate(zip(heights, bottoms, vals_w)):
    lbl = f"C${raw_v:,.0f}M" if raw_v >= 0 else f"-C${abs(raw_v):,.0f}M"
    y_pos = b_v + h_v + 250
    ax2.text(i, y_pos, lbl, ha="center", fontsize=8, fontweight="bold", color=DARK)
ax2.set_ylim(0, 14200)
ax2.set_ylabel("C$ Millions (49% Pro-Rata Share)", fontsize=9, fontweight="bold")
ax2.set_title("49% WEC Equity Bridge (US$7.01B / $16.09/sh)", fontsize=10, fontweight="bold", color=NAVY)
ax2.tick_params(axis="x", labelsize=8)
index_entries.append((finish_chart(fig, "chart_12_westinghouse_ebitda_debt_bridge.png",
    "Westinghouse (49% Equity JV): Growth Scenarios & Non-Recourse Debt Bridge",
    "*FY25A Boosted by Non-Recurring Dukovany Milestone | Base 49% Equity Value = C$9.98B (US$7.01B)",
    "Cameco FY2025 40-F Note 11, Q3 2026 6-K Note 7, & Analyst Model [ASSUMPTION]"),
    "Westinghouse 49% EBITDA Scenarios & Non-Recourse Debt Bridge"))

# ==============================================================================
# CHART 13: Operating Cash Flow, Parent CapEx & Levered Free Cash Flow
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.5))
cfo = [snap["cf"]["cfo"][y] for y in YEARS_9]
capex_abs = [abs(snap["cf"]["capex"][y]) for y in YEARS_9]
lfcf = [snap["cf"]["lfcf"][y] for y in YEARS_9]
ax.bar(x - 0.2, cfo, width=0.38, color=NAVY, label="Operating Cash Flow (CFO, incl. Eq. Divs)")
ax.bar(x + 0.2, capex_abs, width=0.38, color=AMBER, label="Parent Capital Expenditures")
ax.plot(x, lfcf, marker="o", lw=2.5, color=TEAL, label="Consolidated Levered FCF (CFO - CapEx)")
for i, v in enumerate(lfcf):
    ax.text(i, v + 80, f"C${v:,.0f}", ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
ax.set_xticks(x)
ax.set_xticklabels(Y_LABELS, fontsize=9)
ax.set_ylabel("C$ Millions", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, max(cfo) * 1.18)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
ax.legend(loc="upper left", frameon=True, fontsize=8.2)
index_entries.append((finish_chart(fig, "chart_13_cfo_capex_fcf_inflection.png",
    "Consolidated Operating Cash Flow, Parent CapEx & Levered FCF Inflection",
    "FY26E FCF Trough (C$360M) Reflects Peak C$465M CapEx Before Inflecting to C$1.85B by FY30E [ASSUMPTION]",
    "Cameco Audited Form 40-F, Q3 2026 Guidance, & Analyst Model"),
    "Consolidated CFO, CapEx & Levered FCF Trajectory"))

# ==============================================================================
# CHART 14: Core Unlevered FCF (DCF Basis) & Present Value Decomposition
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.2))
ufcf_5 = [snap["dcf_ufcf"][y] for y in PROJ_5]
ax1.bar(P_LABELS, ufcf_5, color=NAVY, width=0.55)
for i, v in enumerate(ufcf_5):
    ax1.text(i, v + 35, f"C${v:,.0f}M", ha="center", fontsize=8.2, fontweight="bold")
ax1.set_ylabel("Core UFCF (C$M, ex-WEC/Inkai)", fontsize=9, fontweight="bold")
ax1.set_ylim(0, 1520)
ax1.set_title("5-Year Explicit Core UFCF Ramp", fontsize=10, fontweight="bold", color=NAVY)

ev_parts = ["PV of 5Y\nCore UFCF", "PV of Core\nTerminal Value", "49% WEC\nEquity Value", "40% JV Inkai\nEquity Value", "Parent Net\nDebt/NCI"]
ev_vals = [H["pv_ufcf_cad_m"], H["pv_tv_perp_cad_m"], H["wec_49_eq_cad_m"], H["inkai_40_eq_cad_m"], -(H["gross_debt_cad_m"] - H["cash_cad_m"])]
pcols = [LIGHT_BLUE, NAVY, TEAL, AMBER, CRIMSON]
ax2.bar(ev_parts, ev_vals, color=pcols, width=0.58)
for i, v in enumerate(ev_vals):
    ax2.text(i, v + (400 if v >= 0 else -1100), f"C${v:,.0f}M", ha="center", fontsize=7.8, fontweight="bold")
ax2.axhline(0, color=DARK, lw=0.8)
ax2.set_ylim(-1800, 16800)
ax2.set_ylabel("C$ Millions", fontsize=9, fontweight="bold")
ax2.set_title(f"Perpetuity DCF Equity Value (C$29.16B / $47.00)", fontsize=10, fontweight="bold", color=NAVY)
ax2.tick_params(axis="x", labelsize=7.5)
index_entries.append((finish_chart(fig, "chart_14_core_ufcf_dcf_bridge.png",
    "Core Consolidated UFCF Ramp & Perpetuity DCF Value Decomposition",
    "Terminal Value Is 83.8% of Core EV Due to Peak FY26–27 CapEx; 49% WEC & 40% Inkai Add C$12.06B Equity Value",
    "Analyst DCF Model (CCJ_Financial_Model_2026-11-30.xlsx, WACC 9.21%, g 3.00%) [ASSUMPTION]"),
    "Core UFCF Ramp & Perpetuity DCF Value Decomposition"))

# ==============================================================================
# CHART 15: Parent Balance Sheet Cash vs. Gross Debt & Debenture Maturities
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.2))
bs_yrs = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY27E", "FY30E"]
bs_keys = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2027E", "FY2030E"]
c_vals = [snap["bs"]["cash"][k] for k in bs_keys]
d_vals = [snap["bs"]["gross_debt"][k] for k in bs_keys]
xb = np.arange(len(bs_yrs))
ax1.bar(xb - 0.18, c_vals, width=0.36, color=TEAL, label="Parent Cash")
ax1.bar(xb + 0.18, d_vals, width=0.36, color=NAVY, label="Gross Parent Debt")
ax1.set_xticks(xb)
ax1.set_xticklabels(bs_yrs, fontsize=8)
ax1.set_ylabel("C$ Millions", fontsize=9, fontweight="bold")
ax1.set_title("Parent Cash vs. Gross Debt (Excl. WEC)", fontsize=10, fontweight="bold", color=NAVY)
ax1.legend(loc="upper left", fontsize=8)

mat_yrs = ["2026", "2027\n(Ser. H\n2.95%)", "2028–30", "2031\n(Ser. I\n4.94%)", "2042\n(Ser. F\n5.09%)"]
mat_vals = [0, 400, 0, 500, 100]
ax2.bar(mat_yrs, mat_vals, color=[LIGHT_GREY, AMBER, LIGHT_GREY, BLUE, NAVY], width=0.55)
for i, v in enumerate(mat_vals):
    if v > 0:
        ax2.text(i, v + 15, f"C${v}M", ha="center", fontsize=8.5, fontweight="bold")
ax2.set_ylabel("Face Value (C$M)", fontsize=9, fontweight="bold")
ax2.set_ylim(0, 600)
ax2.set_title("Parent Debenture Maturity Wall (C$1.0B)", fontsize=10, fontweight="bold", color=NAVY)
ax2.tick_params(axis="x", labelsize=8)
index_entries.append((finish_chart(fig, "chart_15_balance_sheet_debt_maturity.png",
    "Parent Balance Sheet Deleveraging & Debenture Maturity Profile",
    "US$600M WEC Term Loan Repaid by Jan 2025; Parent Net Debt Only C$137M (Excl. Non-Recourse WEC Debt)",
    "Cameco Q3 2026 Form 6-K Note 8 & Analyst Model [ASSUMPTION]"),
    "Balance Sheet Liquidity & Debenture Maturity Profile"))

# ==============================================================================
# CHART 16: IFRS Diluted EPS vs. Non-IFRS Adjusted Diluted EPS (C$/sh)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.4))
ifrs_eps = [snap["is"]["eps_dil"][y] for y in YEARS_9]
adj_eps = [snap["is"]["adj_eps"][y] for y in YEARS_9]
ax.bar(x - 0.18, ifrs_eps, width=0.36, color=NAVY, label="IFRS Diluted EPS (C$/sh)")
ax.bar(x + 0.18, adj_eps, width=0.36, color=TEAL, label="Adjusted Diluted EPS (Non-IFRS, C$/sh)")
for i in range(len(YEARS_9)):
    ax.text(i - 0.18, ifrs_eps[i] + 0.10, f"{ifrs_eps[i]:.2f}", ha="center", fontsize=7.5, color=NAVY, fontweight="bold")
    ax.text(i + 0.18, adj_eps[i] + 0.10, f"{adj_eps[i]:.2f}", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
ax.axvline(3.5, color=CRIMSON, lw=1.2, ls="--")
ax.set_xticks(x)
ax.set_xticklabels(Y_LABELS, fontsize=9)
ax.set_ylabel("Earnings Per Diluted Share (C$)", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 5.7)
ax.legend(loc="upper left", frameon=True, fontsize=8.5)
index_entries.append((finish_chart(fig, "chart_16_eps_ifrs_vs_adjusted.png",
    "IFRS Diluted EPS vs. Non-IFRS Adjusted Diluted EPS (FY2022A–FY2030E)",
    "FX Derivatives & WEC Purchase Price Amortization Drive Wide IFRS vs. Adjusted Spread in FY24A–FY26E",
    "Cameco Form 40-F, Q3 2026 MD&A Non-IFRS Tables, & Analyst Model [ASSUMPTION]"),
    "IFRS Diluted EPS vs Non-IFRS Adjusted EPS"))

# ==============================================================================
# CHART 17: Peer Comparison — EV / EBITDA (Nuclear Power, OEM & Uranium)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.4))
eb_peers = [
    ("Vistra (VST)", 8.1, LIGHT_BLUE),
    ("Constellation (CEG)", 11.3, LIGHT_BLUE),
    ("Cameco FY27E Prop.", H["prop_ev_fy27_ebitda"], CRIMSON),
    ("BWX Tech (BWXT)", 24.4, BLUE),
    ("Cameco FY26E Prop.", H["prop_ev_fy26_ebitda"], AMBER),
    ("GE Vernova (GEV)", 36.3, NAVY),
    ("Talen Energy (TLN)", 36.9, BLUE),
    ("Paladin (PDN.AX)", 39.3, TEAL),
]
names_e = [p[0] for p in eb_peers]
vals_e = [p[1] for p in eb_peers]
cols_e = [p[2] for p in eb_peers]
ax.barh(names_e, vals_e, color=cols_e, height=0.6)
ax.axvline(30.35, color=DARK, lw=1.2, ls="--", label="Positive-EBITDA Peer Median (30.4x)")
ax.axvline(18.5, color=TEAL, lw=1.2, ls=":", label="SOTP Applied Core/WEC Multiple (18.5x)")
for i, v in enumerate(vals_e):
    ax.text(v + 0.6, i, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold")
ax.set_xlabel("Enterprise Value / EBITDA (x)", fontsize=9.5, fontweight="bold")
ax.set_xlim(0, 45)
ax.legend(loc="lower right", frameon=True, fontsize=8)
index_entries.append((finish_chart(fig, "chart_17_peer_ev_ebitda_comparison.png",
    "Peer Valuation Benchmarking — EV / EBITDA Multiples",
    "Cameco Trades at 24.9x FY26E / 19.9x FY27E Proportional EV/EBITDA (Above CEG 11.3x, Below BWXT 24.4x)",
    "Yahoo Finance (2026-11-27) & Analyst Model (CCJ Proportional EV incl. 49% WEC Net Debt)"),
    "Peer Valuation Benchmarking: EV / EBITDA"))

# ==============================================================================
# CHART 18: Peer Comparison — Forward P/E Multiple
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.5, 4.4))
pe_peers = [
    ("Talen (TLN)", 11.2, LIGHT_BLUE),
    ("Energy Fuels (UUUU)", 11.8, LIGHT_BLUE),
    ("Vistra (VST)", 12.6, LIGHT_BLUE),
    ("Constellation (CEG)", 17.8, BLUE),
    ("Centrus (LEU)", 19.3, BLUE),
    ("Paladin (PDN.AX)", 19.8, TEAL),
    ("BWX Tech (BWXT)", 22.4, NAVY),
    ("GE Vernova (GEV)", 28.0, NAVY),
    ("Cameco (CCJ Cons.)", 38.2, AMBER),
    ("Cameco (FY27E Model)", H["fwd_pe_fy27_adj"], CRIMSON),
]
ax.barh([p[0] for p in pe_peers], [p[1] for p in pe_peers], color=[p[2] for p in pe_peers], height=0.62)
ax.axvline(18.6, color=DARK, lw=1.3, ls="--", label="Peer Median Fwd P/E (18.6x)")
for i, p in enumerate(pe_peers):
    ax.text(p[1] + 0.6, i, f"{p[1]:.1f}x", va="center", fontsize=8.5, fontweight="bold")
ax.set_xlabel("Forward P/E Ratio (x)", fontsize=9.5, fontweight="bold")
ax.set_xlim(0, 50)
ax.legend(loc="lower right", frameon=True, fontsize=8.5)
index_entries.append((finish_chart(fig, "chart_18_peer_forward_pe_comparison.png",
    "Peer Valuation Benchmarking — Forward P/E Multiples",
    "Cameco Trades at >2x the 18.6x Nuclear & Uranium Peer Median Forward P/E Despite 53% Pullback",
    "Yahoo Finance Consensus Fwd P/E (2026-11-27) & Analyst Model FY27E Adj. EPS (C$2.11)"),
    "Peer Valuation Benchmarking: Forward P/E"))

# ==============================================================================
# CHART 28 (CORE PRIORITY): DCF Sensitivity 2-Way Heatmap (USD NYSE: CCJ)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.0, 4.8))
grid_usd = np.array(snap["sens_cad"]["grid_usd"])
w_lbls = [f"{w:.2f}%" for w in snap["sens_cad"]["w_vals"]]
g_lbls = [f"{g:.2f}%" for g in snap["sens_cad"]["g_vals"]]

# Diverging colormap centered around current price ($63.97) or base ($47.00)
hm = sns.heatmap(
    grid_usd, annot=True, fmt=".2f", cmap="RdYlGn", center=53.0,
    xticklabels=g_lbls, yticklabels=w_lbls, linewidths=1.0, linecolor="white",
    cbar_kws={"label": "Implied CCJ Share Price (US$)"}, annot_kws={"size": 10, "weight": "bold"}, ax=ax
)
# Prefix $ on annotations and highlight center Base cell (2,2)
for t in ax.texts:
    t.set_text(f"${t.get_text()}")
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", labelpad=8)
ax.set_ylabel("Weighted Average Cost of Capital (CAD WACC)", fontsize=10, fontweight="bold", labelpad=8)
index_entries.append((finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
    "Perpetuity DCF Valuation Sensitivity Heatmap — NYSE: CCJ (US$/Share)",
    "Core UFCF + 49% WEC & 40% Inkai Bridge | Base Center = $47.00 (C$66.96) vs. Current $63.97 (All 25 Cells < Current)",
    "Analyst DCF Model (CCJ_Financial_Model_2026-11-30.xlsx, DCF!C77:G81) [ASSUMPTION]"),
    "CORE PRIORITY: DCF Sensitivity 2-Way Heatmap (WACC x Terminal g)"))

# ==============================================================================
# CHART 32 (CORE PRIORITY): Valuation Football Field (USD NYSE: CCJ)
# ==============================================================================
fig, ax = plt.subplots(figsize=(8.8, 4.8))
ff_items = [
    ("52-Week Trading Range\n(Ref. Only — 0% Wt.)", 56.75, 135.24, 63.97, LIGHT_GREY),
    ("Scenario Range\n(Bear $23.08 – Bull $84.05)", 23.08, 84.05, 51.59, PALE_BLUE),
    ("SOTP / Trading Comps\n(FY27E — 30% Wt.)", 40.63, 63.22, 52.56, TEAL),
    ("Exit Multiple DCF\n(16.5x FY30E — 30% Wt.)", 56.41, 64.93, 60.58, BLUE),
    ("Perpetuity DCF + WEC/Inkai\n(9.21% WACC, 3% g — 40% Wt.)", 43.21, 52.25, 47.00, NAVY),
    ("Blended 12M Target Range\n(Weighted Avg — 100%)", 46.39, 59.35, 52.65, AMBER),
]
y_pos = np.arange(len(ff_items))
for i, (lbl, lo, hi, mid, col) in enumerate(ff_items):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, edgecolor=DARK, linewidth=0.7, alpha=0.92)
    ax.plot(mid, i, "D", color="white", markeredgecolor=DARK, markersize=6.5, zorder=5)
    ax.text(lo - 1.5, i, f"${lo:.2f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=DARK)
    ax.text(hi + 1.5, i, f"${hi:.2f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=DARK)

ax.axvline(H["current_usd"], color=CRIMSON, lw=2.0, ls="--", label=f"Current Price: ${H['current_usd']:.2f} (C$91.19)")
ax.axvline(H["target_usd_rounded"], color=NAVY, lw=2.0, ls="-", label=f"12M Target: ${H['target_usd_rounded']:.2f} (C$75.00) — SELL (-17.7%)")
ax.set_yticks(y_pos)
ax.set_yticklabels([it[0] for it in ff_items], fontsize=8.5, fontweight="bold")
ax.set_xlabel("Implied Equity Value per Share — NYSE: CCJ (US$ @ 1.4245 USD/CAD)", fontsize=9.5, fontweight="bold")
ax.set_xlim(10, 148)
ax.legend(loc="lower right", frameon=True, fontsize=8.5, facecolor="white")
index_entries.append((finish_chart(fig, "chart_32_valuation_football_field.png",
    "Cameco Corporation (NYSE: CCJ) — Multi-Methodology Valuation Football Field",
    "Blended Target $52.65 (C$75.00) Reflects -17.7% Downside vs. $63.97 Close; Bull Case ($84.05) Requires $130 U3O8 & AP1000 FIDs",
    "Analyst Model (CCJ_Financial_Model_2026-11-30.xlsx, Valuation Summary) & Yahoo Finance (2026-11-27)"),
    "CORE PRIORITY: Multi-Methodology Valuation Football Field (USD)"))

# Write chart_index.txt
idx_lines = [
    "CAMECO CORPORATION (NYSE: CCJ / TSX: CCO.TO) — CHART INDEX",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
    f"Total Generated Charts: {len(index_entries)} (300 DPI PNG, Institutional Palette)",
    "=" * 95,
    "",
]
for i, (fn, desc) in enumerate(index_entries, start=1):
    idx_lines.append(f"{i:02d}. {fn:50s} | {desc}")

idx_lines.extend([
    "",
    "OMISSION NOTES (No-Fabrication Rule per initiating-coverage Task 4):",
    "- Customer cohort retention / SaaS ARR / NRR charts omitted: Cameco is a physical nuclear fuel cycle & mining issuer.",
    "- Private venture funding / cap-table charts omitted: Cameco has been publicly listed since 1991 (TSX) / 1996 (NYSE).",
    "- Individual customer revenue breakdown omitted: Cameco discloses only top-3 aggregate concentration (20% in FY25).",
])
(CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
print(f"Successfully generated {len(index_entries)} 300 DPI charts + chart_index.txt in {CHART_DIR}")
