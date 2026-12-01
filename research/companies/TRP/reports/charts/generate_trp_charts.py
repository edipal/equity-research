#!/usr/bin/env python3
"""Generate 20 institutional 300 DPI charts + chart_index.txt for TC Energy Corporation (TRP)."""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick
import seaborn as sns

DATA_DIR = Path("research/companies/TRP/data")
OUT_DIR = Path("research/companies/TRP/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())

# Institutional Style
plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.5,
    "axes.titlesize": 11.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})

NAVY = "#1F4E79"
BLUE = "#2E75B6"
TEAL = "#2F8F9D"
AMBER = "#C58B2B"
SLATE = "#64748B"
RED = "#B91C1C"
GREEN = "#15803D"
LT_BLUE = "#9DC3E6"

PERIODS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
IDX_NO_LTM = [0, 1, 2, 4, 5, 6, 7, 8]  # skip col index 3 (LTM Q3'26A) for clean annual charts

def pick(arr):
    return [arr[i] for i in IDX_NO_LTM]

def add_footer(fig, source_text: str):
    fig.text(0.01, 0.01, f"Source: {source_text} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#595959", style="italic")

def save_fig(fig, fname: str):
    p = OUT_DIR / fname
    fig.savefig(p, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"Saved {fname}")

def load_yf_close(fn: str) -> pd.Series:
    df = pd.read_csv(DATA_DIR / fn, skiprows=[1, 2], index_col=0, parse_dates=True)
    return pd.to_numeric(df["Close"], errors="coerce").dropna()

# 1. chart_01_stock_price_performance.png (Page 1 Figure 1)
def make_chart_01():
    trp = load_yf_close("trp_usd_history.csv").loc["2024-11-27":]
    sp = load_yf_close("sp500_history.csv").loc["2024-11-27":]
    amlp = load_yf_close("amlp_history.csv").loc["2024-11-27":]
    common = trp.index.intersection(sp.index).intersection(amlp.index)
    trp, sp, amlp = trp.loc[common], sp.loc[common], amlp.loc[common]
    trp_idx = trp / trp.iloc[0] * 100
    sp_idx = sp / sp.iloc[0] * 100
    amlp_idx = amlp / amlp.iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 4.8), gridspec_kw={"height_ratios": [1.5, 1.0]}, sharex=True)
    ax1.plot(trp.index, trp.values, color=NAVY, lw=2.0, label=f"NYSE: TRP (${trp.iloc[-1]:.2f})")
    ax1.axhline(65.00, color=GREEN, ls="--", lw=1.3, label="12M Target Price ($65.00 USD)")
    ax1.fill_between(trp.index, 52.71, 71.47, color=LT_BLUE, alpha=0.14, label="52W Range ($52.71–$71.47)")
    ax1.set_title("TC Energy (NYSE: TRP) — 2-Year Share Price & Relative Performance (as of 2026-11-27)")
    ax1.set_ylabel("Share Price (USD)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.grid(True, alpha=0.6)
    ax1.legend(loc="upper left", fontsize=8, frameon=True)

    ax2.plot(common, trp_idx, color=NAVY, lw=1.8, label=f"TRP ({trp_idx.iloc[-1]-100:+.1f}%)")
    ax2.plot(common, sp_idx, color=AMBER, lw=1.4, label=f"S&P 500 ({sp_idx.iloc[-1]-100:+.1f}%)")
    ax2.plot(common, amlp_idx, color=TEAL, lw=1.4, label=f"AMLP Midstream ETF ({amlp_idx.iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#999999", lw=0.8, ls=":")
    ax2.set_ylabel("Rebased (100)")
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.grid(True, alpha=0.6)
    ax2.legend(loc="upper left", fontsize=8, ncol=3, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Yahoo Finance daily closes (2024-11-27 to 2026-11-27); Analyst 12M Target Price: USD 65.00 (CAD 93.00).")
    save_fig(fig, "chart_01_stock_price_performance.png")

# 2. chart_02_dual_listing_usdcad.png
def make_chart_02():
    trp_u = load_yf_close("trp_usd_history.csv").loc["2024-11-27":]
    trp_c = load_yf_close("trp_cad_history.csv").loc["2024-11-27":]
    fx = load_yf_close("usdcad_history.csv").loc["2024-11-27":]
    fig, ax1 = plt.subplots(figsize=(8.0, 4.2))
    ax1.plot(trp_c.index, trp_c.values, color=NAVY, lw=1.9, label=f"TSX: TRP.TO (C${trp_c.iloc[-1]:.2f})")
    ax1.plot(trp_u.index, trp_u.values, color=TEAL, lw=1.8, label=f"NYSE: TRP (${trp_u.iloc[-1]:.2f})")
    ax1.set_ylabel("Share Price (CAD / USD)")
    ax1.set_title("Dual-Listing Price Parity (TSX: TRP.TO vs. NYSE: TRP) & USD/CAD Spot Rate")
    ax1.grid(True, alpha=0.5)
    ax2 = ax1.twinx()
    ax2.plot(fx.index, fx.values, color=AMBER, lw=1.3, ls="--", label=f"USD/CAD ({fx.iloc[-1]:.4f})")
    ax2.set_ylabel("USD/CAD Spot Rate", color=AMBER)
    ax2.tick_params(axis="y", labelcolor=AMBER)
    ax1.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    lines1, lbls1 = ax1.get_legend_handles_labels()
    lines2, lbls2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, lbls1 + lbls2, loc="upper left", fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Yahoo Finance daily closes (TRP, TRP.TO, CAD=X) through 2026-11-27.")
    save_fig(fig, "chart_02_dual_listing_usdcad.png")

# 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY)
def make_chart_03():
    rs = SNAP["rev_segments"]
    can = [v/1000 for v in pick(rs["Canadian Natural Gas Pipelines"])]
    us  = [v/1000 for v in pick(rs["U.S. Natural Gas Pipelines"])]
    mex = [v/1000 for v in pick(rs["Mexico Natural Gas Pipelines"])]
    pwr = [v/1000 for v in pick(rs["Power and Energy Solutions"])]
    tot = [v/1000 for v in pick(rs["Total Consolidated Revenue (Continuing Ops)"])]

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(PERIODS))
    ax.stackplot(x, us, can, mex, pwr,
                 labels=["U.S. Natural Gas Pipelines", "Canadian Natural Gas Pipelines", "Mexico Natural Gas Pipelines", "Power & Energy Solutions"],
                 colors=[NAVY, BLUE, TEAL, AMBER], alpha=0.88)
    for i, t in enumerate(tot):
        ax.text(i, t + 0.45, f"C${t:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#111827")
    ax.axvline(2.5, color="#374151", ls="--", lw=1.0)
    ax.text(2.6, max(tot)*1.08, "Projected [ASSUMPTION] →", fontsize=8, color="#374151", style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(PERIODS)
    ax.set_ylim(0, max(tot)*1.18)
    ax.set_ylabel("Revenue (CAD Billions)")
    ax.set_title("TC Energy Continuing Operations Revenue by Segment (FY2023A–FY2030E)")
    ax.grid(True, axis="y", alpha=0.5)
    ax.legend(loc="upper left", ncol=2, fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "FY2025 Form 40-F Note 5, Q3 2026 Form 6-K, and Financial Model Base Case [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")

# 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY)
def make_chart_04():
    rg = SNAP["rev_geo"]
    us   = np.array(pick(rg["United States"])) / 1000
    cdom = np.array(pick(rg["Canada – Domestic"])) / 1000
    cexp = np.array(pick(rg["Canada – Export"])) / 1000
    mex  = np.array(pick(rg["Mexico"])) / 1000
    tot  = us + cdom + cexp + mex

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(PERIODS))
    w = 0.58
    ax.bar(x, us, w, label="United States", color=NAVY)
    ax.bar(x, cdom, w, bottom=us, label="Canada – Domestic", color=BLUE)
    ax.bar(x, cexp, w, bottom=us+cdom, label="Canada – Export", color=LT_BLUE)
    ax.bar(x, mex, w, bottom=us+cdom+cexp, label="Mexico", color=TEAL)
    for i, t in enumerate(tot):
        ax.text(i, t + 0.35, f"C${t:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.axvline(2.5, color="#374151", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(PERIODS)
    ax.set_ylim(0, max(tot)*1.17)
    ax.set_ylabel("Revenue (CAD Billions)")
    ax.set_title("TC Energy Revenue by Geography (FY2023A–FY2030E, Continuing Ops)")
    ax.grid(True, axis="y", alpha=0.5)
    ax.legend(loc="upper left", ncol=2, fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "FY2025 Form 40-F Note 5 Geographic Information & Financial Model Base Case [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")

# 5. chart_05_comparable_ebitda_by_segment.png
def make_chart_05():
    eb = SNAP["comp_ebitda_seg"]
    us  = np.array(pick(eb["U.S. Natural Gas Pipelines"])) / 1000
    can = np.array(pick(eb["Canadian Natural Gas Pipelines"])) / 1000
    mex = np.array(pick(eb["Mexico Natural Gas Pipelines"])) / 1000
    pwr = np.array(pick(eb["Power and Energy Solutions"])) / 1000
    tot = np.array(pick(eb["Total Comparable EBITDA (Non-GAAP, Continuing Ops)"])) / 1000

    fig, ax = plt.subplots(figsize=(8.2, 4.6))
    x = np.arange(len(PERIODS))
    w = 0.58
    ax.bar(x, us, w, label="U.S. NG Pipelines", color=NAVY)
    ax.bar(x, can, w, bottom=us, label="Canadian NG Pipelines", color=BLUE)
    ax.bar(x, mex, w, bottom=us+can, label="Mexico NG Pipelines", color=TEAL)
    ax.bar(x, pwr, w, bottom=us+can+mex, label="Power & Energy Solutions", color=AMBER)
    for i, t in enumerate(tot):
        ax.text(i, t + 0.3, f"C${t:.2f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax.axvline(2.5, color="#374151", ls="--", lw=1.0)
    ax.text(3, 15.6, "FY26E Guid: C$11.8–12.0B | FY27E: C$12.3–12.5B | 2026–31 CAGR: 5–7%", fontsize=8, color=NAVY, fontweight="bold", ha="center")
    ax.set_xticks(x)
    ax.set_xticklabels(PERIODS)
    ax.set_ylim(0, 16.8)
    ax.set_ylabel("Comparable EBITDA (CAD Billions)")
    ax.set_title("Comparable EBITDA by Segment (Non-GAAP, Continuing Operations, FY2023A–FY2030E)")
    ax.grid(True, axis="y", alpha=0.5)
    ax.legend(loc="upper left", ncol=2, fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "FY2025 MD&A p.25, Q3 2026 Form 6-K, & Financial Model Base Case [ASSUMPTION] (Corporate drag netted in total labels).")
    save_fig(fig, "chart_05_comparable_ebitda_by_segment.png")

# 6. chart_06_segment_asset_mix.png
def make_chart_06():
    labels = ["U.S. NG Pipelines\n(C$56.6B | 47.8%)", "Canadian NG Pipelines\n(C$31.4B | 26.5%)",
              "Mexico NG Pipelines\n(C$16.3B | 13.8%)", "Power & Energy Solutions\n(C$10.8B | 9.1%)", "Corporate\n(C$3.5B | 2.9%)"]
    vals = [56617, 31371, 16342, 10764, 3460]
    colors = [NAVY, BLUE, TEAL, AMBER, SLATE]
    fig, ax = plt.subplots(figsize=(7.6, 4.4))
    wedges, _ = ax.pie(vals, colors=colors, startangle=140, wedgeprops=dict(width=0.45, edgecolor="white", lw=1.5))
    ax.text(0, 0, "C$118.6B\nContinuing\nAssets (FY25A)", ha="center", va="center", fontsize=10.5, fontweight="bold", color=NAVY)
    ax.legend(wedges, labels, loc="center left", bbox_to_anchor=(0.95, 0.5), fontsize=8.8, frameon=False)
    ax.set_title("TC Energy Continuing Operations Total Assets by Segment (FY2025A)")
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "FY2025 Form 40-F Note 5 Total Assets by Segment (filed 2026-02-13; excludes C$197M discont. ops).")
    save_fig(fig, "chart_06_segment_asset_mix.png")

# 7. chart_07_ebit_ebitda_margins.png
def make_chart_07():
    rev = np.array(pick(SNAP["is"]["revenue"]))
    ebit = np.array(pick(SNAP["is"]["ebit"]))
    ceb = np.array(pick(SNAP["is"]["comp_ebitda"]))
    ebit_m = ebit / rev * 100
    ceb_m = ceb / rev * 100

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    x = np.arange(len(PERIODS))
    ax.plot(x, ceb_m, marker="o", color=NAVY, lw=2.2, label="Comparable EBITDA Margin (% of Rev, Non-GAAP)")
    ax.plot(x, ebit_m, marker="s", color=TEAL, lw=2.0, label="GAAP Operating Margin (% of Rev, incl. Equity Inc.)")
    for i in range(len(x)):
        ax.text(i, ceb_m[i] + 1.6, f"{ceb_m[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(i, ebit_m[i] - 3.5, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.2, color=TEAL, fontweight="bold")
    ax.axvline(2.5, color="#374151", ls="--", lw=1.0)
    ax.annotate("FY23A CGL C$2.1B\nImpairment", xy=(0, ebit_m[0]), xytext=(0.4, 30),
                arrowprops=dict(arrowstyle="->", color=RED), fontsize=8, color=RED)
    ax.set_xticks(x)
    ax.set_xticklabels(PERIODS)
    ax.set_ylim(25, 86)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax.set_ylabel("Margin (% of Consolidated Revenue)")
    ax.set_title("Profitability Trajectory: Comparable EBITDA Margin & GAAP Operating Margin")
    ax.grid(True, alpha=0.5)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "FY2025 Form 40-F, Q3 2026 6-K, & Financial Model Base Case [ASSUMPTION].")
    save_fig(fig, "chart_07_ebit_ebitda_margins.png")

# 8. chart_08_equity_income_and_distributions.png
def make_chart_08():
    eq_inc = np.array(pick(SNAP["is"]["eq_income"])) / 1000
    # Operating distributions from CF: FY23 1254, FY24 1675, FY25 1616, FY26E-30E = eq_inc * 1.15
    eq_dist = np.array([1.254, 1.675, 1.616] + [v * 1.15 for v in eq_inc[3:]])
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    x = np.arange(len(PERIODS))
    w = 0.36
    ax.bar(x - w/2, eq_inc, w, label="GAAP Income from Equity Investments", color=NAVY)
    ax.bar(x + w/2, eq_dist, w, label="Operating Cash Distributions Received", color=TEAL)
    for i in range(len(x)):
        ax.text(i - w/2, eq_inc[i] + 0.04, f"{eq_inc[i]:.2f}", ha="center", fontsize=7.8, color=NAVY)
        ax.text(i + w/2, eq_dist[i] + 0.04, f"{eq_dist[i]:.2f}", ha="center", fontsize=7.8, color=TEAL)
    ax.axvline(2.5, color="#374151", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(PERIODS)
    ax.set_ylim(0, 2.75)
    ax.set_ylabel("CAD Billions")
    ax.set_title("Equity-Method Affiliates (Bruce Power, Sur de Texas, CGL, NB): Earnings vs. Cash")
    ax.grid(True, axis="y", alpha=0.5)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "FY2025 Form 40-F Note 10 & Statement of Cash Flows; Forecast Base Case [ASSUMPTION] (1.15x cash conversion).")
    save_fig(fig, "chart_08_equity_income_and_distributions.png")

# 9. chart_09_cfo_capex_fcf.png
def make_chart_09():
    cfo = np.array(pick(SNAP["cf"]["cfo"])) / 1000
    cap_tot = (np.abs(np.array(pick(SNAP["cf"]["capex"]))) + np.abs(np.array(pick(SNAP["cf"]["eq_contrib"])))) / 1000
    lfcf = np.array(pick(SNAP["cf"]["lfcf"])) / 1000

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(PERIODS))
    w = 0.34
    ax.bar(x - w/2, cfo, w, label="Operating Cash Flow (CFO)", color=NAVY)
    ax.bar(x + w/2, cap_tot, w, label="Gross Capital Spending (CapEx + Eq. Contrib.)", color=AMBER)
    ax.plot(x, lfcf, marker="o", color=TEAL, lw=2.2, label="Levered Free Cash Flow (CFO - Cap. Spending)")
    ax.axhline(0, color="#374151", lw=0.8)
    for i in range(len(x)):
        ax.text(i, lfcf[i] + (0.35 if lfcf[i] >= 0 else -0.65), f"C${lfcf[i]:+.1f}B", ha="center", fontsize=8.0, color=TEAL, fontweight="bold")
    ax.axvline(2.5, color="#374151", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(PERIODS)
    ax.set_ylim(-6.5, 14.5)
    ax.set_ylabel("CAD Billions")
    ax.set_title("Cash Flow Inflection: CFO, Disciplined Capital Spending & Levered FCF (FY23A–FY30E)")
    ax.grid(True, axis="y", alpha=0.5)
    ax.legend(loc="upper right", fontsize=8.2, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "FY2025 Form 40-F, Q3 2026 6-K, & Financial Model Base Case [ASSUMPTION].")
    save_fig(fig, "chart_09_cfo_capex_fcf.png")

# 10. chart_10_secured_capital_program.png
def make_chart_10():
    # Exact Q3 2026 MD&A p.14 Secured Projects (USD converted at ~1.38-1.42; showing CAD equivalent bars totaling ~C$24.7B)
    projects = [
        ("Regulated Maintenance CapEx (Can + U.S. + Other)", 6.9, SLATE),
        ("Bruce Power Unit 4/5 MCRs & Life Extension", 3.7, AMBER),
        ("Crossroads Expansion (US$1.8B, 2030 AI/Power)", 2.6, NAVY),
        ("U.S. Other Large-Scope / Storage / Virginia", 3.1, BLUE),
        ("Appalachia Supply (US$1.5B, 2030 Power)", 2.1, NAVY),
        ("Heartland & Northwoods (US$1.8B ANR)", 2.6, BLUE),
        ("Pulaski, Maysville & Clark (US$0.9B Coal-to-Gas)", 1.3, BLUE),
        ("NGTL System & CGL Phase 2 Equity (Canada)", 1.2, TEAL),
        ("Mexico (Villa de Reyes South & Tula, US$0.8B)", 1.2, "#7C3AED"),
    ]
    projects.reverse()
    lbls = [p[0] for p in projects]
    vals = [p[1] for p in projects]
    cols = [p[2] for p in projects]

    fig, ax = plt.subplots(figsize=(8.4, 4.7))
    y = np.arange(len(lbls))
    ax.barh(y, vals, color=cols, height=0.62)
    for i, v in enumerate(vals):
        ax.text(v + 0.12, i, f"C${v:.1f}B", va="center", fontsize=8.5, fontweight="bold")
    ax.set_yticks(y)
    ax.set_yticklabels(lbls, fontsize=8.5)
    ax.set_xlim(0, 8.2)
    ax.set_xlabel("Estimated Project Cost (CAD Billions Equivalent — Total C$24.7B Secured)")
    ax.set_title("C$24.7B Secured Capital Program (Q3 2026A; Plus C$6B Pending & >C$40B Origination)")
    ax.grid(True, axis="x", alpha=0.5)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Q3 2026 Form 6-K MD&A p.14 Secured Projects Table (filed 2026-11-05; USD projects translated at FX impact C$4.9B).")
    save_fig(fig, "chart_10_secured_capital_program.png")

# 11. chart_11_deleveraging_debt_ebitda.png
def make_chart_11():
    lev = pick(SNAP["bs"]["adj_lev"])
    cov = pick(SNAP["bs"]["int_cov"])
    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    x = np.arange(len(PERIODS))
    bars = ax1.bar(x, lev, width=0.52, color=[RED if v > 4.75 else NAVY for v in lev], alpha=0.88, label="Adjusted Debt / Adjusted Comp. EBITDA")
    ax1.axhline(4.75, color=RED, ls="--", lw=1.5, label="Management Target Ceiling (4.75x)")
    for i, v in enumerate(lev):
        ax1.text(i, v + 0.08, f"{v:.2f}x", ha="center", fontsize=8.5, fontweight="bold", color=RED if v > 4.75 else NAVY)
    ax1.set_ylim(0, 5.9)
    ax1.set_ylabel("Adjusted Debt / Adjusted Comp. EBITDA (x)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(PERIODS)
    ax1.grid(True, axis="y", alpha=0.5)
    ax2 = ax1.twinx()
    ax2.plot(x, cov, marker="o", color=TEAL, lw=2.0, label="Interest Coverage (Comp. EBITDA / Interest)")
    ax2.set_ylim(2.0, 5.0)
    ax2.set_ylabel("Interest Coverage (x)", color=TEAL)
    ax2.tick_params(axis="y", labelcolor=TEAL)
    ax1.axvline(2.5, color="#374151", ls=":", lw=1.0)
    ax1.set_title("Balance-Sheet Deleveraging Below 4.75x Ceiling & Interest Coverage (FY23A–FY30E)")
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", fontsize=8.0, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Q3 2026 Earnings Release Reconciliation (FY23–25) & Financial Model Base Case [ASSUMPTION] (FY26E–30E).")
    save_fig(fig, "chart_11_deleveraging_debt_ebitda.png")

# 12. chart_12_capital_structure_stack.png
def make_chart_12():
    items = [
        ("Common Equity\n(Market Cap)", 94.14, NAVY),
        ("Senior Notes &\nShort-Term Debt", 50.40, BLUE),
        ("Junior Subordinated\nNotes (Hybrids)", 12.64, TEAL),
        ("Non-Controlling\nInterests (GIP/CFE)", 9.77, AMBER),
        ("Preferred Shares\n(Series 1–10)", 2.26, SLATE),
        ("Less: Unrestricted\nCash", -1.25, GREEN),
    ]
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(items))
    vals = [it[1] for it in items]
    cols = [it[2] for it in items]
    ax.bar(x, vals, color=cols, width=0.55)
    for i, v in enumerate(vals):
        ax.text(i, v + (1.8 if v >= 0 else -4.8), f"C${v:,.1f}B", ha="center", fontsize=8.8, fontweight="bold")
    ax.axhline(0, color="#374151", lw=0.8)
    ax.set_xticks(x)
    ax.set_xticklabels([it[0] for it in items], fontsize=8.5)
    ax.set_ylim(-10, 108)
    ax.set_ylabel("CAD Billions")
    ax.set_title("Multi-Tranche Enterprise Value Bridge & Capital Structure (Q3 2026A; EV = C$168.0B)")
    ax.grid(True, axis="y", alpha=0.5)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Q3 2026 Form 6-K Balance Sheet (2026-09-30) & Market Cap as of 2026-11-27 (USD $63.38 × 1.4245 × 1,042.73M).")
    save_fig(fig, "chart_12_capital_structure_stack.png")

# 13. chart_13_dividend_and_eps_coverage.png
def make_chart_13():
    ceps = pick(SNAP["is"]["comp_eps"])
    geps = pick(SNAP["is"]["diluted_eps_cont"])
    dps  = pick(SNAP["is"]["div_ps"])
    payout = [d / e * 100 for d, e in zip(dps, ceps)]

    fig, ax1 = plt.subplots(figsize=(8.0, 4.3))
    x = np.arange(len(PERIODS))
    w = 0.34
    ax1.bar(x - w/2, ceps, w, label="Comparable Diluted EPS (CAD, Non-GAAP)", color=NAVY)
    ax1.bar(x + w/2, dps, w, label="Common Dividend Declared / Share (CAD)", color=TEAL)
    for i in range(len(x)):
        ax1.text(i - w/2, ceps[i] + 0.08, f"{ceps[i]:.2f}", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax1.text(i + w/2, dps[i] + 0.08, f"{dps[i]:.2f}", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
    ax1.set_ylim(0, 6.2)
    ax1.set_ylabel("CAD per Common Share")
    ax1.set_xticks(x)
    ax1.set_xticklabels(PERIODS)
    ax1.grid(True, axis="y", alpha=0.5)
    ax2 = ax1.twinx()
    ax2.plot(x, payout, marker="s", color=AMBER, lw=2.0, label="EPS Payout Ratio (%)")
    ax2.set_ylim(60, 115)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
    ax2.set_ylabel("Dividend Payout (% of Comp. EPS)", color=AMBER)
    ax2.tick_params(axis="y", labelcolor=AMBER)
    ax1.axvline(2.5, color="#374151", ls="--", lw=1.0)
    ax1.set_title("Earnings Growth Restores Dividend Coverage Cushion (FY23A–FY30E, +3.5% Div Growth)")
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.0, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "FY2025 Form 40-F, Q3 2026 Form 6-K, & Financial Model Base Case [ASSUMPTION] (FY23–24 DPS pre-spinoff).")
    save_fig(fig, "chart_13_dividend_and_eps_coverage.png")

# 14. chart_14_operating_flows_by_region.png
def make_chart_14():
    regions = ["U.S. Natural Gas\nPipelines", "Canadian Natural Gas\nPipelines", "Mexico Natural Gas\nPipelines", "U.S. Power Gen\nDeliveries (Sub)", "NGTL System\nReceipts (Sub)"]
    flows = [27.0, 24.3, 3.7, 3.7, 14.3]
    yoy = ["+3% YoY", "+6% YoY", "+8% YoY", "+2% YoY", "+2% YoY"]
    cols = [NAVY, BLUE, TEAL, AMBER, LT_BLUE]
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    x = np.arange(len(regions))
    ax.bar(x, flows, color=cols, width=0.52)
    for i, (f, g) in enumerate(zip(flows, yoy)):
        ax.text(i, f + 0.6, f"{f:.1f} Bcf/d\n({g})", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(regions, fontsize=8.5)
    ax.set_ylim(0, 33)
    ax.set_ylabel("Daily Average Throughput (Bcf/d)")
    ax.set_title("Q3 2026 Continental Pipeline Throughput: 55.0 Bcf/d Total (>30% of North American Gas)")
    ax.grid(True, axis="y", alpha=0.5)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Q3 2026 Form 6-K Operational Highlights (filed 2026-11-05); Bruce Power Q3 availability 96.6%.")
    save_fig(fig, "chart_14_operating_flows_by_region.png")

# 15. chart_15_peer_ev_ebitda_comparison.png
def make_chart_15():
    peers = SNAP["comps"]["peers"]
    sorted_p = sorted(peers, key=lambda p: p["ev_ebitda"])
    names = [p["name"].split("(")[0].strip() for p in sorted_p]
    vals = [p["ev_ebitda"] for p in sorted_p]
    cols = [AMBER if "TC Energy" in p["name"] else NAVY for p in sorted_p]
    med = SNAP["comps"]["stats"]["Median"]["ev_ebitda"]

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    y = np.arange(len(names))
    ax.barh(y, vals, color=cols, height=0.6)
    ax.axvline(med, color=RED, ls="--", lw=1.4, label=f"8-Peer Median ({med:.1f}x)")
    for i, v in enumerate(vals):
        ax.text(v + 0.25, i, f"{v:.1f}x", va="center", fontsize=8.8, fontweight="bold")
    ax.set_yticks(y)
    ax.set_yticklabels(names, fontsize=8.8)
    ax.set_xlim(0, 20.5)
    ax.set_xlabel("Enterprise Value / LTM EBITDA (x)")
    ax.set_title("Relative Valuation: TC Energy vs. North American Midstream Peers (EV / LTM EBITDA)")
    ax.grid(True, axis="x", alpha=0.5)
    ax.legend(loc="lower right", fontsize=8.8, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Yahoo Finance & Company Filings as of 2026-11-27 (Consistent USD Millions; TRP uses LTM Comp. EBITDA).")
    save_fig(fig, "chart_15_peer_ev_ebitda_comparison.png")

# 16. chart_16_peer_div_yield_vs_ev_ebitda.png
def make_chart_16():
    peers = SNAP["comps"]["peers"]
    fig, ax = plt.subplots(figsize=(8.0, 4.5))
    for p in peers:
        tkr = p["name"].split(":")[-1].replace(")", "").replace("— Subject", "").replace(", MLP", "").strip()
        is_trp = "TC Energy" in p["name"]
        x = p["div_yield"] * 100
        y = p["ev_ebitda"]
        sz = p["ev_usd"] / 400.0
        ax.scatter(x, y, s=sz, color=AMBER if is_trp else NAVY, alpha=0.82 if is_trp else 0.68, edgecolors="black", lw=1.2 if is_trp else 0.7, zorder=5 if is_trp else 3)
        dx = 0.14 if tkr not in ("PBA", "ENB") else -0.35
        dy = 0.35 if tkr != "KMI" else -0.65
        ax.text(x + dx, y + dy, tkr, fontsize=9, fontweight="bold" if is_trp else "normal", color=RED if is_trp else "#111827")
    ax.axhline(SNAP["comps"]["stats"]["Median"]["ev_ebitda"], color=SLATE, ls="--", lw=1.0, label="Peer Median EV/EBITDA (13.9x)")
    ax.axvline(SNAP["comps"]["stats"]["Median"]["div_yield"]*100, color=TEAL, ls=":", lw=1.0, label="Peer Median Div Yield (4.5%)")
    ax.set_xlabel("Annualized Dividend Yield (%)")
    ax.set_ylabel("EV / LTM EBITDA (x)")
    ax.set_xlim(1.0, 7.0)
    ax.set_ylim(9.5, 19.0)
    ax.set_title("Midstream Peer Map: EV / LTM EBITDA vs. Dividend Yield (Bubble Size = EV)")
    ax.grid(True, alpha=0.5)
    ax.legend(loc="upper right", fontsize=8.3, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "Yahoo Finance & Company Filings as of 2026-11-27 (Consistent USD EV).")
    save_fig(fig, "chart_16_peer_div_yield_vs_ev_ebitda.png")

# 17. chart_17_ufcf_bridge_dcf.png
def make_chart_17():
    lbls = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "Terminal\nNorm."]
    ufcf = [v/1000 for v in SNAP["dcf"]["ufcf_explicit"]] + [SNAP["dcf"]["ufcf_term_norm"]/1000]
    cols = [NAVY]*5 + [TEAL]
    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    x = np.arange(len(lbls))
    ax.bar(x, ufcf, color=cols, width=0.52)
    for i, v in enumerate(ufcf):
        ax.text(i, v + 0.18, f"C${v:.2f}B", ha="center", fontsize=8.8, fontweight="bold", color=TEAL if i == 5 else NAVY)
    ax.axvline(4.5, color="#374151", ls="--", lw=1.0)
    ax.text(5.0, 8.95, "Steady-State\n1.25x D&A CapEx", ha="center", fontsize=7.8, color=TEAL, style="italic")
    ax.set_xticks(x)
    ax.set_xticklabels(lbls)
    ax.set_ylim(0, 9.8)
    ax.set_ylabel("Unlevered Free Cash Flow (CAD Billions)")
    ax.set_title("DCF Unlevered Free Cash Flow Profile (FY26E–FY30E Explicit & Terminal Normalization)")
    ax.grid(True, axis="y", alpha=0.5)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "TRP_Financial_Model_2026-11-30.xlsx (DCF tab, Base Case, SBC expensed) [ASSUMPTION].")
    save_fig(fig, "chart_17_ufcf_bridge_dcf.png")

# 18. chart_18_scenario_comparison.png
def make_chart_18():
    scens = ["Bear Case\n(25% Prob)", "Base Case\n(50% Prob)", "Bull Case\n(25% Prob)", "Prob-Wtd\nExpected"]
    usd = [47.47, 65.39, 86.89, 66.29]
    cad = [67.62, 93.15, 123.77, 94.42]
    eb30 = [12.53, 14.47, 16.59, 14.51]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.4, 4.2))
    x = np.arange(len(scens))
    cols = [RED, NAVY, GREEN, TEAL]
    ax1.bar(x, usd, color=cols, width=0.55)
    ax1.axhline(63.38, color=AMBER, ls="--", lw=1.4, label="Current ($63.38)")
    for i, (u, c) in enumerate(zip(usd, cad)):
        ax1.text(i, u + 2.0, f"${u:.2f}\n(C${c:.0f})", ha="center", fontsize=8.0, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(scens, fontsize=8.2)
    ax1.set_ylim(0, 105)
    ax1.set_ylabel("Implied Share Price (USD)")
    ax1.set_title("Implied Share Price by Scenario")
    ax1.grid(True, axis="y", alpha=0.5)
    ax1.legend(loc="upper left", fontsize=8)

    ax2.bar(x[:3], eb30[:3], color=cols[:3], width=0.52)
    for i, e in enumerate(eb30[:3]):
        ax2.text(i, e + 0.35, f"C${e:.2f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(x[:3])
    ax2.set_xticklabels(["Bear (2.4% CAGR)", "Base (5.0% CAGR)", "Bull (7.5% CAGR)"], fontsize=8.2)
    ax2.set_ylim(0, 19.5)
    ax2.set_ylabel("FY2030E Comparable EBITDA (CAD B)")
    ax2.set_title("FY2030E Comparable EBITDA Trajectory")
    ax2.grid(True, axis="y", alpha=0.5)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "TRP_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs, Live Case Toggle) [ASSUMPTION].")
    save_fig(fig, "chart_18_scenario_comparison.png")

# 19. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY)
def make_chart_28():
    grid = np.array(SNAP["dcf"]["sens_perp_grid"])
    w_lbls = [f"{w*100:.2f}%" for w in SNAP["dcf"]["sens_wacc_axes"]]
    g_lbls = [f"{g*100:.2f}%" for g in SNAP["dcf"]["sens_g_axes"]]

    fig, ax = plt.subplots(figsize=(7.6, 4.6))
    sns.heatmap(grid, annot=True, fmt=".2f", cmap="RdYlGn", center=63.38,
                xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
                cbar_kws={"label": "Implied Share Price (USD)"}, ax=ax)
    # Add $ prefix to annotations and highlight center Base cell (2,2)
    for t in ax.texts:
        t.set_text(f"${t.get_text()}")
        t.set_fontsize(9.5)
        t.set_fontweight("bold")
    rect = plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8)
    ax.add_patch(rect)
    ax.set_xlabel("Terminal Growth Rate (g)")
    ax.set_ylabel("CAD WACC (%)")
    ax.set_title("DCF Perpetuity Sensitivity Matrix — Implied NYSE: TRP Share Price (USD)\nCenter Box: Base Case WACC 6.57% / g 2.50% = $63.60 USD (C$90.60 CAD)")
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "TRP_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity; Current Price = $63.38 USD).")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")

# 20. chart_32_valuation_football_field.png (CORE PRIORITY)
def make_chart_32():
    ff = SNAP["football_field"][:5]  # 5 methodologies
    lbls = [
        "DCF — Perpetuity Growth\n(25% Wt | WACC 6.57%, g 2.5%)",
        "DCF — Exit Multiple\n(25% Wt | 14.0x FY30E EBITDA)",
        "Trading Comps — EV/EBITDA\n(50% Wt | 13.0x–14.8x FY27E)",
        "Trading Comps — Fwd P/E\n(0% Wt Cross-Check | 21.1x Med)",
        "Dividend Yield Band\n(0% Wt Cross-Check | 3.5%–4.5%)",
    ]
    lows  = [x["low_usd"] for x in ff]
    bases = [x["base_usd"] for x in ff]
    highs = [x["high_usd"] for x in ff]
    lbls.reverse(); lows.reverse(); bases.reverse(); highs.reverse()

    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    y = np.arange(len(lbls))
    colors = [SLATE, SLATE, BLUE, TEAL, NAVY]
    for i in range(len(lbls)):
        ax.barh(i, highs[i] - lows[i], left=lows[i], height=0.48, color=colors[i], alpha=0.82, edgecolor=NAVY, lw=0.8)
        ax.plot(bases[i], i, "D", color="white", markeredgecolor="black", ms=6.5, zorder=5)
        ax.text(lows[i] - 0.8, i, f"${lows[i]:.2f}", va="center", ha="right", fontsize=8.2, fontweight="bold")
        ax.text(highs[i] + 0.8, i, f"${highs[i]:.2f}", va="center", ha="left", fontsize=8.2, fontweight="bold")
    ax.axvline(63.38, color=RED, ls="--", lw=1.6, label="Current Price: $63.38 (C$89.84)")
    ax.axvline(65.00, color=GREEN, ls="-", lw=1.8, label="12M Target Price: $65.00 (C$93.00)")
    ax.set_yticks(y)
    ax.set_yticklabels(lbls, fontsize=8.5)
    ax.set_xlim(42, 88)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price (USD — NYSE: TRP)")
    ax.set_title("TC Energy Valuation Football Field — Multi-Methodology Summary (HOLD | Target: $65.00)")
    ax.grid(True, axis="x", alpha=0.5)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    add_footer(fig, "TRP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; diamonds denote Base Case point estimates).")
    save_fig(fig, "chart_32_valuation_football_field.png")

if __name__ == "__main__":
    makers = [
        make_chart_01, make_chart_02, make_chart_03, make_chart_04, make_chart_05,
        make_chart_06, make_chart_07, make_chart_08, make_chart_09, make_chart_10,
        make_chart_11, make_chart_12, make_chart_13, make_chart_14, make_chart_15,
        make_chart_16, make_chart_17, make_chart_18, make_chart_28, make_chart_32,
    ]
    for fn in makers:
        fn()

    # Write chart_index.txt
    index_lines = [
        "TC ENERGY CORPORATION (NYSE: TRP | TSX: TRP.TO) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        "Total Generated Charts: 20 (including all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "=" * 90,
        "01 | chart_01_stock_price_performance.png       | Figure 1: NYSE: TRP 2Y Price vs S&P 500 & AMLP (Page 1)",
        "02 | chart_02_dual_listing_usdcad.png           | Figure 2: Dual-Listing Parity (TSX: TRP.TO vs NYSE: TRP) & USD/CAD",
        "03 | chart_03_revenue_by_product_stacked_area.png | Figure 3 [CORE]: Continuing Operations Revenue by Segment (FY23A–FY30E)",
        "04 | chart_04_revenue_by_geography_stacked_bar.png| Figure 4 [CORE]: Revenue by Geography (FY23A–FY30E)",
        "05 | chart_05_comparable_ebitda_by_segment.png  | Figure 5: Non-GAAP Comparable EBITDA by Segment & Guidance (FY23A–FY30E)",
        "06 | chart_06_segment_asset_mix.png             | Figure 6: Continuing Operations Total Assets by Segment (FY2025A)",
        "07 | chart_07_ebit_ebitda_margins.png           | Figure 7: Comparable EBITDA & GAAP Operating Margin Trajectory",
        "08 | chart_08_equity_income_and_distributions.png| Figure 8: Equity-Method Affiliates Earnings vs Cash Distributions",
        "09 | chart_09_cfo_capex_fcf.png                 | Figure 9: CFO, Gross Capital Spending & Levered FCF (FY23A–FY30E)",
        "10 | chart_10_secured_capital_program.png       | Figure 10: C$24.7B Secured Capital Program Breakdown (Q3 2026A)",
        "11 | chart_11_deleveraging_debt_ebitda.png      | Figure 11: Adjusted Debt / Adjusted Comparable EBITDA vs 4.75x Ceiling",
        "12 | chart_12_capital_structure_stack.png       | Figure 12: Multi-Tranche Enterprise Value Bridge (Q3 2026A)",
        "13 | chart_13_dividend_and_eps_coverage.png     | Figure 13: Comparable EPS vs Common Dividend & Payout Coverage",
        "14 | chart_14_operating_flows_by_region.png     | Figure 14: Q3 2026 Daily Pipeline Throughput by Region (55.0 Bcf/d)",
        "15 | chart_15_peer_ev_ebitda_comparison.png     | Figure 15: Peer Relative Valuation — EV / LTM EBITDA (8 Peers)",
        "16 | chart_16_peer_div_yield_vs_ev_ebitda.png   | Figure 16: Peer Map — EV / LTM EBITDA vs Dividend Yield",
        "17 | chart_17_ufcf_bridge_dcf.png               | Figure 17: DCF Explicit UFCF & Steady-State Terminal Normalization",
        "18 | chart_18_scenario_comparison.png           | Figure 18: Bear / Base / Bull Implied Share Price & FY30E EBITDA",
        "19 | chart_28_dcf_sensitivity_heatmap.png       | Figure 19 [CORE]: 5x5 DCF Perpetuity Sensitivity Heatmap (WACC vs g)",
        "20 | chart_32_valuation_football_field.png      | Figure 20 [CORE]: Multi-Methodology Valuation Football Field",
        "=" * 90,
        "OMISSIONS LOG (No-Fabrication Rule):",
        "- SaaS cohort/ARR/NRR, unit pricing/ASP, and private funding charts omitted as not applicable to regulated pipeline/nuclear infrastructure.",
        "- Precedent M&A deal multiple scatter omitted (0% weight; no comparable mega-cap Canadian/U.S. pipeline take-privates).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(index_lines) + "\n")
    print("Wrote chart_index.txt (20 charts)")
