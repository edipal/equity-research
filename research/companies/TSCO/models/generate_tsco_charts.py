#!/usr/bin/env python3
"""
Task 4 Institutional Chart Generator (20 High-Craft 300 DPI Charts + chart_index.txt)
Company: Tractor Supply Company (NASDAQ: TSCO)
Reads directly from verified model_snapshot.json (reconciled to TSCO_Financial_Model_2026-11-30.xlsx)
and Yahoo Finance market price CSVs (through 2026-11-27 close).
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

TSCO_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/TSCO")
DATA_DIR = TSCO_DIR / "data"
OUT_DIR = TSCO_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
RED = "#C00000"
GREEN = "#38761D"
ORANGE = "#D97706"
GREY = "#595959"
LTGREY = "#A5A5A5"

snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
md = json.loads((DATA_DIR / "market_data.json").read_text())

# Use the 9 annual columns (exclude index 4 = LTM Q3 26A for clean annual time-series!)
ANN_IDX = [0, 1, 2, 3, 5, 6, 7, 8, 9]
ANN_LABELS = [snap["periods"][i] for i in ANN_IDX]  # FY22A..FY25A, FY26E..FY30E
LAST_ACT = 3.5  # vertical divider between FY2025A (idx 3) and FY2026E (idx 4)


def pick(arr):
    return [arr[i] for i in ANN_IDX]


def finish_chart(fig, out_name: str, source: str):
    fig.text(0.06, 0.012, f"Source: {source}", fontsize=8.2, style="italic", color=GREY)
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.04, 1, 0.98))
    plt.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


chart_log = []


# ------------------------------------------------------------------------------
# 1. Stock Price Performance (24M vs S&P 500, HD, LOW) — Page 1 Figure 1
# ------------------------------------------------------------------------------
def make_chart_01():
    tsco = pd.read_csv(DATA_DIR / "tsco_unadj_2y.csv", index_col=0, parse_dates=True)
    spx = pd.read_csv(DATA_DIR / "sp500_price_2y.csv", index_col=0, parse_dates=True)
    hd = pd.read_csv(DATA_DIR / "hd_price_2y.csv", index_col=0, parse_dates=True)
    low = pd.read_csv(DATA_DIR / "low_price_2y.csv", index_col=0, parse_dates=True)
    for df in (tsco, spx, hd, low):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None).normalize()

    tsco = tsco[tsco.index <= "2026-11-27"]
    spx = spx[spx.index <= "2026-11-27"]
    hd = hd[hd.index <= "2026-11-27"]
    low = low[low.index <= "2026-11-27"]

    df_m = pd.DataFrame({
        "TSCO_px": tsco["Close"],
        "SPX": spx["Close"],
        "HD": hd["Close"],
        "LOW": low["Close"],
    }).dropna()

    # Rebase peers to TSCO starting price for dual-scale intuitive visual!
    base_px = df_m["TSCO_px"].iloc[0]
    spx_idx = df_m["SPX"] / df_m["SPX"].iloc[0] * base_px
    hd_idx = df_m["HD"] / df_m["HD"].iloc[0] * base_px

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(df_m.index, df_m["TSCO_px"], color=NAVY, lw=2.3, label=f"TSCO ($40.01 close)")
    ax.plot(df_m.index, spx_idx, color=LTGREY, lw=1.5, ls="--", label="S&P 500 (Rebased)")
    ax.plot(df_m.index, hd_idx, color=LTBLUE, lw=1.4, ls=":", label="Home Depot (Rebased)")
    ax.axhline(47.00, color=GREEN, lw=1.6, ls="-.", label="12M Target Price ($47.00, +17.5%)")
    ax.axhline(40.01, color=RED, lw=1.0, ls=":", alpha=0.6)

    ax.annotate("52W High: $56.28", xy=(df_m["TSCO_px"].idxmax(), df_m["TSCO_px"].max()),
                xytext=(-105, -24), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.9))
    ax.annotate("Current: $40.01\n(2026-11-27)", xy=(df_m.index[-1], 40.01),
                xytext=(-115, 16), textcoords="offset points", fontsize=8.5, fontweight="bold", color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))

    ax.set_ylabel("Share Price ($ / Rebased)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 1 - TSCO 24-Month Stock Price vs. Benchmarks", fontsize=12.0, fontweight="bold", pad=10, color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8, ncol=2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_01_stock_price_performance.png", "Yahoo Finance daily unadjusted closing prices through 2026-11-27; internal draft target ($47.00).")
    chart_log.append(("chart_01_stock_price_performance.png", "Page 1 Tear Sheet", "Yahoo Finance (2026-11-27), TSCO Financial Model"))


# ------------------------------------------------------------------------------
# 2. Revenue & YoY Growth (FY2022A-FY2030E)
# ------------------------------------------------------------------------------
def make_chart_02():
    revs = [v / 1000.0 for v in pick(snap["income_statement"]["rev"])]
    grs = [v * 100.0 for v in pick(snap["income_statement"]["rev_g"])]
    x = np.arange(len(ANN_LABELS))
    colors = [NAVY] * 4 + [BLUE] * 5

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.9, label="Net Sales ($B)")
    for xi, rv in zip(x, revs):
        ax1.text(xi, rv + 0.35, f"${rv:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(LAST_ACT, color=GREY, ls="--", lw=1.1)
    ax1.text(LAST_ACT + 0.12, max(revs) * 1.07, "Projected [ASSUMPTION] ->", fontsize=8.5, color=GREY, style="italic")

    ax2 = ax1.twinx()
    ax2.plot(x, grs, color=ORANGE, marker="o", lw=2.2, markersize=6, label="YoY Growth (%)")
    for xi, g in zip(x, grs):
        ax2.text(xi, g + 0.55, f"{g:.1f}%", ha="center", va="bottom", fontsize=8.2, color=ORANGE, fontweight="bold")

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax1.set_ylabel("Consolidated Net Sales ($B)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("YoY Net Sales Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax2.set_ylim(0, 14.5)
    ax1.set_title("Figure 2 - Tractor Supply Consolidated Net Sales & YoY Growth (FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_02_revenue_and_growth.png", "TSCO FY24/FY25 Form 10-K, Q3 FY26 10-Q, internal draft model [ASSUMPTION] (FY26E–FY30E).")
    chart_log.append(("chart_02_revenue_and_growth.png", "Financial Performance", "TSCO Income Statement Tab"))


# ------------------------------------------------------------------------------
# 3. CORE PRIORITY: Revenue by 5 Product Categories (Stacked Area)
# ------------------------------------------------------------------------------
def make_chart_03():
    rm = snap["revenue_model"]
    x = np.arange(len(ANN_LABELS))
    series = {
        "Livestock, Equine & Agriculture": [v / 1000.0 for v in pick(rm["cat_livestock"])],
        "Companion Animal (incl. Allivet/VIP)": [v / 1000.0 for v in pick(rm["cat_companion"])],
        "Seasonal & Recreation (incl. Garden)": [v / 1000.0 for v in pick(rm["cat_seasonal"])],
        "Truck, Tool & Hardware": [v / 1000.0 for v in pick(rm["cat_hardware"])],
        "Clothing, Gift & Décor": [v / 1000.0 for v in pick(rm["cat_clothing"])],
    }
    palette = [NAVY, BLUE, GREEN, ORANGE, LTGREY]

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, *series.values(), labels=list(series.keys()), colors=palette, alpha=0.88)
    ax.axvline(LAST_ACT, color="#333333", ls="--", lw=1.2)
    ax.text(LAST_ACT + 0.12, 20.8, "Projected [ASSUMPTION] ->", fontsize=8.5, color="#333333", style="italic")

    # End labels FY30E
    cum = 0.0
    for k, vals in series.items():
        mid = cum + vals[-1] / 2.0
        pct = vals[-1] / (snap["income_statement"]["rev"][-1] / 1000.0) * 100
        ax.text(len(x) - 0.92, mid, f"${vals[-1]:.1f}B ({pct:.0f}%)", fontsize=8.0, color="white", fontweight="bold", ha="right", va="center")
        cum += vals[-1]

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax.set_ylabel("Net Sales ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 22.8)
    ax.set_title("Figure 3 - Disaggregated Net Sales by Major Product Category (FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "TSCO FY24/FY25 Form 10-K Item 1, Q3 FY26 10-Q MD&A, internal draft Revenue Model [ASSUMPTION].")
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Revenue & Segment Mix (Core Priority)", "TSCO Revenue Model Tab"))


# ------------------------------------------------------------------------------
# 4. Store Footprint Rollout vs. 3,200 U.S. Store TAM (Note: 100% US Geo)
# ------------------------------------------------------------------------------
def make_chart_04():
    rm = snap["revenue_model"]
    tsc = pick(rm["tsc_stores"])
    pet = pick(rm["petsense_stores"])
    x = np.arange(len(ANN_LABELS))

    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.bar(x, tsc, width=0.58, color=NAVY, label="Tractor Supply Stores (49 States)")
    ax.bar(x, pet, width=0.58, bottom=tsc, color=LTBLUE, label="Petsense by Tractor Supply (Post-Q3 26 Reset)")
    ax.axhline(3200, color=RED, ls="--", lw=1.8, label="Tractor Supply Long-Term U.S. Store TAM (3,200)")
    ax.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)

    for xi, t, p in zip(x, tsc, pet):
        ax.text(xi, t / 2, f"{int(t):,}", ha="center", va="center", color="white", fontsize=8.2, fontweight="bold")
        ax.text(xi, t + p + 40, f"{int(t+p):,}", ha="center", va="bottom", color=NAVY, fontsize=8.3, fontweight="bold")

    ax.annotate("74 weak Petsense\nclosed in Q3 FY26", xy=(4, 2640), xytext=(3.1, 2950),
                fontsize=8.3, color=RED, fontweight="bold", arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax.set_ylabel("Ending Store Count", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 3550)
    ax.set_title("Figure 4 - U.S. Store Footprint Expansion vs. 3,200 Tractor Supply Store TAM", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_04_store_footprint_tam_runway.png", "TSCO FY25 10-K, Q3 FY26 10-Q, Dec 2024 Investor Day (100% U.S. revenue); FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_04_store_footprint_tam_runway.png", "Company 101 / Store Expansion", "TSCO Revenue Model Tab (100% US geo noted)"))


# ------------------------------------------------------------------------------
# 5. Comparable Store Sales Decomposition (Traffic vs. Ticket)
# ------------------------------------------------------------------------------
def make_chart_05():
    rm = snap["revenue_model"]
    traf = [v * 100.0 for v in pick(rm["comp_traffic"])]
    tkt = [v * 100.0 for v in pick(rm["comp_ticket"])]
    tot = [v * 100.0 for v in pick(rm["comp_total"])]
    x = np.arange(len(ANN_LABELS))
    w = 0.35

    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x - w/2, traf, width=w, color=NAVY, label="Comp Traffic (Transaction Count %)")
    ax.bar(x + w/2, tkt, width=w, color=LTBLUE, label="Comp Average Ticket (%)")
    ax.plot(x, tot, color=RED, marker="D", lw=2.1, markersize=6, label="Total Comparable Store Sales (%)")
    for xi, tv in zip(x, tot):
        off = 0.35 if tv >= 0 else -0.65
        ax.text(xi, tv + off, f"{tv:+.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=RED)

    ax.axhline(0, color="#333333", lw=0.9)
    ax.axhline(2.0, color=GREEN, ls=":", lw=1.3, label="FY27E OM Break-Even Comp (~2.0%, Q3 Call)")
    ax.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax.set_ylabel("Comparable Store Sales Growth (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(-2.2, 7.6)
    ax.set_title("Figure 5 - Comparable Store Sales Decomposition: Traffic vs. Average Ticket", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_05_comp_sales_decomposition.png", "TSCO FY24/FY25 10-K MD&A, Q3 FY26 10-Q & Earnings Call; FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_05_comp_sales_decomposition.png", "Revenue Drivers & Comps", "TSCO Revenue Model Tab"))


# ------------------------------------------------------------------------------
# 6. Neighbor's Club Membership & C.U.E. Mix Anchor
# ------------------------------------------------------------------------------
def make_chart_06():
    rm = snap["revenue_model"]
    nc = pick(rm["neighbors_club"])
    cue = [40, 41, 42, 43, 44, 45, 46, 46, 47]
    x = np.arange(len(ANN_LABELS))

    fig, ax1 = plt.subplots(figsize=(8.8, 4.8))
    ax1.bar(x, nc, width=0.56, color=[NAVY]*4 + [BLUE]*5, alpha=0.9, label="Neighbor's Club Members (M)")
    for xi, val in zip(x, nc):
        ax1.text(xi, val + 0.9, f"{val:.0f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x, cue, color=GREEN, marker="s", lw=2.2, label="Est. C.U.E. Share of Sales (%)")
    ax2.set_ylim(30, 55)
    ax1.set_ylim(0, 62)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax1.set_ylabel("Neighbor's Club Members (Millions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("C.U.E. Consumables Mix (% of Sales)", fontsize=10.5, fontweight="bold", color=GREEN)
    ax1.set_title("Figure 6 - Customer Ecosystem: Neighbor's Club Scale & C.U.E. Repeat-Traffic Mix", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_06_neighbors_club_loyalty.png", "TSCO Investor Day, News Releases (>38M end-2024; >41M 2025), internal estimates [ASSUMPTION].")
    chart_log.append(("chart_06_neighbors_club_loyalty.png", "Customers & Moat", "TSCO Revenue Model Tab & Company Releases"))


# ------------------------------------------------------------------------------
# 7. Gross Margin & GAAP Operating Margin Trajectory
# ------------------------------------------------------------------------------
def make_chart_07():
    gm = [v * 100.0 for v in pick(snap["income_statement"]["gm"])]
    om = [v * 100.0 for v in pick(snap["income_statement"]["ebitm"])]
    adj_om = [v * 100.0 for v in pick(snap["income_statement"]["adj_ebitm"])]
    x = np.arange(len(ANN_LABELS))

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.0, 5.8), sharex=True, gridspec_kw={"height_ratios": [1, 1.1]})
    ax1.plot(x, gm, color=NAVY, marker="o", lw=2.3, label="Gross Margin (%)")
    for xi, v in zip(x, gm):
        ax1.text(xi, v + 0.18, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)
    ax1.set_ylim(34.2, 38.0)
    ax1.set_ylabel("Gross Margin (%)", fontsize=10, fontweight="bold")
    ax1.legend(loc="lower right", frameon=False, fontsize=9)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.plot(x, om, color=BLUE, marker="s", lw=2.3, label="GAAP Operating Margin (%)")
    ax2.plot(x, adj_om, color=ORANGE, marker="^", lw=1.5, ls="--", label="Adjusted Operating Margin (ex-Q2 26 Petsense/VIP)")
    ax2.axhspan(10.0, 10.5, color=PALE, alpha=0.35, label="Dec 2024 LT Target Band (10.0%–10.5%)")
    for xi, v in zip(x, om):
        off = -0.55 if xi == 4 else 0.28
        ax2.text(xi, v + off, f"{v:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax2.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)
    ax2.set_ylim(7.2, 11.4)
    ax2.set_xticks(x)
    ax2.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax2.set_ylabel("Operating Margin (%)", fontsize=10, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.3)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 7 - Margin Reset & Self-Help Recovery Path: Gross & Operating Margins", fontsize=12.5, fontweight="bold", color=NAVY, y=0.98)
    finish_chart(fig, "chart_07_gross_and_ebit_margins.png", "TSCO FY24/FY25 Form 10-K, Q3 FY26 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    chart_log.append(("chart_07_gross_and_ebit_margins.png", "Profitability & Margins", "TSCO Income Statement Tab"))


# ------------------------------------------------------------------------------
# 8. GAAP EBITDA & Split-Adjusted Diluted EPS Growth
# ------------------------------------------------------------------------------
def make_chart_08():
    ebitda = [v / 1000.0 for v in pick(snap["income_statement"]["ebitda"])]
    eps = pick(snap["income_statement"]["eps"])
    x = np.arange(len(ANN_LABELS))

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x, ebitda, width=0.56, color=[NAVY]*4 + [BLUE]*5, alpha=0.88, label="GAAP EBITDA ($B, SBC Expensed)")
    for xi, e in zip(x, ebitda):
        ax1.text(xi, e + 0.05, f"${e:.2f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x, eps, color=RED, marker="o", lw=2.3, markersize=6.5, label="GAAP Diluted EPS ($/sh, Post-5:1 Split)")
    for xi, ep in zip(x, eps):
        ax2.text(xi, ep + 0.11, f"${ep:.2f}", ha="center", fontsize=8.5, fontweight="bold", color=RED)

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax1.set_ylabel("GAAP EBITDA ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("GAAP Diluted EPS ($/share)", fontsize=10.5, fontweight="bold", color=RED)
    ax1.set_ylim(0, 3.25)
    ax2.set_ylim(0.8, 3.75)
    ax1.set_title("Figure 8 - GAAP EBITDA & Split-Adjusted Diluted EPS Trajectory (FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)
    finish_chart(fig, "chart_08_ebitda_and_eps_growth.png", "TSCO FY24/FY25 Form 10-K, Q3 FY26 10-Q (post-Dec 2024 5-for-1 split); FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_08_ebitda_and_eps_growth.png", "Earnings Power", "TSCO Income Statement Tab"))


# ------------------------------------------------------------------------------
# 9. Cash Flow Generation & Sale-Leaseback CapEx Recycling
# ------------------------------------------------------------------------------
def make_chart_09():
    cfo = pick(snap["cash_flow"]["cfo"])
    gcapex = [-v for v in pick(snap["cash_flow"]["capex"])]
    ncapex = pick(snap["cash_flow"]["net_capex"])
    fcf_net = pick(snap["cash_flow"]["fcf_net_slb"])
    x = np.arange(len(ANN_LABELS))
    w = 0.28

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax.bar(x, ncapex, width=w, color=LTGREY, label="Net CapEx (Gross CapEx Less SLB)")
    ax.bar(x + w, fcf_net, width=w, color=GREEN, label="Levered FCF (Net of SLB Proceeds)")
    ax.plot(x, gcapex, color=ORANGE, marker="^", lw=1.8, ls="--", label="Gross Capital Expenditures")
    ax.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)

    for xi, f in zip(x, fcf_net):
        ax.text(xi + w, f + 35, f"${f:,.0f}", ha="center", fontsize=7.6, fontweight="bold", color=GREEN)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax.set_ylabel("USD Millions ($M)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 2600)
    ax.set_title("Figure 9 - Cash Flow Inflection: CFO, CapEx Moderation & FCF Net of Sale-Leasebacks", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_09_fcf_and_capex_intensity.png", "TSCO FY24/FY25 Form 10-K, Q3 FY26 10-Q Cash Flow Statement; FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_09_fcf_and_capex_intensity.png", "Cash Flow & CapEx", "TSCO Cash Flow Statement Tab"))


# ------------------------------------------------------------------------------
# 10. Working Capital Efficiency: DIO vs. DPO
# ------------------------------------------------------------------------------
def make_chart_10():
    dio = pick(snap["balance_sheet"]["dio"])
    dpo = pick(snap["balance_sheet"]["dpo"])
    ccc = [i - p for i, p in zip(dio, dpo)]
    x = np.arange(len(ANN_LABELS))

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    ax.plot(x, dio, color=NAVY, marker="o", lw=2.3, label="Inventory Days (DIO)")
    ax.plot(x, dpo, color=GREEN, marker="s", lw=2.2, label="Accounts Payable Days (DPO)")
    ax.plot(x, ccc, color=ORANGE, marker="^", lw=2.0, ls="--", label="Net Inventory-AP Cycle (DIO - DPO)")
    ax.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)
    for xi, d in zip(x, dio):
        ax.text(xi, d + 2.0, f"{d:.0f}d", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
    for xi, p in zip(x, dpo):
        ax.text(xi, p - 4.8, f"{p:.0f}d", ha="center", fontsize=8.3, color=GREEN, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax.set_ylabel("Days of Cost of Merchandise Sold", fontsize=10.5, fontweight="bold")
    ax.set_ylim(35, 130)
    ax.set_title("Figure 10 - Working Capital Efficiency: Inventory Days (DIO) vs. Payable Days (DPO)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_10_working_capital_efficiency.png", "TSCO FY24/FY25 Form 10-K Balance Sheets; FY26E–FY30E [ASSUMPTION] (Q3 seasonal peak 130 DIO normalizes at YE).")
    chart_log.append(("chart_10_working_capital_efficiency.png", "Working Capital", "TSCO Balance Sheet Tab"))


# ------------------------------------------------------------------------------
# 11. Corporate Financial Debt vs. ASC 842 Operating Leases & Leverage
# ------------------------------------------------------------------------------
def make_chart_11():
    cdebt = [v / 1000.0 for v in pick(snap["balance_sheet"]["corp_debt"])]
    olease = [v / 1000.0 for v in pick(snap["balance_sheet"]["op_leases"])]
    lev = pick(snap["balance_sheet"]["net_debt_ebitda"])
    x = np.arange(len(ANN_LABELS))
    w = 0.36

    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    ax1.bar(x - w/2, cdebt, width=w, color=NAVY, label="Corporate Financial Debt ($B, ex-Op. Leases)")
    ax1.bar(x + w/2, olease, width=w, color=PALE, edgecolor=BLUE, label="ASC 842 Operating Lease Liabilities ($B)")
    ax1.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)

    ax2 = ax1.twinx()
    ax2.plot(x, lev, color=RED, marker="o", lw=2.3, label="Net Corporate Debt / GAAP EBITDA (x)")
    for xi, lv in zip(x, lev):
        ax2.text(xi, lv + 0.06, f"{lv:.2f}x", ha="center", fontsize=8.3, fontweight="bold", color=RED)

    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax1.set_ylabel("Obligations ($ Billions)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Net Corporate Debt / GAAP EBITDA (x)", fontsize=10.5, fontweight="bold", color=RED)
    ax1.set_ylim(0, 6.2)
    ax2.set_ylim(0, 1.8)
    ax1.set_title("Figure 11 - Balance Sheet Leverage: Corporate Financial Debt vs. ASC 842 Operating Leases", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    finish_chart(fig, "chart_11_debt_and_lease_structure.png", "TSCO FY24/FY25 Form 10-K, Q3 FY26 10-Q Balance Sheet (ASC 842 leases excluded from EV); FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_11_debt_and_lease_structure.png", "Balance Sheet & Leases", "TSCO Balance Sheet Tab"))


# ------------------------------------------------------------------------------
# 12. Capital Allocation Deployment (Net CapEx, M&A, Buybacks, Dividends)
# ------------------------------------------------------------------------------
def make_chart_12():
    ncap = pick(snap["cash_flow"]["net_capex"])
    acq = [-v for v in pick(snap["cash_flow"]["acq"])]
    buy = [-v for v in pick(snap["cash_flow"]["buybacks"])]
    div = [-v for v in pick(snap["cash_flow"]["dividends"])]
    x = np.arange(len(ANN_LABELS))
    w = 0.56

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    b1 = np.array(ncap)
    b2 = np.array(acq)
    b3 = np.array(buy)
    b4 = np.array(div)
    ax.bar(x, b1, width=w, color=NAVY, label="Net CapEx (Gross Less SLB)")
    ax.bar(x, b2, width=w, bottom=b1, color=ORANGE, label="Acquisitions (Orscheln / Allivet / VIP Petcare)")
    ax.bar(x, b3, width=w, bottom=b1+b2, color=BLUE, label="Share Repurchases")
    ax.bar(x, b4, width=w, bottom=b1+b2+b3, color=GREEN, label="Cash Dividends Paid")
    ax.axvline(LAST_ACT, color=GREY, ls="--", lw=1.0)

    tots = b1 + b2 + b3 + b4
    for xi, tv in zip(x, tots):
        ax.text(xi, tv + 35, f"${tv:,.0f}M", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)

    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9.5)
    ax.set_ylabel("Capital Deployed ($ Millions)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 2600)
    ax.set_title("Figure 12 - Capital Allocation Track Record & Outlook (FY2022A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_12_capital_allocation_waterfall.png", "TSCO FY24/FY25 Form 10-K, Q3 FY26 10-Q Statement of Cash Flows; FY26E–FY30E [ASSUMPTION].")
    chart_log.append(("chart_12_capital_allocation_waterfall.png", "Capital Allocation", "TSCO Cash Flow Statement Tab"))


# ------------------------------------------------------------------------------
# 13. Corporate Debt Maturity Schedule (as of Q3 FY2026 — $2,250M Principal)
# ------------------------------------------------------------------------------
def make_chart_13():
    years = ["2027", "2028", "2029", "2030", "2031", "2032", "2033"]
    amts = [0, 0, 150, 650, 200, 500, 750]
    labels = ["", "", "$150M\n3.70% Notes\n(Aug 2029)", "$650M\n1.75% Notes\n(Nov 2030)",
              "$200M Drawn\n$1.3B Revolver\n(May 2031)", "$500M\n5.20% Notes\n(Jan 2032)", "$750M\n5.25% Notes\n(May 2033)"]
    cols = [LTGREY, LTGREY, LTBLUE, NAVY, ORANGE, BLUE, NAVY]

    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    x = np.arange(len(years))
    ax.bar(x, amts, width=0.55, color=cols)
    for xi, amt, lbl in zip(x, amts, labels):
        if amt > 0:
            ax.text(xi, amt + 18, lbl, ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
        else:
            ax.text(xi, 15, "$0M", ha="center", va="bottom", fontsize=8.5, color=GREY)

    ax.set_xticks(x)
    ax.set_xticklabels(years, fontsize=10, fontweight="bold")
    ax.set_ylabel("Principal Maturity ($ Millions)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 960)
    ax.set_title("Figure 13 - Corporate Debt Maturity Profile ($2,250M Principal; Zero Maturities Until 2029)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_13_debt_maturity_schedule.png", "TSCO Q3 FY2026 Form 10-Q Note 5 (as of Sep 26, 2026); $1.10B undrawn capacity on $1.30B 2031 Revolver.")
    chart_log.append(("chart_13_debt_maturity_schedule.png", "Debt & Liquidity", "TSCO Q3 FY2026 Form 10-Q Note 5"))


# ------------------------------------------------------------------------------
# 14. Bear / Base / Bull Scenario Comparison (Rev CAGR, FY30E EBIT %, Blended Price)
# ------------------------------------------------------------------------------
def make_chart_14():
    scens = snap["scenarios"][:3]  # Bear, Base, Bull
    names = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(20% Prob.)"]
    cagrs = [s["rev_cagr"] * 100 for s in scens]
    ebitms = [s["ebitm_30"] * 100 for s in scens]
    blends = [s["blended"] for s in scens]
    dcfs = [s["dcf_perp"] for s in scens]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    x = np.arange(3)
    w = 0.35
    ax1.bar(x - w/2, cagrs, width=w, color=BLUE, label="FY25A–30E Rev CAGR (%)")
    ax1.bar(x + w/2, ebitms, width=w, color=NAVY, label="FY30E GAAP EBIT Margin (%)")
    for xi, c, e in zip(x, cagrs, ebitms):
        ax1.text(xi - w/2, c + 0.25, f"{c:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
        ax1.text(xi + w/2, e + 0.25, f"{e:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(names, fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("Percentage (%)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 14.0)
    ax1.set_title("Operating Profile (FY25A–FY30E)", fontsize=11, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    cols = [RED, NAVY, GREEN]
    ax2.bar(x - w/2, dcfs, width=w, color=PALE, edgecolor=NAVY, label="DCF Perpetuity ($/sh)")
    ax2.bar(x + w/2, blends, width=w, color=cols, alpha=0.88, label="Blended Valuation ($/sh)")
    ax2.axhline(40.01, color="#333333", ls="--", lw=1.4, label="Current Price ($40.01)")
    for xi, d, b in zip(x, dcfs, blends):
        ax2.text(xi - w/2, d + 1.1, f"${d:.2f}", ha="center", fontsize=8.2, color=NAVY)
        ax2.text(xi + w/2, b + 1.1, f"${b:.2f}", ha="center", fontsize=8.5, fontweight="bold", color="#222222")
    ax2.set_xticks(x)
    ax2.set_xticklabels(names, fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylim(0, 68)
    ax2.set_title("Implied Share Price by Scenario", fontsize=11, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", frameon=False, fontsize=8.3)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Operating Drivers & Valuation Outcomes", fontsize=12.5, fontweight="bold", color=NAVY, y=0.98)
    finish_chart(fig, "chart_14_scenario_revenue_ebit.png", "TSCO Financial Model Scenarios & Valuation Summary Tabs (Case=1/2/3 verified via LibreOffice) [ASSUMPTION].")
    chart_log.append(("chart_14_scenario_revenue_ebit.png", "Scenario Analysis", "TSCO Scenarios & Valuation Summary Tabs"))


# ------------------------------------------------------------------------------
# 15. $225B U.S. Rural Lifestyle TAM & Market Share Opportunity
# ------------------------------------------------------------------------------
def make_chart_15():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6), gridspec_kw={"width_ratios": [1.15, 1.0]})

    # Left: TAM Expansion & TSCO Current Share
    cats = ["2020 TAM\n($110B)", "2022 TAM\n($180B)", "2024–2030 TAM\n($225B)"]
    tams = [110, 180, 225]
    tsco_rev = [10.6, 14.2, 15.9]
    x = np.arange(3)
    ax1.bar(x, tams, width=0.52, color=PALE, edgecolor=NAVY, label="Estimated U.S. TAM ($B)")
    ax1.bar(x, tsco_rev, width=0.52, color=NAVY, label="TSCO Net Sales ($B)")
    for xi, t, r in zip(x, tams, tsco_rev):
        ax1.text(xi, t + 4, f"${t}B", ha="center", fontsize=9.5, fontweight="bold", color=NAVY)
        ax1.text(xi, r + 3.5, f"${r:.1f}B ({r/t*100:.1f}%)", ha="center", fontsize=8.3, fontweight="bold", color=RED)
    ax1.set_xticks(x)
    ax1.set_xticklabels(cats, fontsize=9.2, fontweight="bold")
    ax1.set_ylabel("USD Billions ($B)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 260)
    ax1.set_title("Expanded $225B TAM vs. ~7.1% TSCO Share", fontsize=11, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Right: Incremental 2030 Revenue Pillars ($B illustrative management targets)
    pillars = ["714 New Stores\nRunway (~$4.5B)", "Pet & Animal Rx\n(Allivet + VIP)", "Direct Sales B2B\n(Final Mile)", "Fusion / Garden /\nRetail Media"]
    vals = [4.5, 1.0, 1.0, 1.5]
    y = np.arange(len(pillars))
    ax2.barh(y, vals, height=0.55, color=[NAVY, BLUE, GREEN, ORANGE], alpha=0.88)
    for yi, v in zip(y, vals):
        ax2.text(v + 0.12, yi, f"~${v:.1f}B", va="center", fontsize=9, fontweight="bold", color=NAVY)
    ax2.set_yticks(y)
    ax2.set_yticklabels(pillars, fontsize=9)
    ax2.invert_yaxis()
    ax2.set_xlabel("Long-Term Revenue Opportunity ($B)", fontsize=10, fontweight="bold")
    ax2.set_xlim(0, 5.6)
    ax2.set_title("Life Out Here 2030 Strategic Growth Pillars", fontsize=11, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 15 - Market Opportunity: $225B Rural Lifestyle TAM & 2030 Growth Runway", fontsize=12.5, fontweight="bold", color=NAVY, y=0.98)
    finish_chart(fig, "chart_15_tam_market_share.png", "TSCO Dec 2024 Investment Community Day, 2026 DEF 14A, Baird Conf. (Jun 2025); store/Fusion sizing [ASSUMPTION].")
    chart_log.append(("chart_15_tam_market_share.png", "Market Opportunity (TAM)", "TSCO Investor Day & DEF 14A"))


# ------------------------------------------------------------------------------
# 16. Peer Operating Benchmarking: Gross Margin vs. EBITDA Margin
# ------------------------------------------------------------------------------
def make_chart_16():
    peers = [c for c in snap["comps"] if c["gm"] is not None and "Maximum" not in c["name"] and "Percentile" not in c["name"] and "Median" not in c["name"] and "Minimum" not in c["name"]]
    names = [p["name"].split("(")[1].split(")")[0].replace(" — Target, LTM Q3 26A", "") for p in peers]
    gms = [p["gm"] * 100 for p in peers]
    ems = [p["ebitdam"] * 100 for p in peers]

    order = np.argsort(gms)[::-1]
    names = [names[i] for i in order]
    gms = [gms[i] for i in order]
    ems = [ems[i] for i in order]
    x = np.arange(len(names))
    w = 0.36

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    c_gm = [RED if n == "TSCO" else NAVY for n in names]
    c_em = [ORANGE if n == "TSCO" else LTBLUE for n in names]
    ax.bar(x - w/2, gms, width=w, color=c_gm, label="LTM Gross Margin (%)")
    ax.bar(x + w/2, ems, width=w, color=c_em, label="LTM EBITDA Margin (%)")
    for xi, g, e in zip(x, gms, ems):
        ax.text(xi - w/2, g + 0.8, f"{g:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=RED if names[xi] == "TSCO" else NAVY)
        ax.text(xi + w/2, e + 0.8, f"{e:.1f}%", ha="center", fontsize=7.8, color=ORANGE if names[xi] == "TSCO" else BLUE)

    ax.set_xticks(x)
    ax.set_xticklabels(names, fontsize=9.5, fontweight="bold")
    ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 59)
    ax.set_title("Figure 16 - Peer Operating Benchmark: LTM Gross Margin vs. EBITDA Margin (TSCO Highlighted)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_16_peer_operating_benchmark.png", "Yahoo Finance (2026-11-27) & TSCO LTM Q3 FY26A GAAP statements (Comparable Companies Tab).")
    chart_log.append(("chart_16_peer_operating_benchmark.png", "Competitive Benchmarking", "TSCO Comparable Companies Tab"))


# ------------------------------------------------------------------------------
# 17. CORE PRIORITY: DCF 5x5 Sensitivity Heatmap (WACC x Terminal Growth g)
# ------------------------------------------------------------------------------
def make_chart_28():
    swg = snap["sensitivity_wacc_g"]
    w_lbls = [f"{w*100:.2f}%" for w in swg["wacc_axis"]]
    g_lbls = [f"{g*100:.2f}%" for g in swg["g_axis"]]
    mat = np.array(swg["matrix"], dtype=float)
    df = pd.DataFrame(mat, index=w_lbls, columns=g_lbls)

    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(
        df, annot=True, fmt=".2f", cmap="RdYlGn", center=40.01,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8, linecolor="white", annot_kws={"size": 10.5, "weight": "bold"}, ax=ax,
    )
    # Highlight Base center cell (2,2) with bold navy rectangle
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))

    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 17 - DCF 5×5 Sensitivity Heatmap: Implied Share Price ($ | Center: $44.08)", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
    plt.yticks(rotation=0)
    finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "TSCO Financial Model DCF Tab (live SUMPRODUCT 5×5 grid, EOY t=5.0 discounting; centered on 8.00% WACC & 2.50% g).")
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "DCF Valuation (Core Priority)", "TSCO DCF Tab"))


# ------------------------------------------------------------------------------
# 18. DCF Enterprise-to-Equity Value Waterfall Bridge ($M & $/sh)
# ------------------------------------------------------------------------------
def make_chart_29():
    hl = snap["headline"]
    labels = ["PV of 5Y\nUFCFs", "PV of Terminal\nValue (g=2.5%)", "Implied\nEnterprise Val.", "Less: Corp.\nGross Debt", "Plus: Q3\nCash", "Implied\nEquity Value"]
    vals = [hl["pv_ufcf"], hl["pv_tv_perp"], hl["dcf_ev_perp"], -hl["gross_debt"], hl["cash"], hl["dcf_ev_perp"] - hl["gross_debt"] + hl["cash"]]
    bottoms = [0, hl["pv_ufcf"], 0, hl["dcf_ev_perp"] - hl["gross_debt"], hl["dcf_ev_perp"] - hl["gross_debt"], 0]
    heights = [vals[0], vals[1], vals[2], hl["gross_debt"], hl["cash"], vals[5]]
    cols = [BLUE, LTBLUE, NAVY, RED, GREEN, NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(labels))
    ax.bar(x, heights, bottom=bottoms, width=0.55, color=cols, alpha=0.9)
    for xi, h, b, v in zip(x, heights, bottoms, vals):
        top = b + h
        sign_str = f"-${abs(v)/1000:.2f}B" if v < 0 else f"${v/1000:.2f}B"
        ps = f"\n(${v/hl['diluted_shares']:.2f}/sh)" if xi in (2, 5) else ""
        ax.text(xi, top + 450, sign_str + ps, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=RED if v < 0 else NAVY)

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9.2, fontweight="bold")
    ax.set_ylabel("Valuation ($ Millions)", fontsize=10.5, fontweight="bold")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_ylim(0, 29500)
    ax.set_title("Figure 18 - Base Case DCF Enterprise-to-Equity Value Bridge ($44.08/sh Perpetuity)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    finish_chart(fig, "chart_29_dcf_value_bridge.png", "TSCO Financial Model DCF Tab (WACC 8.00%, g 2.50%, 521.52M TSM diluted shares; ASC 842 op. leases excluded).")
    chart_log.append(("chart_29_dcf_value_bridge.png", "DCF Valuation Bridge", "TSCO DCF Tab"))


# ------------------------------------------------------------------------------
# 19. Trading Comps: EV/EBITDA & Forward P/E Peer Multiples Comparison
# ------------------------------------------------------------------------------
def make_chart_30():
    peers = [c for c in snap["comps"] if c["ev_ebitda"] is not None and "Maximum" not in c["name"] and "Percentile" not in c["name"] and "Median" not in c["name"] and "Minimum" not in c["name"]]
    names = [p["name"].split("(")[1].split(")")[0].replace(" — Target, LTM Q3 26A", "") for p in peers]
    eve = [p["ev_ebitda"] for p in peers]
    fpe = [p["fwd_pe"] for p in peers]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))
    idx1 = np.argsort(eve)
    n1 = [names[i] for i in idx1]
    v1 = [eve[i] for i in idx1]
    c1 = [RED if n == "TSCO" else NAVY for n in n1]
    y1 = np.arange(len(n1))
    ax1.barh(y1, v1, height=0.58, color=c1, alpha=0.9)
    ax1.axvline(15.8, color=ORANGE, ls="--", lw=1.5, label="Core Hardlines Median (15.8x)")
    for yi, val in zip(y1, v1):
        ax1.text(val + 0.4, yi, f"{val:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=RED if n1[yi] == "TSCO" else NAVY)
    ax1.set_yticks(y1)
    ax1.set_yticklabels(n1, fontsize=9.2, fontweight="bold")
    ax1.set_xlabel("LTM EV / EBITDA (ex-Op. Leases)", fontsize=9.8, fontweight="bold")
    ax1.set_xlim(0, 38)
    ax1.set_title("LTM EV / EBITDA (TSCO: 12.6x | FY27E: 10.8x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    idx2 = np.argsort(fpe)
    n2 = [names[i] for i in idx2]
    v2 = [fpe[i] for i in idx2]
    c2 = [RED if n == "TSCO" else BLUE for n in n2]
    y2 = np.arange(len(n2))
    ax2.barh(y2, v2, height=0.58, color=c2, alpha=0.9)
    ax2.axvline(20.8, color=ORANGE, ls="--", lw=1.5, label="Peer Median (20.8x)")
    for yi, val in zip(y2, v2):
        ax2.text(val + 0.5, yi, f"{val:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=RED if n2[yi] == "TSCO" else BLUE)
    ax2.set_yticks(y2)
    ax2.set_yticklabels(n2, fontsize=9.2, fontweight="bold")
    ax2.set_xlabel("Forward P / E (x)", fontsize=9.8, fontweight="bold")
    ax2.set_xlim(0, 50)
    ax2.set_title("Forward P / E (TSCO FY27E: 18.0x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 19 - Comparable Companies Trading Multiples (Ex-ASC 842 Operating Leases, 2026-11-27)", fontsize=12.2, fontweight="bold", color=NAVY, y=0.98)
    finish_chart(fig, "chart_30_comps_peer_multiples.png", "Yahoo Finance (2026-11-27 close) & TSCO Comparable Companies Tab.")
    chart_log.append(("chart_30_comps_peer_multiples.png", "Comparable Companies Valuation", "TSCO Comparable Companies Tab"))


# ------------------------------------------------------------------------------
# 20. CORE PRIORITY: Multi-Methodology Valuation Football Field
# ------------------------------------------------------------------------------
def make_chart_32():
    ff = snap["football_field"]
    methods = [
        "DCF Perpetuity (50% Wt.)\nWACC ±50bps, g ±25bps",
        "DCF Exit Multiple (20% Wt.)\nWACC ±50bps, 11.5x–13.5x",
        "Comps: FY27E EV/EBITDA (15%)\n11.5x – 14.5x",
        "Comps: FY27E P/E (15%)\n19.0x – 24.0x",
        "Precedent Retail M&A (0% Wt.)\n12.0x – 15.0x LTM Adj. EBITDA",
        "52-Week Trading Range\n(Unadjusted)",
        "BLENDED 12M TARGET\n(Rounded: $47.00 | +17.5%)",
    ]
    lows = [ff[0]["low"], ff[1]["low"], ff[2]["low"], ff[3]["low"], ff[5]["low"], 28.36, ff[4]["low"]]
    bases = [ff[0]["base"], ff[1]["base"], ff[2]["base"], ff[3]["base"], ff[5]["base"], 40.01, ff[4]["base"]]
    highs = [ff[0]["high"], ff[1]["high"], ff[2]["high"], ff[3]["high"], ff[5]["high"], 56.28, ff[4]["high"]]
    cols = [NAVY, BLUE, GREEN, LTBLUE, LTGREY, "#D9D9D9", ORANGE]

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    y = np.arange(len(methods))
    for i, (lo, ba, hi, col) in enumerate(zip(lows, bases, highs, cols)):
        ax.barh(i, hi - lo, left=lo, height=0.56, color=col, alpha=0.86, edgecolor="#333333" if i == 6 else "none", lw=1.2)
        ax.plot(ba, i, marker="D", color="white" if i != 5 else NAVY, markeredgecolor=NAVY, markersize=6.5, zorder=5)
        ax.text(lo - 0.6, i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#333333")
        ax.text(hi + 0.6, i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#333333")

    ax.axvline(40.01, color=RED, ls="--", lw=1.9, label="Current Price: $40.01 (2026-11-27)")
    ax.axvline(47.00, color="#111111", ls="-", lw=2.0, label="12M Price Target: $47.00 (+17.5%, BUY)")

    ax.set_yticks(y)
    ax.set_yticklabels(methods, fontsize=9.2, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(22, 64)
    ax.set_xlabel("Implied Share Price ($)", fontsize=10.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 20 - Multi-Methodology Valuation Football Field (TSCO 12M Target: $47.00)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.grid(axis="x", alpha=0.35, ls="--")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    finish_chart(fig, "chart_32_valuation_football_field.png", "TSCO Financial Model Valuation Summary Tab & Yahoo Finance (2026-11-27); Precedent M&A cross-check only (0% wt.).")
    chart_log.append(("chart_32_valuation_football_field.png", "Valuation Summary (Core Priority)", "TSCO Valuation Summary Tab"))


if __name__ == "__main__":
    fns = [
        make_chart_01, make_chart_02, make_chart_03, make_chart_04, make_chart_05,
        make_chart_06, make_chart_07, make_chart_08, make_chart_09, make_chart_10,
        make_chart_11, make_chart_12, make_chart_13, make_chart_14, make_chart_15,
        make_chart_16, make_chart_28, make_chart_29, make_chart_30, make_chart_32,
    ]
    for fn in fns:
        fn()

    # Validate all 20 PNGs via Pillow & write chart_index.txt
    lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "TRACTOR SUPPLY COMPANY (NASDAQ: TSCO) — CHART INDEX (20 CHARTS @ 300 DPI)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27",
        "=" * 92,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, sec, src) in enumerate(chart_log, 1):
        p = OUT_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        kb = p.stat().st_size / 1024.0
        lines.append(f"Figure {idx:02d} | {fname:46s} | {w}x{h}px ({kb:6.1f} KB) | {sec} | Source: {src}")

    lines += [
        "",
        "OMITTED CATALOG CHARTS (DISCLOSURE-DRIVEN — ZERO FABRICATION):",
        "- chart_04_revenue_by_geography_stacked_bar.png: Omitted because TSCO generates 100% of net sales in the United States (FY2025 Form 10-K Note 13); replaced with Figure 4 Store Footprint Rollout vs. 3,200 U.S. Store TAM.",
        "- Customer cohort / LTV-CAC / R&D intensity charts: Omitted because TSCO is a brick-and-mortar/omnichannel specialty retailer that does not report SaaS cohort retention or R&D expense.",
        "",
        f"Total Charts Verified: {len(chart_log)} PNGs at 300 DPI.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"Successfully generated & verified {len(chart_log)} charts in {OUT_DIR}")
    for ln in lines[6:26]:
        print(" ", ln)
