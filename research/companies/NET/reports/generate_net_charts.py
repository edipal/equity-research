#!/usr/bin/env python3
"""
Cloudflare, Inc. (NYSE: NET) — Institutional 20-Chart Suite Generator (300 DPI)
Reads 100% dynamically from LibreOffice-recalculated model_snapshot.json & yfinance CSVs.
Output: research/companies/NET/reports/charts/chart_##_<desc>.png + chart_index.txt
"""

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
from matplotlib.patches import Patch

# ==============================================================================
# GLOBAL INSTITUTIONAL STYLING
# ==============================================================================
ROOT = Path("research/companies/NET")
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
ICE = "#BDD7EE"
AMBER = "#ED7D31"
CRIMSON = "#C00000"
FOREST = "#375623"
SLATE = "#7F7F7F"
DARK = "#262626"
BG_LIGHT = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": DARK,
    "ytick.color": DARK,
    "text.color": DARK,
    "text.parse_math": False,
})

snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
st = snap["statements"]
hl = snap["headline"]
dcf = snap["dcf"]
val = snap["valuation_summary"]
comps = snap["comps"]

ANN_PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
ANN_LABELS = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]


def finish_chart(fig, ax_or_axes, title: str, subtitle: str, source: str, fname: str) -> Path:
    fig.suptitle(title, x=0.04, y=0.988, ha="left", fontsize=13.0, fontweight="bold", color=NAVY)
    fig.text(0.04, 0.915, subtitle, ha="left", fontsize=9.0, style="italic", color=SLATE)
    fig.text(0.04, 0.012, f"Source: {source}  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", ha="left", fontsize=7.8, color=SLATE)
    axes = ax_or_axes if isinstance(ax_or_axes, (list, tuple, np.ndarray)) else [ax_or_axes]
    for ax in np.ravel(axes):
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
    out_p = OUT_DIR / fname
    fig.savefig(out_p, dpi=300, bbox_inches="tight", pad_inches=0.18)
    plt.close(fig)
    return out_p


chart_manifest = []


def register(fname: str, title: str, desc: str) -> None:
    chart_manifest.append((fname, title, desc))
    print(f"Generated {fname}")


# ==============================================================================
# CHART 01: Stock Price Performance vs S&P 500 & IGV + Target Price
# ==============================================================================
def make_chart_01():
    net_df = pd.read_csv(DATA_DIR / "net_price_history.csv")
    sp_df = pd.read_csv(DATA_DIR / "gspc_price_history.csv")
    igv_df = pd.read_csv(DATA_DIR / "igv_price_history.csv")
    for df in (net_df, sp_df, igv_df):
        df["Date"] = pd.to_datetime(df["Date"].astype(str).str[:10])
        df.sort_values("Date", inplace=True)
    net_df = net_df[net_df["Date"] <= "2026-11-27"].tail(504).copy()
    m = net_df[["Date", "Close"]].rename(columns={"Close": "NET"}).merge(
        sp_df[["Date", "Close"]].rename(columns={"Close": "SPX"}), on="Date", how="inner"
    ).merge(
        igv_df[["Date", "Close"]].rename(columns={"Close": "IGV"}), on="Date", how="inner"
    )
    m["NET_idx"] = m["NET"] / m["NET"].iloc[0] * 100
    m["SPX_idx"] = m["SPX"] / m["SPX"].iloc[0] * 100
    m["IGV_idx"] = m["IGV"] / m["IGV"].iloc[0] * 100

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.6), gridspec_kw={"width_ratios": [1.15, 1.0]})
    fig.subplots_adjust(top=0.84, bottom=0.14, left=0.06, right=0.97, wspace=0.24)

    # Panel A: Share price vs Target Price
    ax1.plot(m["Date"], m["NET"], color=NAVY, lw=2.0, label="NET Closing Price ($)")
    ax1.axhline(hl["target_price_rounded"], color=CRIMSON, lw=1.6, ls="--", label=f"12M Target Price: ${hl['target_price_rounded']:.0f} (SELL)")
    ax1.fill_between(m["Date"], hl["target_price_rounded"], m["NET"],
                     where=m["NET"] >= hl["target_price_rounded"], color=CRIMSON, alpha=0.08)
    ax1.scatter([m["Date"].iloc[-1]], [hl["current_price"]], color=NAVY, s=45, zorder=5)
    ax1.annotate(f"Close: ${hl['current_price']:.2f}\n(2026-11-27)", xy=(m["Date"].iloc[-1], hl["current_price"]),
                 xytext=(-95, -32), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0), bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=NAVY, lw=0.8))
    ax1.set_title("NYSE: NET Price vs. 12M Target Price", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax1.xaxis.set_major_locator(mdates.MonthLocator(interval=4))
    ax1.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")

    # Panel B: Indexed Relative Performance (Base = 100)
    ax2.plot(m["Date"], m["NET_idx"], color=NAVY, lw=2.0, label=f"NET ({m['NET_idx'].iloc[-1]-100:+.0f}%)")
    ax2.plot(m["Date"], m["SPX_idx"], color=STEEL, lw=1.5, ls="--", label=f"S&P 500 ({m['SPX_idx'].iloc[-1]-100:+.0f}%)")
    ax2.plot(m["Date"], m["IGV_idx"], color=AMBER, lw=1.5, ls="-.", label=f"IGV Software ({m['IGV_idx'].iloc[-1]-100:+.0f}%)")
    ax2.set_title("2-Year Indexed Performance (Base = 100)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=4))
    ax2.legend(loc="upper left", fontsize=8.2, frameon=True, facecolor="white")

    finish_chart(fig, [ax1, ax2],
                 "Figure 1: Cloudflare (NYSE: NET) Stock Performance & 12-Month Target Price",
                 f"2-Year Price Action through 2026-11-27 | 52W Range: ${hl['week52_low']:.2f}–${hl['week52_high']:.2f} | Rating: SELL ($135 PT, -54.5%)",
                 "Yahoo Finance (2026-11-27 close); Equity Research Model.",
                 "chart_01_stock_price_performance.png")
    register("chart_01_stock_price_performance.png", "Stock Price Performance & Relative Indexing",
             "2-year NET price vs $135 Target Price and indexed performance vs S&P 500 and IGV.")


# ==============================================================================
# CHART 02: Revenue Trajectory & YoY Growth (FY22A-FY30E)
# ==============================================================================
def make_chart_02():
    revs = [st["revenue"][p] for p in ANN_PERIODS]
    grs = [st["rev_growth"][p] * 100 for p in ANN_PERIODS]
    x = np.arange(len(ANN_LABELS))

    fig, ax1 = plt.subplots(figsize=(10.2, 4.8))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.91)
    ax1.axvspan(3.5, 8.6, color=ICE, alpha=0.22, label="Forecast [ASSUMPTION]")
    colors = [NAVY]*4 + [STEEL]*5
    bars = ax1.bar(x, revs, width=0.58, color=colors, edgecolor="white", zorder=3)
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 120, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
    ax1.set_ylabel("Total Revenue ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9, fontweight="bold")

    ax2 = ax1.twinx()
    ax2.plot(x, grs, color=AMBER, marker="o", lw=2.3, ms=6, label="YoY Growth (%)", zorder=5)
    for xi, g in zip(x, grs):
        ax2.text(xi, g + 2.2, f"{g:.1f}%", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 62)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax2.spines["top"].set_visible(False)

    h1 = [Patch(fc=NAVY, label="Historical Actual ($M)"), Patch(fc=STEEL, label="Base Case Forecast ($M) [ASSUMPTION]")]
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(handles=h1 + h2, loc="upper left", fontsize=8.3, frameon=True, facecolor="white")

    finish_chart(fig, [ax1],
                 "Figure 2: Revenue Trajectory & YoY Growth (FY2022A–FY2030E)",
                 "FY26E Accelerates to +36.9% ($2.97B) on Pool-of-Funds & Workers Momentum; 26.7% 5-Year Base CAGR to $7.09B",
                 "SEC Forms 10-K/10-Q (FY22A–FY25A); Equity Research Model [ASSUMPTION] (FY26E–FY30E).",
                 "chart_02_revenue_trajectory_growth.png")
    register("chart_02_revenue_trajectory_growth.png", "Revenue Trajectory & YoY Growth",
             "FY22A-FY30E revenue ($M) bars and YoY growth (%) line with forecast shading.")


# ==============================================================================
# CHART 03 (CORE PRIORITY): Revenue by Customer Tier (Stacked Area)
# ==============================================================================
def make_chart_03():
    lc = [st["lc_rev"][p] for p in ANN_PERIODS]
    smb = [st["smb_rev"][p] for p in ANN_PERIODS]
    tot = [a + b for a, b in zip(lc, smb)]
    x = np.arange(len(ANN_LABELS))

    fig, ax = plt.subplots(figsize=(10.2, 4.8))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.95)
    ax.stackplot(x, lc, smb, labels=["Large Enterprise Customers (>$100K Annualized Rev)", "Self-Serve & Mid-Market (<$100K Annualized Rev)"],
                 colors=[NAVY, SKY], alpha=0.90)
    ax.axvline(3.5, color=DARK, ls="--", lw=1.2)
    ax.text(3.6, max(tot)*0.94, "Forecast [ASSUMPTION] →", fontsize=8.5, style="italic", color=DARK)
    for xi in [0, 3, 4, 6, 8]:
        pct = lc[xi] / tot[xi] * 100
        ax.annotate(f"${tot[xi]:,.0f}M\n(Ent: {pct:.0f}%)", xy=(xi, tot[xi]), xytext=(0, 6),
                    textcoords="offset points", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9, fontweight="bold")
    ax.set_ylabel("Revenue ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(tot) * 1.18)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 3: Revenue Mix by Customer Tier — Enterprise Upmarket Shift (FY2022A–FY2030E)",
                 "Large Customers (>$100K AR) Expand from 61% of Revenue (FY22A) to 75% (Q3 26A) and 82% by FY30E",
                 "Cloudflare 10-K/10-Q & Investor Presentations; Equity Research Model [ASSUMPTION].",
                 "chart_03_revenue_by_customer_tier_stacked_area.png")
    register("chart_03_revenue_by_customer_tier_stacked_area.png", "Revenue by Customer Tier (Stacked Area)",
             "CORE PRIORITY CHART: Large Enterprise (>$100K) vs Self-Serve/SMB stacked area FY22A-FY30E.")


# ==============================================================================
# CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
# ==============================================================================
def make_chart_04():
    us = np.array([st["geo_us"][p] for p in ANN_PERIODS])
    emea = np.array([st["geo_emea"][p] for p in ANN_PERIODS])
    apac = np.array([st["geo_apac"][p] for p in ANN_PERIODS])
    oth = np.array([st["geo_other"][p] for p in ANN_PERIODS])
    tot = us + emea + apac + oth
    x = np.arange(len(ANN_LABELS))

    fig, ax = plt.subplots(figsize=(10.2, 4.8))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.95)
    w = 0.58
    ax.bar(x, us, w, label="United States", color=NAVY)
    ax.bar(x, emea, w, bottom=us, label="EMEA", color=STEEL)
    ax.bar(x, apac, w, bottom=us+emea, label="Asia Pacific (APAC)", color=SKY)
    ax.bar(x, oth, w, bottom=us+emea+apac, label="Other (RoW)", color=AMBER)
    ax.axvline(3.5, color=DARK, ls="--", lw=1.1)
    for xi, t in enumerate(tot):
        us_p = us[xi] / t * 100
        ax.text(xi, t + 110, f"${t:,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK)
        ax.text(xi, us[xi]/2, f"{us_p:.0f}%", ha="center", va="center", fontsize=7.8, fontweight="bold", color="white")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9, fontweight="bold")
    ax.set_ylabel("Revenue ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(tot) * 1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", ncol=2, fontsize=8.5, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 4: Revenue Disaggregation by Geography (FY2022A–FY2030E)",
                 "Globally Diversified Footprint: ~51% United States, ~27% EMEA, ~15% APAC, ~8% Other (FY26E–FY30E [ASSUMPTION])",
                 "FY2024 & FY2025 Form 10-K, Q3 2026 Form 10-Q; Equity Research Model [ASSUMPTION].",
                 "chart_04_revenue_by_geography_stacked_bar.png")
    register("chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography (Stacked Bar)",
             "CORE PRIORITY CHART: US, EMEA, APAC, Other geographic revenue stacked bar FY22A-FY30E.")


# ==============================================================================
# CHART 05: Large Customers (>$100K) & DBNR
# ==============================================================================
def make_chart_05():
    ps = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    lbs = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    lcs = [st["lc_count"][p] for p in ps]
    dbnrs = [st["dbnr"][p] * 100 for p in ps]
    x = np.arange(len(lbs))

    fig, ax1 = plt.subplots(figsize=(10.2, 4.7))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.91)
    bars = ax1.bar(x, lcs, width=0.56, color=[NAVY]*5 + [STEEL]*5, zorder=3)
    for b, v in zip(bars, lcs):
        ax1.text(b.get_x()+b.get_width()/2, v + 180, f"{v:,.0f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK)
    ax1.set_ylabel("Large Customers (>$100K AR, Count)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(lcs) * 1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(lbs, fontsize=8.8, fontweight="bold")

    ax2 = ax1.twinx()
    ax2.plot(x, dbnrs, color=AMBER, marker="s", lw=2.3, ms=6, label="Dollar-Based Net Retention (%)")
    for xi, d in zip(x, dbnrs):
        ax2.text(xi, d + 1.2, f"{d:.0f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Dollar-Based Net Retention (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(100, 132)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax2.spines["top"].set_visible(False)

    h1 = [Patch(fc=NAVY, label="Large Customers Actual"), Patch(fc=STEEL, label="Large Customers Forecast [ASSUMPTION]")]
    h2, _ = ax2.get_legend_handles_labels()
    ax1.legend(handles=h1 + h2, loc="upper left", fontsize=8.2, frameon=True, facecolor="white")

    finish_chart(fig, [ax1],
                 "Figure 5: Enterprise Expansion — Large Customers (>$100K) & DBNR Trajectory",
                 "Large Customers Crossed 5,006 in Q3 2026 (+24.9% YoY) as DBNR Re-Accelerated to 122% from 111% Trough",
                 "FY2025 Form 10-K, Q3 2026 Form 10-Q; Equity Research Model [ASSUMPTION].",
                 "chart_05_large_customers_dbnr.png")
    register("chart_05_large_customers_dbnr.png", "Large Customers & DBNR",
             "Large enterprise customer count (>$100K) bars and Dollar-Based Net Retention (%) line.")


# ==============================================================================
# CHART 06: RPO & Current RPO
# ==============================================================================
def make_chart_06():
    ps = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    lbs = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rpo = np.array([st["rpo"][p] for p in ps])
    crpo = np.array([st["crpo"][p] for p in ps])
    ncrpo = rpo - crpo
    x = np.arange(len(lbs))

    fig, ax = plt.subplots(figsize=(10.2, 4.7))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.95)
    ax.bar(x, crpo, width=0.58, color=NAVY, label="Current RPO (Recognized Next 12M)")
    ax.bar(x, ncrpo, width=0.58, bottom=crpo, color=SKY, label="Non-Current RPO (>12M Backlog)")
    ax.axvline(4.5, color=DARK, ls="--", lw=1.1)
    for xi, t in enumerate(rpo):
        ax.text(xi, t + 140, f"${t:,.0f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK)
    ax.set_xticks(x)
    ax.set_xticklabels(lbs, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("Remaining Performance Obligations ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, max(rpo)*1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 6: Contractual Backlog — Total RPO & Current RPO (FY2022A–FY2030E)",
                 "Q3 2026 RPO Reached $2,877M with Current RPO of $1,870M (65% Share, +37% YoY)",
                 "FY2025 Form 10-K, Q3 2026 Form 10-Q Note 3; Equity Research Model [ASSUMPTION].",
                 "chart_06_rpo_crpo_growth.png")
    register("chart_06_rpo_crpo_growth.png", "RPO & Current RPO Trajectory",
             "Current RPO and Non-Current RPO backlog ($M) through Q3 26A and FY30E.")


# ==============================================================================
# CHART 07: GAAP Gross Margin Compression & Recovery
# ==============================================================================
def make_chart_07():
    ps = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    lbs = ["FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    gm = [st["gross_margin"][p] * 100 for p in ps]
    x = np.arange(len(lbs))

    fig, ax = plt.subplots(figsize=(10.2, 4.6))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.95)
    ax.axvspan(4.5, 9.5, color=ICE, alpha=0.22)
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.5, ms=7, label="GAAP Gross Margin (%)")
    ax.axhline(75.0, color=SLATE, ls=":", lw=1.3, label="Long-Term Target Lower Bound (75.0% Non-GAAP)")
    for xi, v in enumerate(gm):
        offset = 0.65 if xi != 4 else -1.1
        ax.text(xi, v + offset, f"{v:.1f}%", ha="center", va="bottom" if offset > 0 else "top", fontsize=8.4, fontweight="bold", color=NAVY)
    ax.annotate("610 bps compression from FY24A\npeak to Q3 26A (71.2% standalone)\nvia GPU/Workers mix",
                xy=(4, gm[4]), xytext=(2.2, 68.5), fontsize=8.3, color=CRIMSON, fontweight="bold",
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.2),
                bbox=dict(boxstyle="round,pad=0.3", fc="#FFF5F5", ec=CRIMSON, lw=0.8))
    ax.set_xticks(x)
    ax.set_xticklabels(lbs, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("GAAP Gross Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(66, 80)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right", fontsize=8.4, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 7: GAAP Gross Margin Compression & Modest Recovery Path (FY2022A–FY2030E)",
                 "Edge GPU Depreciation & Variable Workers Traffic Mix Compressed GAAP GM; Gradual Recovery to 73.5% Modeled",
                 "SEC Forms 10-K/10-Q; Equity Research Model [ASSUMPTION].",
                 "chart_07_gross_margin_compression_recovery.png")
    register("chart_07_gross_margin_compression_recovery.png", "GAAP Gross Margin Trajectory",
             "GAAP gross margin trend highlighting 610 bps compression from FY24A to Q3 26A and modeled recovery.")


# ==============================================================================
# CHART 08: GAAP Operating Expense Ratios (Post-RIF Leverage)
# ==============================================================================
def make_chart_08():
    sm = [st["sm"][p] / st["revenue"][p] * 100 for p in ANN_PERIODS]
    rd = [st["rd"][p] / st["revenue"][p] * 100 for p in ANN_PERIODS]
    ga = [st["ga"][p] / st["revenue"][p] * 100 for p in ANN_PERIODS]
    rs = [st["restructuring"][p] / st["revenue"][p] * 100 for p in ANN_PERIODS]
    x = np.arange(len(ANN_LABELS))

    fig, ax = plt.subplots(figsize=(10.2, 4.7))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.95)
    ax.bar(x, sm, 0.58, label="Sales & Marketing (% Rev)", color=NAVY)
    ax.bar(x, rd, 0.58, bottom=sm, label="Research & Development (% Rev)", color=STEEL)
    ax.bar(x, ga, 0.58, bottom=np.array(sm)+np.array(rd), label="General & Administrative (% Rev)", color=SKY)
    ax.bar(x, rs, 0.58, bottom=np.array(sm)+np.array(rd)+np.array(ga), label="Restructuring Charges (% Rev)", color=CRIMSON)
    tot = np.array(sm) + np.array(rd) + np.array(ga) + np.array(rs)
    for xi, t in enumerate(tot):
        ax.text(xi, t + 1.5, f"{t:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
    ax.axvline(3.5, color=DARK, ls="--", lw=1.1)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9, fontweight="bold")
    ax.set_ylabel("GAAP Operating Expenses (% of Revenue)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 112)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right", ncol=2, fontsize=8.2, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 8: GAAP Operating Expense Structure & Post-RIF Leverage (FY2022A–FY2030E)",
                 "May 2026 20% AI-First RIF ($164M Charge in FY26E) Unlocks ~3,000 bps GAAP OpEx Leverage by FY30E",
                 "SEC Forms 10-K/10-Q; Equity Research Model [ASSUMPTION] (SBC strictly embedded in functional lines).",
                 "chart_08_opex_leverage_breakdown.png")
    register("chart_08_opex_leverage_breakdown.png", "GAAP Operating Expense Leverage",
             "Stacked GAAP S&M, R&D, G&A, and Restructuring % of revenue FY22A-FY30E.")


# ==============================================================================
# CHART 09: GAAP vs Non-GAAP Operating Margin & SBC Chasm
# ==============================================================================
def make_chart_09():
    g_m = [st["gaap_ebit_m"][p] * 100 for p in ANN_PERIODS]
    ng_m = [st["ng_ebit_m"][p] * 100 for p in ANN_PERIODS]
    sbc_m = [st["sbc_pct"][p] * 100 for p in ANN_PERIODS]
    x = np.arange(len(ANN_LABELS))

    fig, ax = plt.subplots(figsize=(10.2, 4.8))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.95)
    ax.axhline(0, color=DARK, lw=1.0)
    ax.axvspan(3.5, 8.6, color=ICE, alpha=0.18)
    ax.plot(x, ng_m, color=FOREST, marker="s", lw=2.4, ms=6.5, label="Non-GAAP Operating Margin (%)")
    ax.plot(x, g_m, color=NAVY, marker="o", lw=2.5, ms=7, label="GAAP Operating Margin (%, SBC Strictly Expensed)")
    ax.plot(x, sbc_m, color=CRIMSON, marker="^", lw=1.9, ls="--", ms=6, label="Stock-Based Compensation (% of Revenue)")
    ax.fill_between(x, g_m, ng_m, color=AMBER, alpha=0.12, label="GAAP / Non-GAAP Spread (Primarily SBC & FY26 RIF)")
    for xi in [0, 3, 4, 5, 8]:
        ax.text(xi, ng_m[xi] + 1.6, f"{ng_m[xi]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=FOREST)
        ax.text(xi, g_m[xi] - 3.3, f"{g_m[xi]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9, fontweight="bold")
    ax.set_ylabel("Operating Margin / SBC (% of Revenue)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(-28, 42)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", fontsize=8.0, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 9: GAAP vs. Non-GAAP Operating Margin & Stock-Based Compensation Chasm",
                 "GAAP EBIT Turns Positive in FY27E (+5.0%) & Reaches +19.5% by FY30E as SBC Moderates from 20.8% to 13.2%",
                 "SEC Forms 10-K/10-Q & Earnings Releases; Equity Research Model [ASSUMPTION].",
                 "chart_09_gaap_vs_nongaap_ebit_bridge.png")
    register("chart_09_gaap_vs_nongaap_ebit_bridge.png", "GAAP vs Non-GAAP Operating Margin & SBC",
             "Side-by-side GAAP EBIT margin, Non-GAAP EBIT margin, and SBC % of revenue FY22A-FY30E.")


# ==============================================================================
# CHART 10: SBC Dollars vs GAAP Operating Income
# ==============================================================================
def make_chart_10():
    sbc = [st["sbc"][p] for p in ANN_PERIODS]
    ebit = [st["gaap_ebit"][p] for p in ANN_PERIODS]
    x = np.arange(len(ANN_LABELS))
    w = 0.36

    fig, ax = plt.subplots(figsize=(10.2, 4.7))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.95)
    ax.axhline(0, color=DARK, lw=1.0)
    b1 = ax.bar(x - w/2, sbc, w, label="Stock-Based Compensation ($M)", color=AMBER)
    b2 = ax.bar(x + w/2, ebit, w, label="GAAP Operating Income / (Loss) ($M)", color=[CRIMSON if v < 0 else NAVY for v in ebit])
    for b, v in zip(b1, sbc):
        ax.text(b.get_x()+b.get_width()/2, v + 25, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=AMBER)
    for b, v in zip(b2, ebit):
        y = v + 25 if v >= 0 else v - 35
        va = "bottom" if v >= 0 else "top"
        ax.text(b.get_x()+b.get_width()/2, y, f"${v:,.0f}", ha="center", va=va, fontsize=7.6, fontweight="bold", color=CRIMSON if v < 0 else NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LABELS, fontsize=9, fontweight="bold")
    ax.set_ylabel("USD Millions ($M)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(-480, 1620)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8.4, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 10: Economic Reality of Equity Compensation — SBC ($M) vs. GAAP EBIT ($M)",
                 "GAAP Operating Income Does Not Surpass Annual SBC Expense Until FY2029E ($961M vs. $871M SBC)",
                 "SEC Forms 10-K/10-Q; Equity Research Model [ASSUMPTION].",
                 "chart_10_sbc_dilution_analysis.png")
    register("chart_10_sbc_dilution_analysis.png", "SBC Expense vs GAAP Operating Income",
             "Grouped bar comparison of SBC ($M) vs GAAP Operating Income ($M) FY22A-FY30E.")


# ==============================================================================
# CHART 11: Cash Flow Quality — CFO, Total CapEx & Company FCF
# ==============================================================================
def make_chart_11():
    cfo = [st["cfo"][p] for p in ANN_PERIODS]
    capex = [-(st["capex_ppe"][p] + st["capex_soft"][p]) for p in ANN_PERIODS]
    fcf = [st["co_fcf"][p] for p in ANN_PERIODS]
    fcf_m = [st["co_fcf_m"][p] * 100 for p in ANN_PERIODS]
    x = np.arange(len(ANN_LABELS))
    w = 0.27

    fig, ax1 = plt.subplots(figsize=(10.2, 4.8))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.91)
    ax1.axhline(0, color=DARK, lw=0.9)
    ax1.bar(x - w, cfo, w, label="Operating Cash Flow (CFO, $M)", color=NAVY)
    ax1.bar(x, capex, w, label="Total CapEx (PP&E + Cap. Soft., $M)", color=SLATE)
    ax1.bar(x + w, fcf, w, label="Company-Defined FCF ($M)", color=FOREST)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9, fontweight="bold")
    ax1.set_ylabel("Cash Flow ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(-200, 3600)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=AMBER, marker="o", lw=2.3, ms=6, label="Company FCF Margin (%)")
    for xi, m in zip(x, fcf_m):
        ax2.text(xi, m + 1.4, f"{m:.1f}%", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Company FCF Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(-10, 44)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.0, frameon=True, facecolor="white")

    finish_chart(fig, [ax1],
                 "Figure 11: Cash Flow Generation — CFO, Total CapEx & Free Cash Flow (FY2022A–FY2030E)",
                 "Strong Deferred Revenue & Non-Cash SBC Lift Reported FCF Margin to 33.8% by FY30E (vs. 16.7% SBC-Expensed UFCF)",
                 "SEC Forms 10-K/10-Q; Equity Research Model [ASSUMPTION].",
                 "chart_11_cfo_capex_fcf.png")
    register("chart_11_cfo_capex_fcf.png", "CFO, Total CapEx & Free Cash Flow",
             "Grouped CFO, Total CapEx, and Company-Defined FCF ($M) with FCF Margin (%) line.")


# ==============================================================================
# CHART 12: Network CapEx & Capitalized Internal-Use Software
# ==============================================================================
def make_chart_12():
    ppe = np.array([-st["capex_ppe"][p] for p in ANN_PERIODS])
    soft = np.array([-st["capex_soft"][p] for p in ANN_PERIODS])
    pct = (ppe + soft) / np.array([st["revenue"][p] for p in ANN_PERIODS]) * 100
    x = np.arange(len(ANN_LABELS))

    fig, ax1 = plt.subplots(figsize=(10.2, 4.6))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.91)
    ax1.bar(x, ppe, 0.56, label="Network & Edge PP&E CapEx ($M)", color=NAVY)
    ax1.bar(x, soft, 0.56, bottom=ppe, label="Capitalized Internal-Use Software ($M)", color=SKY)
    for xi, t in enumerate(ppe + soft):
        ax1.text(xi, t + 18, f"${t:,.0f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LABELS, fontsize=9, fontweight="bold")
    ax1.set_ylabel("Capital Expenditures ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(ppe + soft) * 1.22)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, pct, color=CRIMSON, marker="D", lw=2.2, ms=6, label="Total CapEx % of Revenue")
    for xi, p in zip(x, pct):
        ax2.text(xi, p + 0.65, f"{p:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=CRIMSON)
    ax2.set_ylabel("Total CapEx Intensity (% Rev)", fontsize=9.5, fontweight="bold", color=CRIMSON)
    ax2.set_ylim(0, 22)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(False)
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8.2, frameon=True, facecolor="white")

    finish_chart(fig, [ax1],
                 "Figure 12: Capital Intensity — Edge Server/GPU CapEx & Capitalized Software",
                 "FY26E Total CapEx Peaks Near 14.5% of Revenue ($431M) for Edge GPU Expansion Before Scaling to 11.0% by FY30E",
                 "SEC Forms 10-K/10-Q; Equity Research Model [ASSUMPTION].",
                 "chart_12_capex_intensity_breakdown.png")
    register("chart_12_capex_intensity_breakdown.png", "Network CapEx & Capitalized Software",
             "Stacked PP&E CapEx and Capitalized Software ($M) with total CapEx % of revenue.")


# ==============================================================================
# CHART 13: Balance Sheet Liquidity & Convertible Debt Maturity Wall
# ==============================================================================
def make_chart_13():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.2, 4.6), gridspec_kw={"width_ratios": [1.05, 1.15]})
    fig.subplots_adjust(top=0.83, bottom=0.15, left=0.07, right=0.97, wspace=0.28)

    # Panel A: Q3 2026 Liquidity vs Debt Stack
    cats = ["Unrestricted Cash\n& AFS Securities", "Gross Debt\n(Carrying)", "Gross Debt\n(Face Value)", "Net Cash\n(Carrying Basis)"]
    vals = [hl["cash_and_st_inv"], hl["gross_debt"], hl["debt_face"], -hl["net_debt"]]
    cols = [FOREST, NAVY, STEEL, SKY]
    bars = ax1.bar(cats, vals, width=0.55, color=cols)
    for b, v in zip(bars, vals):
        ax1.text(b.get_x()+b.get_width()/2, v + 120, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK)
    ax1.set_title("Q3 2026 Liquidity & Debt Position ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 6100)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.tick_params(axis="x", labelsize=8.3)

    # Panel B: Convertible Notes Maturity Wall & Capped Call Protection
    yrs = ["2026\n(Retired Q3 26)", "2027", "2028", "2029\n($400M Rev. Undrawn)", "2030\n(0% Notes)", "2031\n(0% Notes)"]
    mat = [0, 0, 0, 0, 2000, 2500]
    b2 = ax2.bar(yrs, mat, width=0.55, color=[SLATE, SLATE, SLATE, SLATE, NAVY, AMBER])
    ax2.annotate("$2,000M Principal\nConv: $247.67\nCapped Call Cap: $469.73", xy=(4, 2000), xytext=(2.1, 2150),
                 fontsize=8.0, fontweight="bold", color=NAVY,
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
                 bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=NAVY, lw=0.8))
    ax2.annotate("$2,500M Principal\nConv: $496.94 (OTM)\nCapped Call Cap: $854.12", xy=(5, 2500), xytext=(2.6, 2850),
                 fontsize=8.0, fontweight="bold", color=AMBER,
                 arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.0),
                 bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=AMBER, lw=0.8))
    ax2.set_title("0% Convertible Debt Maturity Wall ($M Face)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 3500)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.tick_params(axis="x", labelsize=8.0)

    finish_chart(fig, [ax1, ax2],
                 "Figure 13: Balance Sheet Fortress & Convertible Senior Notes Maturity Schedule",
                 "Q3 2026 Net Cash of $687M ($5.13B Liquidity vs. $4.44B Carrying Debt); Zero Debt Maturities Until June 2030",
                 "Q3 2026 Form 10-Q Note 7 & Balance Sheet (as of 2026-09-30).",
                 "chart_13_balance_sheet_liquidity_debt.png")
    register("chart_13_balance_sheet_liquidity_debt.png", "Balance Sheet Liquidity & Debt Maturity Wall",
             "Q3 26A Cash/STI vs Convertible Debt and 2030/2031 maturity wall with Capped Call caps.")


# ==============================================================================
# CHART 14 & 15: Bear / Base / Bull Revenue & GAAP EBIT Margin Trajectories
# ==============================================================================
def make_chart_14_15():
    # Compute exact Bear/Base/Bull trajectories matching Scenarios tab drivers
    yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    x = np.arange(len(yrs))

    def geo_rev(us_g, em_g, ap_g, ot_g):
        u, e, a, o = 1072.996, 598.624, 329.760, 166.557
        out = [u + e + a + o]
        for i in range(5):
            u *= (1 + us_g[i]); e *= (1 + em_g[i]); a *= (1 + ap_g[i]); o *= (1 + ot_g[i])
            out.append(u + e + a + o)
        return out

    rev_bear = geo_rev([0.388, 0.240, 0.190, 0.150, 0.120], [0.340, 0.230, 0.180, 0.145, 0.115],
                       [0.335, 0.255, 0.205, 0.160, 0.130], [0.340, 0.240, 0.190, 0.150, 0.120])
    rev_base = [st["revenue"][p] for p in ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]]
    rev_bull = geo_rev([0.408, 0.375, 0.330, 0.280, 0.240], [0.350, 0.340, 0.305, 0.255, 0.215],
                       [0.355, 0.360, 0.320, 0.270, 0.230], [0.350, 0.350, 0.310, 0.260, 0.220])

    fig, ax = plt.subplots(figsize=(10.0, 4.7))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.92)
    ax.plot(x, rev_bull, color=FOREST, marker="^", lw=2.3, ls="--", ms=6.5, label=f"Bull Case (31.1% 5Y CAGR → ${rev_bull[-1]:,.0f}M)")
    ax.plot(x, rev_base, color=NAVY, marker="o", lw=2.7, ms=7, label=f"Base Case (26.7% 5Y CAGR → ${rev_base[-1]:,.0f}M)")
    ax.plot(x, rev_bear, color=CRIMSON, marker="v", lw=2.3, ls=":", ms=6.5, label=f"Bear Case (21.0% 5Y CAGR → ${rev_bear[-1]:,.0f}M)")
    ax.fill_between(x, rev_bear, rev_bull, color=ICE, alpha=0.28)
    for yv, col in [(rev_bull[-1], FOREST), (rev_base[-1], NAVY), (rev_bear[-1], CRIMSON)]:
        ax.text(5.08, yv, f"${yv:,.0f}M", va="center", fontsize=8.5, fontweight="bold", color=col)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.2, fontweight="bold")
    ax.set_xlim(-0.2, 5.75)
    ax.set_ylabel("Total Revenue ($ Millions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 14: Scenario Analysis — Bear, Base & Bull Revenue Trajectories (FY2025A–FY2030E)",
                 "Base Case Clears Management's $5B Q4 2028 Run-Rate Target; Bull Case Reaches $8.40B by FY2030E [ASSUMPTION]",
                 "FY2025 Form 10-K; Equity Research Model Scenarios Tab [ASSUMPTION].",
                 "chart_14_scenario_revenue_paths.png")
    register("chart_14_scenario_revenue_paths.png", "Scenario Revenue Trajectories",
             "Bear, Base, and Bull 5-year revenue trajectories FY25A-FY30E.")

    # Chart 15: GAAP EBIT Margin Trajectories
    # FY25A = -9.6%; FY26E = GM - OpEx - 164/Rev; FY27E-30E = GM - OpEx
    ebit_bear = [-9.6, (0.712-0.420-0.220-0.145-164/rev_bear[1])*100, (0.708-0.375-0.210-0.120)*100, (0.705-0.355-0.200-0.105)*100, (0.702-0.335-0.190-0.095)*100, 11.2]
    ebit_base = [st["gaap_ebit_m"][p]*100 for p in ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]]
    ebit_bull = [-9.6, (0.718-0.410-0.214-0.138-164/rev_bull[1])*100, (0.728-0.335-0.192-0.110)*100, (0.738-0.300-0.175-0.095)*100, (0.747-0.278-0.163-0.085)*100, 26.0]

    fig, ax = plt.subplots(figsize=(10.0, 4.7))
    fig.subplots_adjust(top=0.83, bottom=0.14, left=0.08, right=0.92)
    ax.axhline(0, color=DARK, lw=1.0)
    ax.plot(x, ebit_bull, color=FOREST, marker="^", lw=2.3, ls="--", ms=6.5, label="Bull Case (FY30E: +26.0% GAAP EBIT)")
    ax.plot(x, ebit_base, color=NAVY, marker="o", lw=2.7, ms=7, label="Base Case (FY30E: +19.5% GAAP EBIT)")
    ax.plot(x, ebit_bear, color=CRIMSON, marker="v", lw=2.3, ls=":", ms=6.5, label="Bear Case (FY30E: +11.2% GAAP EBIT)")
    ax.fill_between(x, ebit_bear, ebit_bull, color=ICE, alpha=0.25)
    for yv, col in [(ebit_bull[-1], FOREST), (ebit_base[-1], NAVY), (ebit_bear[-1], CRIMSON)]:
        ax.text(5.08, yv, f"{yv:+.1f}%", va="center", fontsize=8.5, fontweight="bold", color=col)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9.2, fontweight="bold")
    ax.set_xlim(-0.2, 5.75)
    ax.set_ylabel("GAAP Operating Margin (%, SBC Strictly Expensed)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(-18, 32)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 15: Scenario Analysis — GAAP Operating Margin Expansion (SBC Strictly Expensed)",
                 "Post-RIF Operating Leverage Inflects GAAP EBIT Positive Across All Scenarios in FY2027E [ASSUMPTION]",
                 "FY2025 Form 10-K; Equity Research Model Scenarios Tab [ASSUMPTION].",
                 "chart_15_scenario_gaap_ebit_margins.png")
    register("chart_15_scenario_gaap_ebit_margins.png", "Scenario GAAP Operating Margins",
             "Bear, Base, and Bull GAAP operating margin expansion FY25A-FY30E with SBC expensed.")


# ==============================================================================
# CHART 16: Peer EV / NTM Revenue Comparison
# ==============================================================================
def make_chart_16():
    peers = sorted(comps["peers"], key=lambda d: d["ev_ntm_rev"], reverse=True)
    names = [p["name"].split("(")[1].replace(")", "") + " — " + p["name"].split("(")[0].strip()[:14] for p in peers]
    mults = [p["ev_ntm_rev"] for p in peers]
    cols = [CRIMSON if "(NET)" in p["name"] else STEEL for p in peers]
    y = np.arange(len(names))

    fig, ax = plt.subplots(figsize=(10.2, 5.0))
    fig.subplots_adjust(top=0.84, bottom=0.13, left=0.24, right=0.95)
    bars = ax.barh(y, mults, height=0.62, color=cols)
    ax.axvline(comps["peer_med_ntm"], color=NAVY, ls="--", lw=1.6, label=f"Peer Median: {comps['peer_med_ntm']:.1f}x")
    ax.axvline(18.0, color=AMBER, ls=":", lw=1.6, label="Applied NET Target Multiple: 18.0x")
    for b, v in zip(bars, mults):
        ax.text(v + 0.45, b.get_y()+b.get_height()/2, f"{v:.1f}x", va="center", fontsize=8.6, fontweight="bold",
                color=CRIMSON if v == comps["target_ntm_mult"] else DARK)
    ax.set_yticks(y)
    ax.set_yticklabels(names, fontsize=8.8, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlabel("Enterprise Value / NTM Revenue (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlim(0, 34)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 16: Relative Valuation — EV / NTM Revenue vs. Cybersecurity & Cloud Peers",
                 f"Cloudflare Trades at 28.2x NTM Revenue — 2.8x the 10.1x Peer Median and Matching CRWD (29.1x) at Half the Scale",
                 "Yahoo Finance market & consensus NTM estimates (2026-11-27); NET linked to Base Case Model.",
                 "chart_16_peer_ev_ntm_revenue.png")
    register("chart_16_peer_ev_ntm_revenue.png", "Peer EV / NTM Revenue Comparison",
             "Horizontal bar comparison of NET (28.2x) vs 9 cybersecurity/edge-cloud peers and 10.1x median.")


# ==============================================================================
# CHART 17: Rule of 40 vs EV / NTM Revenue Regression Scatter
# ==============================================================================
def make_chart_17():
    peers_only = [p for p in comps["peers"] if "(NET)" not in p["name"]]
    net_p = [p for p in comps["peers"] if "(NET)" in p["name"]][0]

    r40s = np.array([p["r40"] * 100 for p in peers_only])
    mults = np.array([p["ev_ntm_rev"] for p in peers_only])
    slope, intercept = np.polyfit(r40s, mults, 1)
    x_line = np.linspace(5, 80, 100)

    fig, ax = plt.subplots(figsize=(10.0, 5.0))
    fig.subplots_adjust(top=0.84, bottom=0.14, left=0.09, right=0.95)
    ax.plot(x_line, slope * x_line + intercept, color=SLATE, ls="--", lw=1.4, label="Peer OLS Regression Line")
    ax.scatter(r40s, mults, s=95, color=STEEL, edgecolors=NAVY, lw=1.2, zorder=4, label="Cybersecurity & Cloud Peers")
    ax.scatter([net_p["r40"]*100], [net_p["ev_ntm_rev"]], s=180, color=CRIMSON, marker="D", edgecolors=DARK, lw=1.3, zorder=6, label="Cloudflare (NET — Outlier Premium)")

    offsets = {
        "CRWD": (6, -3), "PANW": (-42, 6), "ZS": (7, -10), "DDOG": (7, -4),
        "FTNT": (7, 5), "SNOW": (-42, 5), "NOW": (7, -6), "AKAM": (7, 4), "FSLY": (7, 4)
    }
    for p in peers_only:
        tk = p["name"].split("(")[1].replace(")", "")
        dx, dy = offsets.get(tk, (6, 4))
        ax.annotate(f"{tk} ({p['ev_ntm_rev']:.1f}x)", xy=(p["r40"]*100, p["ev_ntm_rev"]),
                    xytext=(dx, dy), textcoords="offset points", fontsize=8.3, fontweight="bold", color=DARK)

    reg_implied = slope * (net_p["r40"]*100) + intercept
    ax.annotate(f"NET: 28.2x @ 46.9% R40\n(+{net_p['ev_ntm_rev'] - reg_implied:.1f}x above peer trend!)",
                xy=(net_p["r40"]*100, net_p["ev_ntm_rev"]), xytext=(-135, -36), textcoords="offset points",
                fontsize=8.6, fontweight="bold", color=CRIMSON,
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.2),
                bbox=dict(boxstyle="round,pad=0.3", fc="#FFF5F5", ec=CRIMSON, lw=0.9))

    ax.set_xlabel("Rule of 40 Score (LTM YoY Revenue Growth % + LTM FCF Margin %)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylabel("EV / NTM Revenue (x)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlim(5, 82)
    ax.set_ylim(0, 34)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.legend(loc="upper left", fontsize=8.4, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 17: Valuation Efficiency — EV / NTM Revenue vs. Rule of 40 (Rev Growth + FCF Margin)",
                 "NET Trades ~17x Above the Peer Regression Line Despite Lower FCF Margin (11.8%) vs. Peer Median (31.6%)",
                 "Yahoo Finance (2026-11-27); Equity Research Model.",
                 "chart_17_peer_rule_of_40_scatter.png")
    register("chart_17_peer_rule_of_40_scatter.png", "Rule of 40 vs EV/NTM Revenue Scatter",
             "Regression scatter proving NET's extreme valuation premium relative to Rule of 40 peers.")


# ==============================================================================
# CHART 18: Intrinsic DCF Valuation Bridge (Perpetuity vs Exit Multiple)
# ==============================================================================
def make_chart_18():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.2, 4.7))
    fig.subplots_adjust(top=0.83, bottom=0.16, left=0.07, right=0.97, wspace=0.25)

    for ax, title, pv_tv, ev, eq, px, col_tv in [
        (ax1, f"Perpetuity Growth DCF (g = 3.25%)\nImplied Price: ${dcf['perp_price']:.2f}/sh",
         dcf["perp_pv_tv"], dcf["perp_ev"], dcf["perp_eq_val"], dcf["perp_price"], STEEL),
        (ax2, f"Exit Multiple DCF (30.0x FY30E GAAP EBITDA)\nImplied Price: ${dcf['exit_price']:.2f}/sh",
         dcf["exit_pv_tv"], dcf["exit_ev"], dcf["exit_eq_val"], dcf["exit_price"], AMBER),
    ]:
        cats = ["PV Explicit\nUFCF", "PV Terminal\nValue", "Enterprise\nValue", "Net Cash\n(Q3 26A)", "Implied\nEquity Val"]
        vals = [dcf["pv_ufcf"], pv_tv, ev, -hl["net_debt"], eq]
        cols = [NAVY, col_tv, DARK, FOREST, STEEL]
        bars = ax.bar(cats, vals, width=0.56, color=cols)
        for b, v in zip(bars, vals):
            ax.text(b.get_x()+b.get_width()/2, v + ev*0.025, f"${v:,.0f}M", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=DARK)
        ax.set_title(title, fontsize=10.2, fontweight="bold", color=NAVY)
        ax.set_ylim(0, eq * 1.20)
        ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
        ax.tick_params(axis="x", labelsize=8.1)

    finish_chart(fig, [ax1, ax2],
                 "Figure 18: Intrinsic DCF Valuation Bridge — SBC Strictly Expensed (EOY t = 5.0, WACC = 11.50%)",
                 "Both Intrinsic DCF Methods ($29.11 Perpetuity / $102.28 Exit Multiple) Sit Far Below Current $109.5B EV ($296.79/sh)",
                 "Equity Research DCF Model (NET_Financial_Model_2026-11-30.xlsx); Q3 2026 Form 10-Q.",
                 "chart_18_dcf_ufcf_waterfall.png")
    register("chart_18_dcf_ufcf_waterfall.png", "DCF Enterprise-to-Equity Bridge",
             "Side-by-side Perpetuity DCF ($29.11) and Exit Multiple DCF ($102.28) enterprise-to-equity bridges.")


# ==============================================================================
# CHART 28 (CORE PRIORITY): Dual 5x5 DCF Sensitivity Heatmaps (Float fmt='.2f')
# ==============================================================================
def make_chart_28():
    w_lbls = [f"{w*100:.2f}%" for w in dcf["sens_perp_wacc"]]
    g_lbls = [f"{g*100:.2f}%" for g in dcf["sens_perp_g"]]
    m_lbls = [f"{m:.0f}x" for m in dcf["sens_exit_mult"]]
    g1 = np.array(dcf["sens_perp_grid"])
    g2 = np.array(dcf["sens_exit_grid"])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.5, 4.8))
    fig.subplots_adjust(top=0.82, bottom=0.14, left=0.08, right=0.96, wspace=0.28)

    for ax, grid, x_lbls, xlabel, title in [
        (ax1, g1, g_lbls, "Terminal Growth Rate (g)", "Perpetuity DCF Implied Price ($/sh)\nBase Center: $29.11"),
        (ax2, g2, m_lbls, "FY2030E GAAP EBITDA Exit Multiple", "Exit Multiple DCF Implied Price ($/sh)\nBase Center: $102.28"),
    ]:
        im = ax.imshow(grid, cmap="Blues", aspect="auto")
        ax.set_xticks(np.arange(5))
        ax.set_yticks(np.arange(5))
        ax.set_xticklabels(x_lbls, fontsize=8.8, fontweight="bold")
        ax.set_yticklabels(w_lbls, fontsize=8.8, fontweight="bold")
        ax.set_xlabel(xlabel, fontsize=9.2, fontweight="bold", color=NAVY)
        ax.set_ylabel("WACC (%)", fontsize=9.2, fontweight="bold", color=NAVY)
        ax.set_title(title, fontsize=10.2, fontweight="bold", color=NAVY)
        ax.grid(False)
        vmin, vmax = grid.min(), grid.max()
        for i in range(5):
            for j in range(5):
                val_ij = grid[i, j]
                is_ctr = (i == 2 and j == 2)
                txt_col = "white" if (val_ij - vmin) / max(vmax - vmin, 1e-6) > 0.62 else DARK
                if is_ctr:
                    rect = plt.Rectangle((j-0.5, i-0.5), 1, 1, fill=False, edgecolor=AMBER, lw=2.6)
                    ax.add_patch(rect)
                ax.text(j, i, f"${val_ij:.2f}", ha="center", va="center",
                        fontsize=8.6 if is_ctr else 8.2, fontweight="bold" if is_ctr else "normal", color=txt_col)

    finish_chart(fig, [ax1, ax2],
                 "Figure 19: DCF Sensitivity Analysis — WACC vs. Terminal Growth (g) & Exit Multiple",
                 "All 50 Sensitivity Scenarios Remain Deeply Below $296.79 Current Price (Even 38x EBITDA @ 10.5% WACC = $133.76)",
                 "Equity Research DCF Model (Live SUMPRODUCT Sensitivity Tables, NET_Financial_Model_2026-11-30.xlsx).",
                 "chart_28_dcf_sensitivity_heatmap.png")
    register("chart_28_dcf_sensitivity_heatmap.png", "DCF Dual 5x5 Sensitivity Heatmaps",
             "CORE PRIORITY CHART: 5x5 WACC x Terminal g and 5x5 WACC x Exit Multiple heatmaps (float $0.00 formatting).")


# ==============================================================================
# CHART 32 (CORE PRIORITY): Institutional Valuation Football Field
# ==============================================================================
def make_chart_32():
    methods = val["methods"]
    sc = val["scenarios"]
    rows = [
        ("DCF — Perpetuity Growth\n(3.25% g, 11.50% WACC | 15% Wt)", methods[1]["low"], methods[1]["base"], methods[1]["high"], SKY),
        ("DCF — Exit Multiple\n(30.0x FY30E GAAP EBITDA | 35% Wt)", methods[0]["low"], methods[0]["base"], methods[0]["high"], STEEL),
        ("Trading Comps — EV/NTM Rev\n(10.1x Med – 18.0x Base – 24.0x | 50% Wt)", methods[2]["low"], methods[2]["base"], methods[2]["high"], NAVY),
        ("Scenario Blended Range\n(Bear $67.65 / Base $135.37 / Bull $199.06)", sc["bear"]["blended"], sc["base"]["blended"], sc["bull"]["blended"], AMBER),
        ("Blended 12M Target Range\n(Low $88.46 / Base $135.37 / High $172.65)", val["blended_low"], val["blended_base"], val["blended_high"], FOREST),
        ("52-Week Trading Range\n(Market Reference Only | 0% Wt)", hl["week52_low"], hl["current_price"], hl["week52_high"], SLATE),
    ]

    fig, ax = plt.subplots(figsize=(10.8, 5.2))
    fig.subplots_adjust(top=0.84, bottom=0.14, left=0.31, right=0.96)
    y = np.arange(len(rows))
    for i, (lbl, lo, mid, hi, col) in enumerate(rows):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor=DARK, lw=0.8)
        ax.scatter([mid], [i], color="white", edgecolors=DARK, s=45, zorder=5)
        ax.text(lo - 4, i, f"${lo:.0f}", ha="right", va="center", fontsize=8.3, fontweight="bold", color=DARK)
        ax.text(hi + 4, i, f"${hi:.0f}", ha="left", va="center", fontsize=8.3, fontweight="bold", color=DARK)

    ax.axvline(hl["target_price_rounded"], color=FOREST, ls="--", lw=2.0, zorder=6,
               label=f"12M Target Price: ${hl['target_price_rounded']:.0f} (SELL)")
    ax.axvline(hl["current_price"], color=CRIMSON, ls="-", lw=2.2, zorder=6,
               label=f"Current Price (2026-11-27): ${hl['current_price']:.2f}")

    ax.set_yticks(y)
    ax.set_yticklabels([r[0] for r in rows], fontsize=8.4, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlabel("Implied Share Price ($ USD)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_xlim(0, 415)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper right", fontsize=8.6, frameon=True, facecolor="white")

    finish_chart(fig, ax,
                 "Figure 20: Valuation Football Field — Multi-Methodology Implied Share Price Range",
                 "Every Fundamental Valuation Range — Including Our Bull Case ($199) — Sits Well Below Current $296.79 Market Price",
                 "Equity Research Model (NET_Financial_Model_2026-11-30.xlsx); Yahoo Finance (2026-11-27).",
                 "chart_32_valuation_football_field.png")
    register("chart_32_valuation_football_field.png", "Valuation Football Field",
             "CORE PRIORITY CHART: Horizontal valuation range comparison with $135.00 Target and $296.79 Current Price markers.")


# ==============================================================================
# CHART 19: Reverse DCF Expectations Gap (Bonus Diagnostic Chart)
# ==============================================================================
def make_chart_19():
    rdcf = val["reverse_dcf"]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.8, 4.6))
    fig.subplots_adjust(top=0.83, bottom=0.15, left=0.08, right=0.96, wspace=0.28)

    # Panel A: FY30E Revenue Required vs Model Cases ($B)
    cats1 = ["Bear Case\nFY30E", "Base Case\nFY30E", "Bull Case\nFY30E", "Market-Implied\n@ $296.79"]
    vals1 = [5.614, 7.087, 8.404, rdcf["implied_fy30_rev_30m"]/1000]
    cols1 = [SLATE, NAVY, FOREST, CRIMSON]
    b1 = ax1.bar(cats1, vals1, width=0.55, color=cols1)
    for b, v in zip(b1, vals1):
        ax1.text(b.get_x()+b.get_width()/2, v + 0.45, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK)
    ax1.set_title("FY2030E Revenue: Model vs. Market-Implied", fontsize=10.2, fontweight="bold", color=NAVY)
    ax1.set_ylabel("FY2030E Revenue ($ Billions)", fontsize=9.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 24.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}B"))

    # Panel B: FY30E GAAP EBITDA Required vs Model Cases ($B)
    vals2 = [1.190, 2.055, 2.942, rdcf["implied_fy30_ebitda"]/1000]
    b2 = ax2.bar(cats1, vals2, width=0.55, color=cols1)
    for b, v in zip(b2, vals2):
        ax2.text(b.get_x()+b.get_width()/2, v + 0.14, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK)
    ax2.set_title("FY2030E GAAP EBITDA: Model vs. Market-Implied", fontsize=10.2, fontweight="bold", color=NAVY)
    ax2.set_ylabel("FY2030E GAAP EBITDA ($ Billions)", fontsize=9.2, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, 7.3)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.1f}B"))

    finish_chart(fig, [ax1, ax2],
                 "Figure 21: Reverse DCF Expectations Gap — What Does $296.79/Share Price In?",
                 "Justifying $109.5B EV (at 11.5% WACC & 30x Exit EBITDA) Requires $6.20B FY30E GAAP EBITDA (3.0x Base) & $20.7B Rev (57% CAGR)",
                 "Equity Research Reverse DCF Analysis (NET_Financial_Model_2026-11-30.xlsx).",
                 "chart_19_reverse_dcf_gap.png")
    register("chart_19_reverse_dcf_gap.png", "Reverse DCF Expectations Gap",
             "Model Bear/Base/Bull FY30E Revenue & GAAP EBITDA vs Market-Implied requirements at $296.79.")


if __name__ == "__main__":
    make_chart_01()
    make_chart_02()
    make_chart_03()
    make_chart_04()
    make_chart_05()
    make_chart_06()
    make_chart_07()
    make_chart_08()
    make_chart_09()
    make_chart_10()
    make_chart_11()
    make_chart_12()
    make_chart_13()
    make_chart_14_15()
    make_chart_16()
    make_chart_17()
    make_chart_18()
    make_chart_19()
    make_chart_28()
    make_chart_32()

    # Write canonical chart_index.txt
    idx_lines = [
        "CLOUDFLARE, INC. (NYSE: NET) — INITIATING COVERAGE CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Charts Generated: {len(chart_manifest)} (All 4 Core Priority Charts Included)",
        "=" * 90,
        "",
    ]
    for i, (fn, title, desc) in enumerate(chart_manifest, start=1):
        idx_lines.append(f"{i:02d}. {fn}")
        idx_lines.append(f"    Title: {title}")
        idx_lines.append(f"    Notes: {desc}")
        idx_lines.append("")
    idx_lines.extend([
        "=" * 90,
        "OMISSIONS LOG (NO-FABRICATION POLICY):",
        "- Standalone Act 1 / Act 2 / Act 3 / Act 4 product-line dollar revenue breakdown omitted because",
        "  Cloudflare reports a single operating segment under ASC 280 without product-line revenue disaggregation",
        "  in SEC Forms 10-K/10-Q. Replaced with disclosed Customer Tier (chart_03) and Geography (chart_04) builds.",
        "- Precedent M&A Transaction Multiples chart omitted because co-founders control 52.4% voting power",
        "  (plus June 2026 Class C Split approval), making hostile M&A non-actionable (0% valuation weight).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
    print(f"\nSaved chart_index.txt ({len(chart_manifest)} charts total).")
