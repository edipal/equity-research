#!/usr/bin/env python3
"""Generate 22 institutional 300-DPI PNG charts + chart_index.txt for Ball Corporation (NYSE: BALL)."""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[5]
BALL_DIR = REPO_ROOT / "research" / "companies" / "BALL"
DATA_DIR = BALL_DIR / "data"
MODEL_PATH = BALL_DIR / "models" / "BALL_Financial_Model_2026-11-30.xlsx"
OUT_DIR = Path(__file__).resolve().parent
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#BFBFBF"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK_GREY = "#404040"


def save_fig(fig, fname: str, source: str) -> Path:
    fig.text(0.02, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    out = OUT_DIR / fname
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main() -> None:
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_comp = wb["Comparable Companies"]

    periods = snap["periods_flow"]  # ['FY2024A','FY2025A','LTM Q3 26A','FY2026E','FY2027E','FY2028E','FY2029E','FY2030E']
    # Clean annual series (exclude LTM stub idx 2 for clean annual progression where appropriate)
    ann_idx = [0, 1, 3, 4, 5, 6, 7]
    ann_lbls = [periods[i] for i in ann_idx]
    ann_x = np.arange(len(ann_lbls))

    def pick_ann(arr):
        return [float(arr[i]) for i in ann_idx]

    index_entries = []

    # ------------------------------------------------------------------
    # Chart 01: 24M Relative Stock Price Performance (BALL vs S&P 500 & XLB)
    # ------------------------------------------------------------------
    bdf = pd.read_csv(DATA_DIR / "ball_history.csv")
    sdf = pd.read_csv(DATA_DIR / "gspc_history.csv")
    xdf = pd.read_csv(DATA_DIR / "xlb_history.csv")
    for df in (bdf, sdf, xdf):
        df["dt"] = pd.to_datetime(df["Date"].str[:10])
    cutoff = pd.Timestamp("2026-11-27")
    start_24m = cutoff - pd.Timedelta(days=730)
    b24 = bdf[(bdf["dt"] >= start_24m) & (bdf["dt"] <= cutoff)].set_index("dt")["Close"]
    s24 = sdf[(sdf["dt"] >= start_24m) & (sdf["dt"] <= cutoff)].set_index("dt")["Close"]
    x24 = xdf[(xdf["dt"] >= start_24m) & (xdf["dt"] <= cutoff)].set_index("dt")["Close"]
    m24 = pd.concat([b24.rename("BALL"), s24.rename("SPX"), x24.rename("XLB")], axis=1).dropna()
    norm = m24 / m24.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [2.2, 1.3]}, sharex=True)
    ax1.plot(m24.index, m24["BALL"], color=NAVY, lw=2.0, label="BALL Close ($)")
    ax1.axhline(67.05, color=BLUE, ls=":", lw=1.1, label="Current: $67.05 (2026-11-27)")
    ax1.axhline(73.50, color=GREEN, ls="--", lw=1.3, label="12M Target: $73.50 (Hold)")
    ax1.fill_between(m24.index, 46.65, 69.58, color=PALE_BLUE, alpha=0.14, label="52W Range ($46.65–$69.58)")
    ax1.set_ylabel("Share Price ($)", fontweight="bold")
    ax1.set_title("Figure 1 — Ball Corporation (NYSE: BALL) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5, ncol=2)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(norm.index, norm["BALL"], color=NAVY, lw=1.8, label=f"BALL ({norm['BALL'].iloc[-1]-100:+.1f}%)")
    ax2.plot(norm.index, norm["SPX"], color=ORANGE, lw=1.5, label=f"S&P 500 ({norm['SPX'].iloc[-1]-100:+.1f}%)")
    ax2.plot(norm.index, norm["XLB"], color=GREY, lw=1.5, ls="--", label=f"Materials XLB ({norm['XLB'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#999999", lw=0.8)
    ax2.set_ylabel("Indexed (100)", fontweight="bold")
    ax2.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.85, fontsize=8.5, ncol=3)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "Yahoo Finance (yfinance) daily closes through 2026-11-27; Equity Research target [ASSUMPTION].")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "yfinance daily prices through 2026-11-27"))

    # ------------------------------------------------------------------
    # Chart 02: Consolidated Revenue & YoY Growth (FY24A-FY30E)
    # ------------------------------------------------------------------
    revs = pick_ann(snap["is"]["NetSales"])
    yoy = [x * 100 for x in pick_ann(snap["is"]["YoY"])]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    colors_bar = [NAVY, NAVY] + [BLUE]*5
    bars = ax1.bar(ann_x, revs, width=0.58, color=colors_bar, alpha=0.90, label="Net Sales ($M)")
    ax1.axvline(1.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.text(1.62, max(revs)*1.03, "Forecast [ASSUMPTION] →", fontsize=8.8, color=DARK_GREY, fontweight="bold")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 220, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs)*1.16)
    ax1.set_xticks(ann_x); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("Net Sales ($M)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(ann_x, yoy, color=ORANGE, marker="o", lw=2.2, label="YoY Growth %")
    for x, g in zip(ann_x, yoy):
        ax2.text(x, g + 1.0, f"{g:+.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(-8, 25)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 2 — Pure-Play Continuing Operations Net Sales & YoY Growth (FY2024A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=9)
    save_fig(fig, "chart_02_revenue_and_growth.png", "Ball FY2025 Form 10-K, Q3 2026 Form 10-Q, & BALL Financial Model (FY26E spike driven by LME aluminum pass-through) [ASSUMPTION].")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 03 (CORE ⭐): Revenue by Reportable Segment — Stacked Area
    # ------------------------------------------------------------------
    seg = snap["rev_segments"]
    fig, ax = plt.subplots(figsize=(9, 5.2))
    ax.stackplot(
        ann_x,
        pick_ann(seg["BPNCA"]),
        pick_ann(seg["BPEMEA"]),
        pick_ann(seg["BPSA"]),
        pick_ann(seg["Other"]),
        labels=["BPNCA (North & Central America)", "BPEMEA (Recast incl. Benepack/India)", "BPSA (South America)", "Other (PHC Aerosols & Bottles)"],
        colors=[NAVY, BLUE, LIGHT_BLUE, ORANGE],
        alpha=0.90,
    )
    ax.axvline(1.5, color=DARK_GREY, ls="--", lw=1.2)
    ax.text(1.6, max(revs)*1.01, "Projected [ASSUMPTION] →", fontsize=9, color=DARK_GREY, fontweight="bold")
    ax.set_xticks(ann_x); ax.set_xticklabels(ann_lbls)
    ax.set_ylabel("Net Sales ($M)", fontweight="bold")
    ax.set_ylim(0, max(revs)*1.12)
    ax.set_title("Figure 3 — Consolidated Net Sales by Reportable Segment (FY2024A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Ball FY2025 10-K Note 3, Q3 2026 10-Q Note 3 (Q1 2026 segment recast), & Revenue Model [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Core ⭐)", "Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 04 (CORE ⭐): Revenue by Geography — Stacked Bar
    # ------------------------------------------------------------------
    geo = snap["rev_geo"]
    us_v = np.array(pick_ann(geo["US"]))
    br_v = np.array(pick_ann(geo["Brazil"]))
    ot_v = np.array(pick_ann(geo["OtherIntl"]))
    fig, ax = plt.subplots(figsize=(9, 5.2))
    w = 0.58
    ax.bar(ann_x, us_v, w, label="United States", color=NAVY)
    ax.bar(ann_x, br_v, w, bottom=us_v, label="Brazil", color=GREEN)
    ax.bar(ann_x, ot_v, w, bottom=us_v + br_v, label="Other International (Europe, Canada, Mexico, EMEA)", color=LIGHT_BLUE)
    ax.axvline(1.5, color=DARK_GREY, ls="--", lw=1.1)
    for x, tot in zip(ann_x, us_v + br_v + ot_v):
        ax.text(x, tot + 220, f"${tot:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(ann_x); ax.set_xticklabels(ann_lbls)
    ax.set_ylabel("Net Sales ($M)", fontweight="bold")
    ax.set_ylim(0, max(revs)*1.15)
    ax.set_title("Figure 4 — Consolidated Net Sales by Geographic Area (FY2024A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Ball FY2025 10-K Note 3 & Revenue Model (FY26E–FY30E [ASSUMPTION]).")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (Core ⭐)", "Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 05: Comparable Segment Operating Earnings & Margins
    # ------------------------------------------------------------------
    cse = snap["comp_seg_op_earn"]
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    bw = 0.25
    ax1.bar(ann_x - bw, pick_ann(cse["BPNCA"]), bw, color=NAVY, label="BPNCA Comp. Op. Earnings ($M)")
    ax1.bar(ann_x, pick_ann(cse["BPEMEA"]), bw, color=BLUE, label="BPEMEA Comp. Op. Earnings ($M)")
    ax1.bar(ann_x + bw, pick_ann(cse["BPSA"]), bw, color=GREEN, label="BPSA Comp. Op. Earnings ($M)")
    ax1.axvline(1.5, color=DARK_GREY, ls="--", lw=1.0)
    ax1.set_xticks(ann_x); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("Comparable Operating Earnings ($M)", fontweight="bold")
    ax2 = ax1.twinx()
    cmgn = [x * 100 for x in pick_ann(cse["Margin"])]
    ax2.plot(ann_x, cmgn, color=ORANGE, marker="s", lw=2.2, label="Consolidated Comp. Op. Margin %")
    for x, m in zip(ann_x, cmgn):
        ax2.text(x, m + 0.35, f"{m:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(8, 16)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Consolidated Comp. Margin (%)", fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 5 — Segment Comparable Operating Earnings & Consolidated Margin (Non-GAAP CODM)", fontsize=12.0, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.2, ncol=2)
    save_fig(fig, "chart_05_segment_operating_earnings.png", "Ball FY2025 10-K Note 3, Q3 2026 10-Q Note 3, & Revenue Model [ASSUMPTION].")
    index_entries.append(("chart_05_segment_operating_earnings.png", "Segment Analysis", "Revenue Model tab"))

    # ------------------------------------------------------------------
    # Chart 06: LME Aluminum Futures (ALI=F) 4-Year Trajectory (Pass-Through Driver)
    # ------------------------------------------------------------------
    adf = pd.read_csv(DATA_DIR / "ali_history.csv")
    adf["dt"] = pd.to_datetime(adf["Date"].str[:10])
    adf = adf[(adf["dt"] >= "2023-01-01") & (adf["dt"] <= "2026-11-27")]
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.plot(adf["dt"], adf["Close"], color=NAVY, lw=1.7, label="Aluminum Futures (ALI=F, $/MT)")
    ax.fill_between(adf["dt"], adf["Close"].min()*0.95, adf["Close"], color=PALE_BLUE, alpha=0.25)
    ax.axhline(adf["Close"].mean(), color=ORANGE, ls="--", lw=1.3, label=f"4Y Avg: ${adf['Close'].mean():,.0f}/MT")
    ax.scatter([adf["dt"].iloc[-1]], [adf["Close"].iloc[-1]], color=RED, zorder=5, s=45)
    ax.annotate(f"Nov 27, 2026:\n${adf['Close'].iloc[-1]:,.0f}/MT", xy=(adf["dt"].iloc[-1], adf["Close"].iloc[-1]),
                xytext=(-90, -25), textcoords="offset points", fontweight="bold", fontsize=8.8, color=RED,
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2))
    ax.set_ylabel("Aluminum Futures Price ($/MT)", fontweight="bold")
    ax.set_title("Figure 6 — Aluminum Futures (ALI=F) 2023–2026: Pass-Through Revenue & Working Capital Driver", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_06_aluminum_passthrough_vs_margins.png", "Yahoo Finance (yfinance ALI=F) daily closes through 2026-11-27.")
    index_entries.append(("chart_06_aluminum_passthrough_vs_margins.png", "Industry & Pass-Through Economics", "yfinance ALI=F history"))

    # ------------------------------------------------------------------
    # Chart 07: Top-3 Customer Concentration (FY23-FY25 10-K Note 3)
    # ------------------------------------------------------------------
    yrs_c = ["FY2023A", "FY2024A", "FY2025A"]
    xc = np.arange(3)
    abi = np.array([15, 16, 15]); ko = np.array([13, 13, 14]); rb = np.array([8, 9, 11]); oth = 100 - abi - ko - rb
    fig, ax = plt.subplots(figsize=(8.5, 4.8))
    ax.bar(xc, abi, 0.52, label="AB InBev & Affiliates (15% FY25)", color=NAVY)
    ax.bar(xc, ko, 0.52, bottom=abi, label="Coca-Cola Bottlers & Affiliates (14% FY25)", color=BLUE)
    ax.bar(xc, rb, 0.52, bottom=abi+ko, label="Red Bull GmbH & Affiliates (11% FY25)", color=ORANGE)
    ax.bar(xc, oth, 0.52, bottom=abi+ko+rb, label="All Other Customers (60% FY25)", color="#D9D9D9")
    for i in range(3):
        ax.text(i, abi[i]/2, f"{abi[i]}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9.5)
        ax.text(i, abi[i]+ko[i]/2, f"{ko[i]}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9.5)
        ax.text(i, abi[i]+ko[i]+rb[i]/2, f"{rb[i]}%", ha="center", va="center", color="white", fontweight="bold", fontsize=9.5)
        ax.text(i, abi[i]+ko[i]+rb[i]+oth[i]/2, f"{oth[i]}%", ha="center", va="center", color=DARK_GREY, fontweight="bold", fontsize=9.5)
    ax.set_xticks(xc); ax.set_xticklabels(yrs_c, fontsize=10, fontweight="bold")
    ax.set_ylabel("% of Consolidated Net Sales", fontweight="bold")
    ax.set_ylim(0, 108)
    ax.set_title("Figure 7 — Customer Concentration: Top-3 Anchor Partners Rising to 40% of Sales (Red Bull +300 bps)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.10), ncol=2, frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_07_customer_concentration.png", "Ball Corporation FY2025 Form 10-K Note 3 (filed 2026-02-19).")
    index_entries.append(("chart_07_customer_concentration.png", "Customers & GTM", "FY2025 10-K Note 3"))

    # ------------------------------------------------------------------
    # Chart 08: Gross Margin (Excl. D&A vs Incl. D&A) & GAAP EBIT Margin
    # ------------------------------------------------------------------
    gm_ex = [x*100 for x in pick_ann(snap["is"]["GrossMargin_exDA"])]
    gm_in = [x*100 for x in pick_ann(snap["is"]["GrossMargin_inclDA"])]
    ebit_m = [x*100 for x in pick_ann(snap["is"]["GAAP_EBIT_Mgn"])]
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(ann_x, gm_ex, color=NAVY, marker="o", lw=2.3, label="Gross Margin (excl. D&A — Conversion Proxy)")
    ax.plot(ann_x, gm_in, color=BLUE, marker="s", lw=2.0, label="Gross Margin (incl. D&A)")
    ax.plot(ann_x, ebit_m, color=ORANGE, marker="^", lw=2.0, ls="--", label="GAAP Operating Margin (EBIT %)")
    ax.axvline(1.5, color=DARK_GREY, ls="--", lw=1.0)
    for x, v1, v3 in zip(ann_x, gm_ex, ebit_m):
        ax.text(x, v1 + 0.45, f"{v1:.1f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
        ax.text(x, v3 - 1.15, f"{v3:.1f}%", ha="center", va="top", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax.annotate("FY26E GAAP EBIT dip\n($475M non-cash UK\npension buyout)", xy=(2, ebit_m[2]), xytext=(2.4, 3.2),
                fontsize=8.2, color=RED, fontweight="bold", arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))
    ax.set_xticks(ann_x); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(2, 24)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (%)", fontweight="bold")
    ax.set_title("Figure 8 — Gross Margin & GAAP Operating Margin Evolution (FY2024A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.6)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_08_gross_and_conversion_margins.png", "Ball FY2025 10-K, Q3 2026 10-Q, & Income Statement tab [ASSUMPTION].")
    index_entries.append(("chart_08_gross_and_conversion_margins.png", "Financial Performance", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 09: Adjusted EBITDA & Margin Trajectory (SBC Strictly Expensed)
    # ------------------------------------------------------------------
    adj_eb = pick_ann(snap["is"]["Adj_EBITDA"])
    adj_ebm = [x*100 for x in pick_ann(snap["is"]["Adj_EBITDA_Mgn"])]
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    bars = ax1.bar(ann_x, adj_eb, 0.56, color=[NAVY, NAVY]+[BLUE]*5, alpha=0.90, label="Adjusted EBITDA ($M, Ex-BCA, SBC Expensed)")
    ax1.axvline(1.5, color=DARK_GREY, ls="--", lw=1.1)
    for b, v in zip(bars, adj_eb):
        ax1.text(b.get_x()+b.get_width()/2, v+45, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(adj_eb)*1.20)
    ax1.set_xticks(ann_x); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("Adjusted EBITDA ($M)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(ann_x, adj_ebm, color=GREEN, marker="o", lw=2.3, label="Adjusted EBITDA Margin %")
    for x, m in zip(ann_x, adj_ebm):
        ax2.text(x, m+0.35, f"{m:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=GREEN)
    ax2.set_ylim(10, 20)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Adjusted EBITDA Margin (%)", fontweight="bold", color=GREEN)
    ax1.set_title("Figure 9 — Adjusted EBITDA & Margin Expansion (SBC Strictly Expensed, FY2024A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=False, fontsize=8.8)
    save_fig(fig, "chart_09_ebitda_and_margin_trajectory.png", "Ball FY2025 10-K, Q3 2026 10-Q, & Income Statement tab (SBC strictly expensed) [ASSUMPTION].")
    index_entries.append(("chart_09_ebitda_and_margin_trajectory.png", "Financial Performance", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 10: Diluted EPS — GAAP Continuing Ops vs. Non-GAAP Comparable
    # ------------------------------------------------------------------
    eps_g = pick_ann(snap["is"]["EPS_Cont_GAAP"])
    eps_c = pick_ann(snap["is"]["EPS_Comparable"])
    fig, ax = plt.subplots(figsize=(9, 4.9))
    bw = 0.35
    b1 = ax.bar(ann_x - bw/2, eps_g, bw, color=LIGHT_BLUE, label="GAAP Continuing Ops Diluted EPS ($)")
    b2 = ax.bar(ann_x + bw/2, eps_c, bw, color=NAVY, label="Non-GAAP Comparable Diluted EPS ($)")
    ax.axvline(1.5, color=DARK_GREY, ls="--", lw=1.1)
    for b, v in zip(b1, eps_g):
        ax.text(b.get_x()+b.get_width()/2, v+0.12, f"${v:.2f}", ha="center", va="bottom", fontsize=8.0, color=BLUE, fontweight="bold")
    for b, v in zip(b2, eps_c):
        ax.text(b.get_x()+b.get_width()/2, v+0.12, f"${v:.2f}", ha="center", va="bottom", fontsize=8.2, color=NAVY, fontweight="bold")
    ax.set_xticks(ann_x); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(0, max(eps_c)*1.18)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold")
    ax.set_title("Figure 10 — GAAP Continuing Ops vs. Non-GAAP Comparable Diluted EPS (FY2024A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_eps_gaap_vs_comparable.png", "Ball FY2025 10-K, Q4 2025/Q3 2026 Form 8-Ks, & Income Statement tab [ASSUMPTION].")
    index_entries.append(("chart_10_eps_gaap_vs_comparable.png", "Financial Performance", "Income Statement tab"))

    # ------------------------------------------------------------------
    # Chart 11: CFO, CapEx & Levered Free Cash Flow + CapEx/D&A Ratio
    # ------------------------------------------------------------------
    cfo = pick_ann(snap["cf"]["CFO"])
    capex = [-x for x in pick_ann(snap["cf"]["CapEx"])]
    fcf = pick_ann(snap["cf"]["LeveredFCF"])
    fig, ax = plt.subplots(figsize=(9, 5.0))
    bw = 0.26
    ax.bar(ann_x - bw, cfo, bw, color=BLUE, label="Cash from Operations (CFO)")
    ax.bar(ann_x, capex, bw, color=ORANGE, label="Capital Expenditures (CapEx)")
    bars_f = ax.bar(ann_x + bw, fcf, bw, color=GREEN, label="Levered Free Cash Flow (CFO − CapEx)")
    ax.axhline(0, color="black", lw=0.8)
    ax.axvline(1.5, color=DARK_GREY, ls="--", lw=1.1)
    for b, v in zip(bars_f, fcf):
        off = 45 if v >= 0 else -105
        ax.text(b.get_x()+b.get_width()/2, v+off, f"${v:,.0f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=GREEN if v>=0 else RED)
    ax.annotate("FY24 CFO/FCF hit by\n~$1B+ Aerospace sale\ncash tax payments", xy=(0+bw, fcf[0]), xytext=(0.4, -440),
                fontsize=7.8, color=RED, arrowprops=dict(arrowstyle="->", color=RED, lw=1.0))
    ax.set_xticks(ann_x); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(-550, max(cfo)*1.16)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 11 — Operating Cash Flow, Disciplined CapEx & Levered FCF Inflection (FY2024A–FY2030E)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.6)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_fcf_and_capex_normalization.png", "Ball FY2025 10-K CF, Q3 2026 10-Q CF, & Cash Flow Statement tab [ASSUMPTION].")
    index_entries.append(("chart_11_fcf_and_capex_normalization.png", "Cash Flow & Capital Intensity", "Cash Flow Statement tab"))

    # ------------------------------------------------------------------
    # Chart 12: Capital Return Flywheel (Buybacks + Dividends & Diluted Shares)
    # ------------------------------------------------------------------
    bb = [-x for x in pick_ann(snap["cf"]["Buybacks"])]
    div = [-x for x in pick_ann(snap["cf"]["Dividends"])]
    shs = pick_ann(snap["is"]["DilutedShares"])
    fig, ax1 = plt.subplots(figsize=(9, 5.0))
    ax1.bar(ann_x, bb, 0.54, color=NAVY, label="Share Repurchases ($M)")
    ax1.bar(ann_x, div, 0.54, bottom=bb, color=LIGHT_BLUE, label="Common Dividends ($M)")
    ax1.axvline(1.5, color=DARK_GREY, ls="--", lw=1.1)
    for x, tot in zip(ann_x, np.array(bb)+np.array(div)):
        ax1.text(x, tot+40, f"${tot:,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(np.array(bb)+np.array(div))*1.18)
    ax1.set_xticks(ann_x); ax1.set_xticklabels(ann_lbls)
    ax1.set_ylabel("Capital Returned to Shareholders ($M)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(ann_x, shs, color=ORANGE, marker="o", lw=2.3, label="Diluted Shares Outstanding (M)")
    for x, s in zip(ann_x, shs):
        ax2.text(x, s+4.5, f"{s:.1f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=ORANGE)
    ax2.set_ylim(180, 340)
    ax2.set_ylabel("Weighted Avg. Diluted Shares (M)", fontweight="bold", color=ORANGE)
    ax1.set_title("Figure 12 — Post-Aerospace Capital Return Flywheel: $9B+ Returns & -27% Share Reduction (FY24A–30E)", fontsize=11.3, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.4)
    save_fig(fig, "chart_12_capital_allocation_flywheel.png", "Ball FY2025 10-K, Q3 2026 10-Q, & Cash Flow / Income Statement tabs [ASSUMPTION].")
    index_entries.append(("chart_12_capital_allocation_flywheel.png", "Capital Allocation", "Cash Flow & IS tabs"))

    # ------------------------------------------------------------------
    # Chart 13: Balance Sheet Deleveraging (Gross Debt, Net Debt & Net Debt/EBITDA)
    # ------------------------------------------------------------------
    bs_lbls = [snap["periods_bs"][i] for i in [0, 1, 2, 3, 4, 5, 6, 7]]
    bx = np.arange(len(bs_lbls))
    gd = [float(x) for x in snap["bs"]["GrossDebt"]]
    nd = [float(x) for x in snap["bs"]["NetDebt"]]
    nd_eb = [float(x) for x in snap["bs"]["NetDebt_EBITDA"]]
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    bw = 0.34
    ax1.bar(bx - bw/2, gd, bw, color=NAVY, label="Total Gross Debt ($M)")
    ax1.bar(bx + bw/2, nd, bw, color=LIGHT_BLUE, label="Net Debt ($M)")
    ax1.axvline(2.5, color=DARK_GREY, ls="--", lw=1.1)
    ax1.set_xticks(bx); ax1.set_xticklabels(bs_lbls, rotation=15, ha="right")
    ax1.set_ylim(0, max(gd)*1.20)
    ax1.set_ylabel("Debt ($M)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(bx, nd_eb, color=RED, marker="D", lw=2.2, label="Net Debt / Adj. EBITDA (x)")
    for x, lev in zip(bx, nd_eb):
        ax2.text(x, lev+0.12, f"{lev:.2f}x", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=RED)
    ax2.axhline(2.75, color=GREEN, ls=":", lw=1.2, label="Mgmt Target Band (~2.5x–3.0x)")
    ax2.set_ylim(0, 4.2)
    ax2.set_ylabel("Net Debt / Adj. EBITDA (x)", fontweight="bold", color=RED)
    ax1.set_title("Figure 13 — Balance Sheet Leverage & Organic Deleveraging Path (FY2024A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.2, ncol=2)
    save_fig(fig, "chart_13_balance_sheet_deleveraging.png", "Ball FY2025 10-K, Q3 2026 10-Q Note 15, & Balance Sheet tab (excl. ASC 842 operating leases) [ASSUMPTION].")
    index_entries.append(("chart_13_balance_sheet_deleveraging.png", "Balance Sheet & Credit", "Balance Sheet tab"))

    # ------------------------------------------------------------------
    # Chart 14: Debt Maturity Schedule (Exact Q3 2026 Form 10-Q Note 15)
    # ------------------------------------------------------------------
    mat_yrs = ["ST / Demand", "2027\n(1.50% EUR)", "2028", "2029\n(6.00% USD)", "2030\n(TLA/Rev/2.875%)", "2031\n(3.125% USD)", "2032\n(4.25% EUR)", "2033\n(5.50% USD)"]
    mat_fixed = [0, 623, 0, 1000, 1300, 850, 963, 750]
    mat_var = [242, 0, 0, 0, 1600, 0, 0, 0]  # $1,500M TLA + $100M Revolver due Nov 2030; $242M ST uncommitted
    mx = np.arange(len(mat_yrs))
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.bar(mx, mat_fixed, 0.56, color=NAVY, label="Fixed-Rate Senior Notes ($M)")
    ax.bar(mx, mat_var, 0.56, bottom=mat_fixed, color=ORANGE, label="Variable-Rate Credit Facilities & ST ($M)")
    for x, tot in zip(mx, np.array(mat_fixed)+np.array(mat_var)):
        if tot > 0:
            ax.text(x, tot+55, f"${tot:,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax.set_xticks(mx); ax.set_xticklabels(mat_yrs, fontsize=8.3)
    ax.set_ylim(0, 3350)
    ax.set_ylabel("Principal Maturing ($M)", fontweight="bold")
    ax.set_title("Figure 14 — Debt Maturity Profile as of September 30, 2026 ($7.33B Principal | $1.84B Undrawn Revolver)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_14_debt_maturity_profile.png", "Ball Corporation Q3 2026 Form 10-Q Note 15 (filed 2026-11-03); excludes $8M finance leases & $(52)M unamortized issuance costs.")
    index_entries.append(("chart_14_debt_maturity_profile.png", "Balance Sheet & Credit", "Q3 2026 10-Q Note 15"))

    # ------------------------------------------------------------------
    # Chart 15: Working Capital Efficiency (DSO / DIO / DPO & Cash Conversion Cycle)
    # ------------------------------------------------------------------
    # Compute exact DSO/DIO/DPO for FY24A-FY30E from BS & IS!
    revs_a = pick_ann(snap["is"]["NetSales"])
    cogs_a = pick_ann(snap["is"]["COGS_exDA"])
    ar_a = [snap["bs"]["Receivables"][i] for i in ann_idx]
    inv_a = [snap["bs"]["Inventories"][i] for i in ann_idx]
    ap_a = [snap["bs"]["AP"][i] for i in ann_idx]
    dso = [ar_a[i]/revs_a[i]*365 for i in range(len(ann_idx))]
    dio = [inv_a[i]/cogs_a[i]*365 for i in range(len(ann_idx))]
    dpo = [ap_a[i]/cogs_a[i]*365 for i in range(len(ann_idx))]
    ccc = [dso[i]+dio[i]-dpo[i] for i in range(len(ann_idx))]
    fig, ax = plt.subplots(figsize=(9, 4.9))
    ax.plot(ann_x, dso, color=NAVY, marker="o", lw=2.0, label="DSO (Net of ~$1.27B Off-B/S Factoring)")
    ax.plot(ann_x, dio, color=BLUE, marker="s", lw=2.0, label="DIO (on COGS excl. D&A)")
    ax.plot(ann_x, dpo, color=GREEN, marker="^", lw=2.0, label="DPO (incl. $253M Supplier Finance)")
    ax.plot(ann_x, ccc, color=RED, marker="D", lw=2.2, ls="--", label="Net Cash Conversion Cycle (Days)")
    ax.axhline(0, color="black", lw=0.8)
    ax.axvline(1.5, color=DARK_GREY, ls="--", lw=1.0)
    for x, c in zip(ann_x, ccc):
        ax.text(x, c - 7.5, f"{c:.1f}d", ha="center", va="top", fontsize=8.3, fontweight="bold", color=RED)
    ax.set_xticks(ann_x); ax.set_xticklabels(ann_lbls)
    ax.set_ylim(-35, 175)
    ax.set_ylabel("Days", fontweight="bold")
    ax.set_title("Figure 15 — Working Capital Cycle (Negative CCC Enabled by Extended DPO & AR Factoring)", fontsize=11.8, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.2, ncol=2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_15_working_capital_and_factoring.png", "Ball FY2025 10-K, Q3 2026 10-Q Notes 7 & 8, & Balance Sheet tab [ASSUMPTION].")
    index_entries.append(("chart_15_working_capital_and_factoring.png", "Working Capital & Factoring", "Balance Sheet & Notes 7-8"))

    # ------------------------------------------------------------------
    # Chart 16: Regional Aluminum Can Consumption Per Capita Runway (TAM Driver)
    # ------------------------------------------------------------------
    regs = ["United States", "Brazil", "Europe (Avg.)", "South America\n(Avg.)", "Middle East /\nNorth Africa", "India"]
    per_cap = [380, 160, 125, 115, 25, 4]
    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    bars = ax.barh(regs[::-1], per_cap[::-1], color=[ORANGE, LIGHT_BLUE, LIGHT_BLUE, BLUE, GREEN, NAVY], height=0.58)
    for b, v in zip(bars, per_cap[::-1]):
        ax.text(v + 6, b.get_y()+b.get_height()/2, f"~{v} cans/capita/yr", va="center", ha="left", fontsize=9, fontweight="bold", color=NAVY)
    ax.set_xlim(0, 465)
    ax.set_xlabel("Estimated Annual Aluminum Beverage Can Consumption Per Capita [ASSUMPTION]", fontweight="bold")
    ax.set_title("Figure 16 — Global Per-Capita Aluminum Can Penetration Runway (Why Baruth & Uttar Pradesh Matter)", fontsize=11.3, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_16_regional_per_capita_tam.png", "Industry benchmarks (Can Manufacturers Institute, Metal Packaging Europe) & Equity Research estimates [ASSUMPTION].")
    index_entries.append(("chart_16_regional_per_capita_tam.png", "Market Opportunity (TAM)", "Industry benchmarks [ASSUMPTION]"))

    # ------------------------------------------------------------------
    # Chart 17: Institutional Ownership Structure (2026 DEF 14A)
    # ------------------------------------------------------------------
    holders = ["The Vanguard Group", "BlackRock, Inc.", "T. Rowe Price Associates", "Parnassus Investments", "All Other Institutional\n& Retail Investors"]
    pcts = [13.37, 8.47, 6.74, 5.18, 66.24]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bars = ax.barh(holders[::-1], pcts[::-1], color=["#BFBFBF", LIGHT_BLUE, BLUE, NAVY, "#153654"], height=0.55)
    for b, v in zip(bars, pcts[::-1]):
        ax.text(v + 0.9, b.get_y()+b.get_height()/2, f"{v:.2f}%", va="center", ha="left", fontsize=9.2, fontweight="bold", color=NAVY)
    ax.set_xlim(0, 78)
    ax.set_xlabel("% of Common Stock Outstanding (as of Dec 31, 2025)", fontweight="bold")
    ax.set_title("Figure 17 — Principal Shareholders (>5% Beneficial Owners — 2026 Proxy Statement)", fontsize=12.0, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_17_institutional_ownership.png", "Ball Corporation 2026 Definitive Proxy Statement (DEF 14A, filed 2026-03-17; Schedule 13G filings as of Dec 31, 2025).")
    index_entries.append(("chart_17_institutional_ownership.png", "Governance & Ownership", "2026 DEF 14A"))

    # ------------------------------------------------------------------
    # Chart 18: Bear / Base / Bull Scenario Comparison (Implied Price & Prob.-Weighted EV)
    # ------------------------------------------------------------------
    sc_list = snap["val_summary"]["Scenarios"]
    sc_names = ["Bear Case\n(25% Prob.)", "Base Case\n(55% Prob.)", "Bull Case\n(20% Prob.)", "Prob.-Weighted\nExpected Value"]
    sc_px = [sc_list[0]["price"], sc_list[1]["price"], sc_list[2]["price"], sc_list[3]["price"]]
    sc_cols = [RED, NAVY, GREEN, BLUE]
    fig, ax = plt.subplots(figsize=(8.8, 4.9))
    bars = ax.bar(sc_names, sc_px, width=0.52, color=sc_cols, alpha=0.90)
    ax.axhline(67.05, color=DARK_GREY, ls="--", lw=1.6, label="Current Price: $67.05 (2026-11-27)")
    ax.axhline(73.50, color=ORANGE, ls=":", lw=1.8, label="12M Rounded Target: $73.50 (Hold)")
    for b, v in zip(bars, sc_px):
        ret = (v / 67.05 - 1) * 100
        ax.text(b.get_x()+b.get_width()/2, v+2.2, f"${v:.2f}\n({ret:+.1f}%)", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=DARK_GREY)
    ax.set_ylim(0, 118)
    ax.set_ylabel("Implied Share Price ($)", fontweight="bold")
    ax.set_title("Figure 18 — Bear / Base / Bull Scenario Valuation & Probability-Weighted Cross-Check", fontsize=12.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_18_bear_base_bull_scenarios.png", "BALL Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    index_entries.append(("chart_18_bear_base_bull_scenarios.png", "Scenario Analysis", "Scenarios & Valuation Summary tabs"))

    # ------------------------------------------------------------------
    # Chart 28 (CORE ⭐): DCF Sensitivity 5x5 Heatmap (WACC x Terminal g)
    # ------------------------------------------------------------------
    w_vals = [w * 100 for w in snap["dcf"]["Sens_Perp_WACC"]]
    g_vals = [g * 100 for g in snap["dcf"]["Sens_Perp_G"]]
    mat = np.array(snap["dcf"]["Sens_Perp_Grid"], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df_hm,
        annot=True,
        fmt=".2f",  # float-safe dollar price!
        cmap="RdYlGn",
        center=67.05,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8,
        linecolor="white",
        annot_kws={"size": 10, "weight": "bold"},
        ax=ax,
    )
    # Highlight Base center cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("WACC (%)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 28 — DCF Perpetuity Growth Sensitivity Matrix (USD/share | Base Center: USD 80.21)", fontsize=12.0, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "BALL Financial Model (DCF tab live SUMPRODUCT grid, strict EOY discounting; Current Price $67.05) [ASSUMPTION].")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (Core ⭐)", "DCF tab live 5x5 grid"))

    # ------------------------------------------------------------------
    # Chart 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # ------------------------------------------------------------------
    d = snap["dcf"]; w = snap["wacc"]
    labels_wf = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (EOY)", "Implied\nEV", "Less:\nGross Debt", "Less:\nNCI", "Plus:\nCash", "Plus: Eq.\nAffiliates", "Implied\nEquity Val."]
    vals_wf = [d["PV_UFCF"], d["PV_TV_Perp"], d["EV_Perp"], -w["GrossDebt"], -w["NCI"], w["Cash"], w["EqAffiliates"], d["EqVal_Perp"]]
    bottoms = [0, d["PV_UFCF"], 0, d["EV_Perp"]-w["GrossDebt"], d["EV_Perp"]-w["GrossDebt"]-w["NCI"],
               d["EV_Perp"]-w["GrossDebt"]-w["NCI"], d["EV_Perp"]-w["GrossDebt"]-w["NCI"]+w["Cash"], 0]
    heights = [d["PV_UFCF"], d["PV_TV_Perp"], d["EV_Perp"], w["GrossDebt"], w["NCI"], w["Cash"], w["EqAffiliates"], d["EqVal_Perp"]]
    wf_cols = [BLUE, LIGHT_BLUE, NAVY, RED, RED, GREEN, GREEN, "#153654"]
    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    wx = np.arange(len(labels_wf))
    ax.bar(wx, heights, bottom=bottoms, width=0.58, color=wf_cols, alpha=0.90)
    for x, b, h, raw_v in zip(wx, bottoms, heights, vals_wf):
        top = b + h
        sign = "" if raw_v >= 0 else "-"
        ax.text(x, top + 450, f"{sign}${abs(raw_v):,.0f}M", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_GREY)
    ax.set_xticks(wx); ax.set_xticklabels(labels_wf, fontsize=8.5)
    ax.set_ylim(0, d["EV_Perp"]*1.16)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_title("Figure 29 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($21,041M = $80.21/sh)", fontsize=11.8, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "BALL Financial Model (DCF & WACC tabs) & Q3 2026 Form 10-Q Balance Sheet / Note 13 [ASSUMPTION].")
    index_entries.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF & WACC tabs"))

    # ------------------------------------------------------------------
    # Chart 30: Global Rigid Packaging Comps — EV/EBITDA vs. EBITDA Margin Scatter
    # ------------------------------------------------------------------
    tkrs, eb_mgns, ev_ebs = [], [], []
    for r in range(5, 15):
        tkrs.append(ws_comp.cell(r, 2).value)
        eb_mgns.append(float(ws_comp.cell(r, 11).value) * 100)
        ev_ebs.append(float(ws_comp.cell(r, 13).value))
    ball_mgn = float(ws_comp.cell(22, 11).value) * 100
    ball_mult = float(ws_comp.cell(22, 13).value)
    med_mult = float(ws_comp.cell(18, 13).value)

    fig, ax = plt.subplots(figsize=(9, 5.0))
    ax.scatter(eb_mgns, ev_ebs, s=85, color=BLUE, alpha=0.85, edgecolors=NAVY, lw=1.0, label="Global Rigid Packaging Peers (n=10)")
    ax.scatter([ball_mgn], [ball_mult], s=180, color=RED, marker="*", zorder=6, label=f"BALL Current ({ball_mult:.2f}x LTM, {ball_mgn:.1f}% Mgn)")
    ax.axhline(med_mult, color=GREY, ls="--", lw=1.2, label=f"10-Peer Median: {med_mult:.2f}x")
    ax.axhline(9.75, color=GREEN, ls=":", lw=1.5, label="Applied Target Multiple: 9.75x FY27E")
    for t, xm, ym in zip(tkrs, eb_mgns, ev_ebs):
        dy = 0.22 if t not in ("SLGN", "AMBP") else -0.35
        ax.text(xm + 0.15, ym + dy, f"{t} ({ym:.1f}x)", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.text(ball_mgn + 0.2, ball_mult + 0.22, f"BALL ({ball_mult:.2f}x)", fontsize=9.2, fontweight="bold", color=RED)
    # Linear trendline across peers
    z = np.polyfit(eb_mgns, ev_ebs, 1)
    xs = np.linspace(min(eb_mgns)-0.5, max(eb_mgns)+0.5, 50)
    ax.plot(xs, np.poly1d(z)(xs), color=LIGHT_BLUE, ls="-.", lw=1.1, alpha=0.7, label="Peer Regression Line")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold")
    ax.set_ylabel("LTM EV / EBITDA (x)", fontweight="bold")
    ax.set_ylim(5.5, 13.8)
    ax.set_title("Figure 30 — Global Rigid Packaging Comps: LTM EV/EBITDA vs. EBITDA Margin (BALL Trades +3.0x Above Median)", fontsize=11.0, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.88, fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_30_peer_multiples_comparison.png", "Yahoo Finance (yfinance) live close 2026-11-27 & Comparable Companies tab (SEE excluded — delisted).")
    index_entries.append(("chart_30_peer_multiples_comparison.png", "Valuation Analysis", "Comparable Companies tab"))

    # ------------------------------------------------------------------
    # Chart 32 (CORE ⭐): Valuation Football Field (Horizontal Range Chart)
    # ------------------------------------------------------------------
    ff = snap["val_summary"]["FootballField"]
    methods = [
        "DCF — Perpetuity Growth\n(50% Wt | WACC 8.24%, g 2.5%)",
        "DCF — Exit Multiple\n(25% Wt | 10.0x FY30E EBITDA)",
        "Rigid Packaging Comps\n(25% Wt | 9.0x–10.5x FY27E)",
        "Blended 12M Valuation\n(50% / 25% / 25% Weighted)",
        "Cross-Check: Fwd P/E\n(0% Wt | 13.5x–16.5x FY27E)",
        "52-Week Trading Range\n(Reference Only | 0% Wt)",
    ]
    lows = [x["low"] for x in ff]
    bases = [x["base"] for x in ff]
    highs = [x["high"] for x in ff]
    bar_cols = [NAVY, BLUE, LIGHT_BLUE, GREEN, ORANGE, "#A5A5A5"]

    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y_pos = np.arange(len(methods))[::-1]
    for i, (yp, lo, ba, hi, col) in enumerate(zip(y_pos, lows, bases, highs, bar_cols)):
        ax.barh(yp, hi - lo, left=lo, height=0.52, color=col, alpha=0.85, edgecolor="white")
        ax.scatter([ba], [yp], color="white", edgecolor="black", s=55, zorder=5)
        ax.text(lo - 1.0, yp, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK_GREY)
        ax.text(hi + 1.0, yp, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK_GREY)

    ax.axvline(67.05, color=RED, ls="--", lw=1.8, label="Current Price: $67.05 (2026-11-27)")
    ax.axvline(73.50, color="black", ls="-", lw=1.9, label="12M Target Price: $73.50 (+9.6% | Hold)")
    ax.set_xlim(36, 114)
    ax.set_yticks(y_pos); ax.set_yticklabels(methods, fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Share Price ($)", fontweight="bold")
    ax.set_title("Figure 32 — Ball Corporation (NYSE: BALL) Valuation Football Field Summary", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.8)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, ls="--")
    save_fig(fig, "chart_32_valuation_football_field.png", "BALL Financial Model (Valuation Summary tab) & yfinance close 2026-11-27 [ASSUMPTION].")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Analysis (Core ⭐)", "Valuation Summary tab"))

    # Verify all generated PNGs via Pillow
    lines = [
        "BALL CORPORATION (NYSE: BALL) — INSTITUTIONAL CHART INDEX",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI",
        "========================================================================",
        f"Total Charts Generated: {len(index_entries)} (includes all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "",
    ]
    for idx, (fname, sec, src) in enumerate(index_entries, 1):
        fpath = OUT_DIR / fname
        with Image.open(fpath) as im:
            w_px, h_px = im.size
        sz_kb = fpath.stat().st_size / 1024.0
        lines.append(f"{idx:2d}. {fname:46s} | {sec:32s} | {w_px}x{h_px}px ({sz_kb:.0f} KB) | Source: {src}")

    lines += [
        "",
        "Omitted Optional Catalog Charts (Per No-Fabrication Rule):",
        "- Customer acquisition / SaaS cohort retention / ARR / Rule of 40 charts: Not applicable to industrial aluminum packaging manufacturing.",
        "- Historical valuation multiples (10Y NTM EV/EBITDA series): Omitted due to structural Feb 2024 Ball Aerospace divestiture distorting pre-2024 historical consolidated multiples.",
        "- Precedent M&A transactions multiples chart: Omitted (0% valuation weight; no active M&A takeover catalyst for $24.2B EV Ball Corporation).",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {len(index_entries)} verified 300-DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
