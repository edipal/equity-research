#!/usr/bin/env python3
"""
FedEx Corporation (NYSE: FDX) — Task 4 Institutional Chart Generator (22 Charts @ 300 DPI)
Reads verified cached values directly from FDX_Financial_Model_2026-11-30.xlsx (data_only=True)
and live Yahoo Finance market history CSVs/JSON.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path(__file__).resolve().parents[4]
FDX_DIR = REPO_ROOT / "research" / "companies" / "FDX"
MODEL_PATH = FDX_DIR / "models" / "FDX_Financial_Model_2026-11-30.xlsx"
DATA_DIR = FDX_DIR / "data"
CHART_DIR = FDX_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2B8A78"
ORANGE = "#D96B27"
RED = "#C00000"
GREY = "#7F7F7F"
LGREY = "#D9D9D9"
PURPLE = "#4D148C"

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
})


def style_ax(ax, title: str, ylabel: str = "", xlabel: str = ""):
    # Strip redundant "Figure X - " inside PNG since DOCX provides sequential figure captions
    import re as _re
    clean_title = _re.sub(r"^Figure\s+\d+\s*[-–—]\s*", "", title)
    ax.set_title(clean_title, fontsize=12.0, fontweight="bold", color=NAVY, pad=10, loc="left")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=10, fontweight="bold", color="#222222")
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=10, fontweight="bold", color="#222222")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.tick_params(labelsize=9)


def save_chart(fig, fname: str, source_text: str) -> Path:
    # Escape $ so Matplotlib mathtext never turns pairs of $ into italic math
    safe_src = source_text.replace("$", r"\$")
    fig.text(0.015, 0.01, f"Source: {safe_src}", fontsize=7.8, style="italic", color="#595959")
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    out = CHART_DIR / fname
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    periods = [ws_is.cell(5, c).value for c in range(3, 14)]  # FY22A..FY31E (11 cols)
    short_p = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "CY26PF", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]

    def row_vals(ws, r, c1=3, c2=13):
        return [float(ws.cell(r, c).value or 0.0) for c in range(c1, c2 + 1)]

    rev_total = row_vals(ws_is, 6)
    rev_growth = [None] + [float(ws_is.cell(7, c).value or 0.0) * 100 for c in range(4, 14)]
    ebit = row_vals(ws_is, 17)
    ebit_m = [v * 100 for v in row_vals(ws_is, 18)]
    ebitda = row_vals(ws_is, 19)
    ebitda_m = [v * 100 for v in row_vals(ws_is, 20)]
    eps = row_vals(ws_is, 33)
    shares = row_vals(ws_is, 32)
    cfo = row_vals(ws_cf, 14)
    capex = [-v for v in row_vals(ws_cf, 17)]
    fcf = row_vals(ws_cf, 20)
    capex_pct = [c / r * 100 for c, r in zip(capex, rev_total)]

    spot_px = float(ws_val["C7"].value)
    tgt_px = float(ws_val["C9"].value)

    index_entries = []

    # -------------------------------------------------------------------------
    # CHART 01: 24M Stock Price Performance (FDX vs S&P 500 & UPS)
    # -------------------------------------------------------------------------
    df_fdx = pd.read_csv(DATA_DIR / "hist_FDX_5y.csv")
    df_spx = pd.read_csv(DATA_DIR / "hist_GSPC_5y.csv")
    df_ups = pd.read_csv(DATA_DIR / "hist_UPS_5y.csv")
    for df in (df_fdx, df_spx, df_ups):
        df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_localize(None)
        df.sort_values("Date", inplace=True)
    cutoff = df_fdx["Date"].max() - pd.Timedelta(days=730)
    df_fdx2 = df_fdx[df_fdx["Date"] >= cutoff].copy()
    df_spx2 = df_spx[df_spx["Date"] >= cutoff].copy()
    df_ups2 = df_ups[df_ups["Date"] >= cutoff].copy()

    # Rebase S&P 500 and UPS to FDX starting price for crisp relative comparison on primary axis
    base_fdx = df_fdx2["Close"].iloc[0]
    df_spx2["Rebased"] = df_spx2["Close"] / df_spx2["Close"].iloc[0] * base_fdx
    df_ups2["Rebased"] = df_ups2["Close"] / df_ups2["Close"].iloc[0] * base_fdx

    fig, ax = plt.subplots(figsize=(9.2, 4.6))
    ax.plot(df_fdx2["Date"], df_fdx2["Close"], color=NAVY, linewidth=2.3, label=f"FedEx (FDX): ${spot_px:.2f}")
    ax.plot(df_spx2["Date"], df_spx2["Rebased"], color=GREY, linewidth=1.5, linestyle="--", label="S&P 500 (Rebased to FDX)")
    ax.plot(df_ups2["Date"], df_ups2["Rebased"], color=ORANGE, linewidth=1.4, linestyle=":", label="UPS (Rebased to FDX)")
    ax.axhline(tgt_px, color=TEAL, linestyle="-.", linewidth=1.5, label=f"12M Price Target: ${tgt_px:.0f} (Hold, +11.1%)")
    ax.axvline(pd.Timestamp("2026-06-01"), color=PURPLE, linestyle="--", linewidth=1.1, alpha=0.8)
    ax.text(pd.Timestamp("2026-05-20"), ax.get_ylim()[0] + (ax.get_ylim()[1] - ax.get_ylim()[0]) * 0.12,
            "Jun 1, 2026:\nFDXF Spin-Off", fontsize=8.2, color=PURPLE, fontweight="bold", ha="right",
            bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor=PURPLE, alpha=0.85, linewidth=0.6))
    style_ax(ax, "Figure 1 - FedEx (FDX) 24-Month Share Price vs. S&P 500 & UPS", "Share Price ($ / Rebased)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
    save_chart(fig, "chart_01_stock_price_performance.png",
               "Yahoo Finance daily closing prices through 2026-11-30; internal draft 12M target ($351.00).")
    index_entries.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "Yahoo Finance (2026-11-30) & Valuation Summary"))

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth (FY22A - FY31E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(short_p))
    bar_colors = [NAVY]*5 + [PURPLE] + [BLUE]*5
    bars = ax1.bar(x, [v / 1000 for v in rev_total], width=0.58, color=bar_colors, alpha=0.9)
    for b, v in zip(bars, rev_total):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 1.3, f"${v/1000:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax1.axvline(4.5, color="#444444", linestyle="--", linewidth=1.1)
    ax1.text(4.65, 118, "Post-Spin Continuing Ops →", fontsize=8.5, color=PURPLE, fontweight="bold")
    style_ax(ax1, "Figure 2 - Revenue Trajectory & YoY Growth (FY22A–FY31E)", "Total Revenue ($B)")
    ax1.set_xticks(x); ax1.set_xticklabels(short_p, rotation=25, ha="right")
    ax1.set_ylim(0, 128)
    ax2 = ax1.twinx()
    valid_x = [i for i, g in enumerate(rev_growth) if g is not None]
    valid_g = [g for g in rev_growth if g is not None]
    ax2.plot(valid_x, valid_g, color=ORANGE, marker="o", linewidth=2.0, markersize=5, label="YoY Growth (%)")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(-10, 20)
    ax2.spines["top"].set_visible(False)
    save_chart(fig, "chart_02_revenue_and_growth.png",
               "FedEx FY24 & FY26 10-Ks (FY22A-FY26A consolidated); Q3 CY26 10-Q & Base Case model [ASSUMPTION] (CY26PF-FY31E ex-Freight).")
    index_entries.append(("chart_02_revenue_and_growth.png", "Financial Performance", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Segment — Stacked Area
    # -------------------------------------------------------------------------
    seg_us = [v / 1000 for v in row_vals(ws_rev, 6)]
    seg_intl = [v / 1000 for v in row_vals(ws_rev, 7)]
    seg_leg = [v / 1000 for v in row_vals(ws_rev, 8)]
    seg_frt = [v / 1000 for v in row_vals(ws_rev, 10)]
    seg_oth = [v / 1000 for v in row_vals(ws_rev, 11)]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    # For clean stacked visualization across the June 2026 segment realignment, plot stacked bar-area hybrid using stacked bar for crisp perimeter break + area continuity
    ax.stackplot(
        x, seg_leg, seg_us, seg_intl, seg_frt, seg_oth,
        labels=[
            "Legacy Federal Express (FY22A-FY26A)",
            "Express U.S. Domestic (Post-Spin)",
            "Express International (Post-Spin)",
            "FedEx Freight (Spun Off Jun 1, 2026)",
            "Corporate, Other & Eliminations",
        ],
        colors=[NAVY, BLUE, TEAL, ORANGE, LGREY],
        alpha=0.88,
    )
    ax.axvline(4.5, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(4.65, 107, "Jun 1, 2026 Spin-Off &\n2-Segment Realignment →", fontsize=8.5, fontweight="bold", color="#333333")
    style_ax(ax, "Figure 3 - Revenue by Reportable Segment (FY22A–FY31E, $B)", "Revenue ($B)")
    ax.set_xticks(x); ax.set_xticklabels(short_p, rotation=25, ha="right")
    ax.set_ylim(0, 122)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.2)
    save_chart(fig, "chart_03_revenue_by_product_stacked_area.png",
               "FedEx FY24 & FY26 10-K Note 13, Q3 CY26 10-Q Note 9, Base Case Revenue Model [ASSUMPTION].")
    index_entries.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (Core Priority)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography — Stacked Bar
    # -------------------------------------------------------------------------
    geo_us = [v / 1000 for v in row_vals(ws_rev, 24)]
    geo_intl = [v / 1000 for v in row_vals(ws_rev, 25)]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    ax.bar(x, geo_us, width=0.58, label="United States", color=NAVY)
    ax.bar(x, geo_intl, width=0.58, bottom=geo_us, label="International", color=SKY)
    for i in range(len(short_p)):
        tot = geo_us[i] + geo_intl[i]
        us_pct = geo_us[i] / tot * 100
        ax.text(x[i], geo_us[i] / 2, f"{us_pct:.0f}%", ha="center", va="center", color="white", fontsize=8, fontweight="bold")
        ax.text(x[i], geo_us[i] + geo_intl[i] / 2, f"{100-us_pct:.0f}%", ha="center", va="center", color="#111111", fontsize=8, fontweight="bold")
        ax.text(x[i], tot + 1.4, f"${tot:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.axvline(4.5, color="#333333", linestyle="--", linewidth=1.1)
    style_ax(ax, "Figure 4 - Revenue by Geography: U.S. vs. International (FY22A–FY31E)", "Revenue ($B)")
    ax.set_xticks(x); ax.set_xticklabels(short_p, rotation=25, ha="right")
    ax.set_ylim(0, 126)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png",
               "FedEx FY24 & FY26 10-K Note 13 Geographic Information; post-spin Base Case Revenue Model [ASSUMPTION].")
    index_entries.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (Core Priority)", "Revenue Model tab"))

    # -------------------------------------------------------------------------
    # CHART 05: Q3 CY2026 Post-Spin Disaggregated Service Mix (Exact 10-Q Note 9!)
    # -------------------------------------------------------------------------
    svc_labels = [
        "U.S. Ground\n($9,545M | +9.1%)",
        "U.S. Priority\n($3,142M | +11.2%)",
        "Intl Priority Pkg\n($2,677M | +15.1%)",
        "Intl Economy Pkg\n($1,680M | +19.7%)",
        "Intl Air Freight\n($1,442M | +28.1%)",
        "U.S. Deferred\n($1,406M | +8.0%)",
        "Intl Domestic\n($1,156M | -0.9%)",
        "Other & Corp/Elim\n($1,807M | +18.3%)",
    ]
    svc_vals = [9545, 3142, 2677, 1680, 1442, 1406, 1156, 366 + 251 + 510 + 680]
    svc_yoy = [9.1, 11.2, 15.1, 19.7, 28.1, 8.0, -0.9, 18.3]
    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    y_pos = np.arange(len(svc_labels))
    bar_c = [NAVY, NAVY, TEAL, TEAL, PURPLE, BLUE, GREY, LGREY]
    bars = ax.barh(y_pos, svc_vals, color=bar_c, height=0.62)
    for b, v in zip(bars, svc_vals):
        ax.text(v + 120, b.get_y() + b.get_height()/2, f"${v:,.0f}M ({v/22855*100:.1f}%)", va="center", fontsize=8.5, fontweight="bold")
    ax.invert_yaxis()
    ax.set_yticks(y_pos); ax.set_yticklabels(svc_labels, fontsize=8.5)
    ax.set_xlim(0, 12200)
    style_ax(ax, "Figure 5 - Q3 CY2026 Post-Spin Disaggregated Service Revenue ($22,855M Total, +11.9% YoY)", xlabel="Q3 CY2026 Revenue ($M)")
    save_chart(fig, "chart_05_post_spin_service_mix.png",
               "FedEx Q3 CY2026 Form 10-Q Note 9 (three months ended September 30, 2026 vs. September 30, 2025).")
    index_entries.append(("chart_05_post_spin_service_mix.png", "Company 101 — Products & Services", "Q3 CY2026 Form 10-Q Note 9"))

    # -------------------------------------------------------------------------
    # CHART 06: 2022–2029 Transformation & Portfolio Simplification Timeline
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.5, 4.3))
    events = [
        (2022.4, "Jun 2022\nRaj Subramaniam CEO;\nDRIVE ($4B) Launch", 1),
        (2024.4, "Jun–Sep 2024\nOne FedEx Merger;\nUSPS Contract Exit", -1),
        (2026.1, "Feb 2026\nInvestor Day 2029 Targets;\nInPost Deal Announced", 1),
        (2026.42, "Jun 1, 2026\nFDXF 80.1% Spin-Off;\nDec 31 FYE; ALPA CBA", -1),
        (2026.75, "Sep–Nov 2026\nInPost 37% ($2.5B);\nSupply Chain Sale ($1.4B);\nCFO Jamere Jackson", 1),
        (2027.8, "CY2027E\n$2.0B Network 2.0;\n19.9% FDXF Monetization", -1),
        (2029.0, "CY2029 Targets\n~$98B+ Rev | ~8% EBIT\n~4% CapEx | ~$6B FCF", 1),
    ]
    ax.axhline(0, color=NAVY, linewidth=2.5)
    for yr, txt, side in events:
        ax.plot([yr, yr], [0, side * 0.72], color=BLUE, linewidth=1.3)
        ax.scatter([yr], [0], s=80, color=ORANGE if yr >= 2026.0 else NAVY, zorder=5)
        va = "bottom" if side > 0 else "top"
        ax.text(yr, side * 0.78, txt, ha="center", va=va, fontsize=7.8, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#F4F7FB", edgecolor=NAVY, linewidth=0.7))
    ax.set_xlim(2021.7, 2029.8)
    ax.set_ylim(-1.85, 1.95)
    ax.axis("off")
    ax.set_title("Figure 6 - FedEx Multi-Year Transformation & Portfolio Simplification Roadmap (2022–2029)",
                 fontsize=12.5, fontweight="bold", color=NAVY, loc="left", pad=8)
    save_chart(fig, "chart_06_transformation_milestones.png",
               "FedEx SEC Form 10-K/10-Q/8-K filings (2022–2026) and Feb 12, 2026 Investor Day presentation.")
    index_entries.append(("chart_06_transformation_milestones.png", "Company 101 — History & Strategy", "SEC Filings & 2026 Investor Day"))

    # -------------------------------------------------------------------------
    # CHART 07: EBIT & EBITDA Margin Expansion vs. 2029 Investor Day Target
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    ax.plot(x, ebitda_m, color=NAVY, marker="s", linewidth=2.3, markersize=6, label="GAAP EBITDA Margin (%)")
    ax.plot(x, ebit_m, color=TEAL, marker="o", linewidth=2.3, markersize=6, label="GAAP Operating (EBIT) Margin (%)")
    ax.axhline(8.0, color=ORANGE, linestyle="--", linewidth=1.4, label="2029 Investor Day Target EBIT Margin (~8.0%)")
    for i in range(len(short_p)):
        ax.text(x[i], ebitda_m[i] + 0.45, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
        ax.text(x[i], ebit_m[i] - 0.85, f"{ebit_m[i]:.1f}%", ha="center", fontsize=7.8, color=TEAL, fontweight="bold")
    ax.axvline(4.5, color="#555555", linestyle="--", linewidth=1.0)
    style_ax(ax, "Figure 7 - GAAP Operating (EBIT) & EBITDA Margin Expansion Trajectory (FY22A–FY31E)", "Margin (% of Revenue)")
    ax.set_xticks(x); ax.set_xticklabels(short_p, rotation=25, ha="right")
    ax.set_ylim(3.5, 14.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_chart(fig, "chart_07_operating_margin_bridge.png",
               "FedEx Form 10-Ks (FY22A-FY26A), Base Case Income Statement [ASSUMPTION], Feb 2026 Investor Day target.")
    index_entries.append(("chart_07_operating_margin_bridge.png", "Financial Performance", "Income Statement tab & Investor Day"))

    # -------------------------------------------------------------------------
    # CHART 08: Express U.S. Domestic vs. Express International Margin Path
    # -------------------------------------------------------------------------
    cats = ["CY2024A\n(GAAP)", "CY2025A\n(GAAP)", "9M CY2026A\n(GAAP)", "Q3 CY2026A\n(Non-GAAP Adj)", "CY2029 Target\n(Investor Day)"]
    us_m = [3365/51508*100, 4421/54401*100, 3205/43190*100, 6.6, 10.0]
    intl_m = [544/24835*100, 572/25337*100, 447/21371*100, 3.9, 8.0]
    fig, ax = plt.subplots(figsize=(8.8, 4.7))
    xc = np.arange(len(cats)); w = 0.35
    b1 = ax.bar(xc - w/2, us_m, width=w, color=NAVY, label="Express U.S. Domestic Margin (%)")
    b2 = ax.bar(xc + w/2, intl_m, width=w, color=TEAL, label="Express International Margin (%)")
    for bars in (b1, b2):
        for b in bars:
            ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.2, f"{b.get_height():.1f}%", ha="center", fontsize=8.5, fontweight="bold")
    style_ax(ax, "Figure 8 - Post-Spin Segment Margin Inflection vs. CY2029 Investor Day Targets", "Operating Margin (%)")
    ax.set_xticks(xc); ax.set_xticklabels(cats, fontsize=8.8)
    ax.set_ylim(0, 12.0)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    save_chart(fig, "chart_08_segment_margin_comparison.png",
               "FedEx Form 8-K EX-99.1 (2026-07-21), Q3 CY2026 Earnings Release (2026-10-28), Feb 12, 2026 Investor Day.")
    index_entries.append(("chart_08_segment_margin_comparison.png", "Financial Performance", "Recast 8-K & Q3 CY26 Earnings Release"))

    # -------------------------------------------------------------------------
    # CHART 09: Operating Expense Structure (% of Revenue)
    # -------------------------------------------------------------------------
    sal_p = [ws_is.cell(8, c).value / ws_is.cell(6, c).value * 100 for c in range(3, 14)]
    pt_p = [ws_is.cell(9, c).value / ws_is.cell(6, c).value * 100 for c in range(3, 14)]
    fuel_p = [ws_is.cell(12, c).value / ws_is.cell(6, c).value * 100 for c in range(3, 14)]
    rent_da_p = [(ws_is.cell(10, c).value + ws_is.cell(11, c).value) / ws_is.cell(6, c).value * 100 for c in range(3, 14)]
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    ax.plot(x, sal_p, marker="o", linewidth=2.2, color=NAVY, label="Salaries & Employee Benefits (% Rev)")
    ax.plot(x, pt_p, marker="s", linewidth=2.0, color=BLUE, label="Purchased Transportation (% Rev)")
    ax.plot(x, rent_da_p, marker="^", linewidth=1.8, color=TEAL, label="Rentals + D&A (% Rev)")
    ax.plot(x, fuel_p, marker="d", linewidth=1.8, color=ORANGE, label="Fuel (% Rev)")
    ax.axvline(4.5, color="#555555", linestyle="--", linewidth=1.0)
    style_ax(ax, "Figure 9 - Structural Operating Cost Ratios (% of Revenue, FY22A–FY31E)", "% of Revenue")
    ax.set_xticks(x); ax.set_xticklabels(short_p, rotation=25, ha="right")
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylim(0, 42)
    ax.legend(loc="center right", frameon=True, facecolor="white", fontsize=8.3)
    save_chart(fig, "chart_09_cost_structure_evolution.png",
               "FedEx Form 10-Ks (FY22A-FY26A) and Base Case Income Statement [ASSUMPTION] showing Network 2.0 labor leverage.")
    index_entries.append(("chart_09_cost_structure_evolution.png", "Financial Analysis — Cost Drivers", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 10: CapEx Intensity Collapse ($B & % of Revenue)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.7))
    bars = ax1.bar(x, [v / 1000 for v in capex], width=0.56, color=[NAVY]*5 + [PURPLE] + [TEAL]*5, alpha=0.88)
    for b, v in zip(bars, capex):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 0.12, f"${v/1000:.2f}B", ha="center", fontsize=7.8, fontweight="bold")
    style_ax(ax1, "Figure 10 - Structural Capital Intensity Collapse (CapEx $B & % of Revenue)", "Capital Expenditures ($B)")
    ax1.set_xticks(x); ax1.set_xticklabels(short_p, rotation=25, ha="right")
    ax1.set_ylim(0, 8.2)
    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=ORANGE, marker="o", linewidth=2.3, label="CapEx % of Revenue")
    ax2.axhline(4.0, color=RED, linestyle=":", linewidth=1.3, label="2029 Investor Day Target (~4.0%)")
    for i, cp in enumerate(capex_pct):
        ax2.text(x[i], cp + 0.3, f"{cp:.1f}%", ha="center", fontsize=7.8, color=ORANGE, fontweight="bold")
    ax2.set_ylabel("CapEx % of Revenue", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 9.5)
    ax2.spines["top"].set_visible(False)
    ax2.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
    save_chart(fig, "chart_10_capex_intensity_collapse.png",
               "FedEx FY24 & FY26 10-Ks, CY26E CapEx guidance ($3.9B), Base Case model [ASSUMPTION].")
    index_entries.append(("chart_10_capex_intensity_collapse.png", "Financial Analysis — Cash Flow", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 11: Operating Cash Flow, CapEx & Levered Free Cash Flow Inflection
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    w = 0.34
    ax.bar(x - w/2, [v / 1000 for v in cfo], width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax.bar(x + w/2, [v / 1000 for v in fcf], width=w, color=TEAL, label="Levered Free Cash Flow (CFO - CapEx)")
    ax.plot(x, [v / 1000 for v in capex], color=ORANGE, marker="s", linewidth=2.0, label="Capital Expenditures")
    ax.axhline(6.0, color=PURPLE, linestyle="--", linewidth=1.2, label="2029 Target Adj. FCF (~$6.0B)")
    for i, fv in enumerate(fcf):
        ax.text(x[i] + w/2, fv / 1000 + 0.2, f"${fv/1000:.1f}B", ha="center", fontsize=7.5, color=TEAL, fontweight="bold")
    style_ax(ax, "Figure 11 - Cash Flow Conversion & Levered FCF Inflection (FY22A–FY31E)", "USD Billions ($B)")
    ax.set_xticks(x); ax.set_xticklabels(short_p, rotation=25, ha="right")
    ax.set_ylim(0, 14.0)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
    save_chart(fig, "chart_11_fcf_and_conversion.png",
               "FedEx Form 10-Ks (FY22A-FY26A) and Base Case Cash Flow Statement [ASSUMPTION].")
    index_entries.append(("chart_11_fcf_and_conversion.png", "Financial Analysis — Cash Flow", "Cash Flow Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 12: Diluted EPS Growth & Share Count Reduction
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(9.2, 4.7))
    bars = ax1.bar(x, eps, width=0.56, color=[NAVY]*5 + [PURPLE] + [BLUE]*5, alpha=0.9)
    for b, v in zip(bars, eps):
        ax1.text(b.get_x() + b.get_width()/2, v + 0.7, f"${v:.2f}", ha="center", fontsize=7.8, fontweight="bold")
    style_ax(ax1, "Figure 12 - Diluted EPS Compounding & Share Count Reduction (FY22A–FY31E)", "Diluted EPS ($)")
    ax1.set_xticks(x); ax1.set_xticklabels(short_p, rotation=25, ha="right")
    ax1.set_ylim(0, 44)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2 = ax1.twinx()
    ax2.plot(x, shares, color=RED, marker="o", linewidth=2.1, label="Diluted Shares (M)")
    ax2.set_ylabel("Weighted-Average Diluted Shares (M)", fontsize=10, fontweight="bold", color=RED)
    ax2.set_ylim(160, 290)
    ax2.spines["top"].set_visible(False)
    ax2.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    save_chart(fig, "chart_12_eps_and_buyback_accretion.png",
               "FedEx Form 10-Ks (FY22A-FY26A GAAP EPS) and Base Case Income Statement [ASSUMPTION] ($3.5B-$4.0B/yr buybacks).")
    index_entries.append(("chart_12_eps_and_buyback_accretion.png", "Financial Analysis — Earnings", "Income Statement tab"))

    # -------------------------------------------------------------------------
    # CHART 13: Post-Spin Liquidity & Pro Forma Unrestricted Cash Bridge (Sep 30, 2026)
    # -------------------------------------------------------------------------
    wf_labels = ["Reported Cash\n(Sep 30, 2026)", "Less: IEEPA\nCustomer Refunds", "Plus: Supply Chain\nSale (Oct 1)", "Pro Forma\nUnrestricted Cash", "Plus: 19.9% FDXF\nStake (12M Sale)", "Total PF Cash &\nST Investments"]
    wf_vals = [7961, -2700, 1400, 6661, 3254, 9915]
    bottoms = [0, 5261, 5261, 0, 6661, 0]
    heights = [7961, 2700, 1400, 6661, 3254, 9915]
    wf_cols = [NAVY, RED, TEAL, BLUE, PURPLE, NAVY]
    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    xw = np.arange(len(wf_labels))
    ax.bar(xw, heights, bottom=bottoms, width=0.55, color=wf_cols, edgecolor="white", linewidth=1)
    for i, (h, b, v) in enumerate(zip(heights, bottoms, wf_vals)):
        top = b + h
        lbl = f"${v:,.0f}M" if i in (0, 3, 5) else (f"+${v:,.0f}M" if v > 0 else f"-${abs(v):,.0f}M")
        ax.text(xw[i], top + 200, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=wf_cols[i])
    style_ax(ax, "Figure 13 - Pro Forma Unrestricted Cash & FDXF Monetization Bridge ($M)", "USD Millions ($M)")
    ax.set_xticks(xw); ax.set_xticklabels(wf_labels, fontsize=8.2)
    ax.set_ylim(0, 11800)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    save_chart(fig, "chart_13_capital_allocation_waterfall.png",
               "FedEx Q3 CY2026 Form 10-Q (Note 4 & Note 14) and Q3 CY2026 Earnings Release (2026-10-28).")
    index_entries.append(("chart_13_capital_allocation_waterfall.png", "Balance Sheet & Capital Allocation", "Balance Sheet tab & Q3 10-Q"))

    # -------------------------------------------------------------------------
    # CHART 14: Bear / Base / Bull Scenario Projections (FY27E–FY31E Revenue & EBIT)
    # -------------------------------------------------------------------------
    # Exact verified values from our Bear/Base/Bull LibreOffice scenario audit!
    proj_lbl = ["FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    xp = np.arange(5)
    rev_bear = [92.13, 93.79, 95.76, 97.59, 99.24]
    rev_base = [94.68, 98.84, 103.06, 107.02, 110.86]
    rev_bull = [96.40, 102.42, 108.28, 113.87, 119.19]
    ebit_bear = [5.34, 5.72, 6.03, 6.25, 6.45]
    ebit_base = [6.34, 7.31, 8.04, 8.67, 9.20]
    ebit_bull = [7.04, 8.40, 9.53, 10.48, 11.32]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
    ax1.plot(xp, rev_bull, color=TEAL, marker="^", linewidth=2.2, label="Bull (5.5% CAGR)")
    ax1.plot(xp, rev_base, color=NAVY, marker="o", linewidth=2.4, label="Base (4.0% CAGR)")
    ax1.plot(xp, rev_bear, color=RED, marker="v", linewidth=2.0, linestyle="--", label="Bear (1.9% CAGR)")
    ax1.fill_between(xp, rev_bear, rev_bull, color=SKY, alpha=0.14)
    style_ax(ax1, "A. Revenue Scenarios ($B)", "Revenue ($B)")
    ax1.set_xticks(xp); ax1.set_xticklabels(proj_lbl); ax1.set_ylim(85, 125)
    ax1.legend(loc="upper left", fontsize=8)

    ax2.plot(xp, ebit_bull, color=TEAL, marker="^", linewidth=2.2, label="Bull (FY29E 8.8%)")
    ax2.plot(xp, ebit_base, color=NAVY, marker="o", linewidth=2.4, label="Base (FY29E 7.8%)")
    ax2.plot(xp, ebit_bear, color=RED, marker="v", linewidth=2.0, linestyle="--", label="Bear (FY29E 6.3%)")
    ax2.axhline(8.0, color=ORANGE, linestyle=":", linewidth=1.3, label="2029 Target ($8.0B)")
    ax2.fill_between(xp, ebit_bear, ebit_bull, color=SKY, alpha=0.14)
    style_ax(ax2, "B. Operating Income (EBIT) Scenarios ($B)", "GAAP EBIT ($B)")
    ax2.set_xticks(xp); ax2.set_xticklabels(proj_lbl); ax2.set_ylim(4.5, 12.2)
    ax2.legend(loc="upper left", fontsize=8)
    fig.suptitle("Figure 14 - Bear / Base / Bull Scenario Projections (Post-Spin FY27E–FY31E)", fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left")
    save_chart(fig, "chart_14_scenario_comparison_rev_ebit.png",
               "Internal draft financial model Scenarios tab (Case 1 Bear / Case 2 Base / Case 3 Bull) [ASSUMPTION].")
    index_entries.append(("chart_14_scenario_comparison_rev_ebit.png", "Scenario Analysis", "Scenarios tab (Cases 1-3)"))

    # -------------------------------------------------------------------------
    # CHART 15: Global Parcel & Air Cargo TAM / SAM Breakdown [ASSUMPTION]
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    t_cats = ["Global CEP +\nAir Cargo TAM", "Addressable Non-Captive\nGlobal Integrator SAM", "FedEx Post-Spin\nCY2026E Revenue"]
    t_vals = [700, 460, 91.8]
    t_cols = [LGREY, BLUE, NAVY]
    bars = ax.bar(t_cats, t_vals, width=0.48, color=t_cols, edgecolor=NAVY, linewidth=0.8)
    ann = ["~$700B\n(CEP ~$545B + Air ~$155B)", "~$460B\n(Ex-China Dom & Amazon Captive)", "$91.8B\n(~20% of Global SAM)"]
    for b, a in zip(bars, ann):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 18, a, ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=NAVY)
    style_ax(ax, "Figure 15 - Global Express Parcel & Air Cargo TAM / SAM Positioning (2026E) [ASSUMPTION]", "Annual Market Size ($B)")
    ax.set_ylim(0, 840)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    save_chart(fig, "chart_15_tam_and_sam_positioning.png",
               "Industry sizing synthesis [ASSUMPTION] and FedEx CY2026E Pro Forma continuing revenue ($91.8B).")
    index_entries.append(("chart_15_tam_and_sam_positioning.png", "Market Opportunity (TAM)", "Task 1 Industry Research [ASSUMPTION]"))

    # -------------------------------------------------------------------------
    # CHART 16: Competitive Scatter — EBITDA Margin vs. EV/EBITDA
    # -------------------------------------------------------------------------
    peer_names, peer_sub, peer_ebm, peer_eveb, peer_fpe, peer_fcf = [], [], [], [], [], []
    for r in range(6, 16):
        peer_names.append(ws_comp.cell(r, 2).value.split("(")[-1].replace(")", ""))
        peer_sub.append(ws_comp.cell(r, 3).value)
        peer_ebm.append(float(ws_comp.cell(r, 9).value) * 100)
        peer_eveb.append(float(ws_comp.cell(r, 11).value))
        peer_fpe.append(float(ws_comp.cell(r, 12).value))
        peer_fcf.append(float(ws_comp.cell(r, 13).value) * 100)
    fdx_ebm = float(ws_comp["I24"].value) * 100
    fdx_eveb = float(ws_comp["K24"].value)
    fdx_fpe = float(ws_comp["L24"].value)
    fdx_fcf = float(ws_comp["M24"].value) * 100

    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    sub_colors = {"Global Parcel": TEAL, "Asset-Light 3PL": ORANGE, "Intermodal/Truck": SKY, "North Am. LTL": PURPLE, "Class I Rail": GREY}
    for nm, sb, x_v, y_v in zip(peer_names, peer_sub, peer_ebm, peer_eveb):
        ax.scatter(x_v, y_v, s=95, color=sub_colors.get(sb, BLUE), edgecolors="white", linewidth=0.8, zorder=4)
        ax.text(x_v + 0.8, y_v + 0.25, nm, fontsize=8.5, fontweight="bold", color="#222222")
    ax.scatter(fdx_ebm, fdx_eveb, s=190, marker="*", color=RED, edgecolors="black", linewidth=0.8, zorder=6, label="FedEx (FDX — FY27E PF)")
    ax.text(fdx_ebm + 0.9, fdx_eveb - 0.55, "FDX (7.9x)", fontsize=9.5, fontweight="bold", color=RED)
    # Legend proxies
    for sb, col in sub_colors.items():
        ax.scatter([], [], s=70, color=col, label=sb)
    style_ax(ax, "Figure 16 - Valuation vs. Profitability: EV/EBITDA vs. EBITDA Margin Across Transport Peers",
             "EV / EBITDA (x)", "EBITDA Margin (%)")
    ax.set_xlim(2, 56); ax.set_ylim(6, 21.5)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8, ncol=2)
    save_chart(fig, "chart_16_competitive_margin_vs_ev_ebitda.png",
               "Yahoo Finance peer data (2026-11-30; DHL.DE at EUR/USD 1.0894); FDX post-spin FY27E PF EV/EBITDA.")
    index_entries.append(("chart_16_competitive_margin_vs_ev_ebitda.png", "Competitive & Valuation Analysis", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 17: Comparable Companies EV/EBITDA Bar Chart
    # -------------------------------------------------------------------------
    all_lbl = ["FDX\n(FY27E PF)"] + peer_names
    all_ev = [fdx_eveb] + peer_eveb
    order = np.argsort(all_ev)
    s_lbl = [all_lbl[i] for i in order]
    s_ev = [all_ev[i] for i in order]
    s_col = [RED if "FDX" in l else (TEAL if l in ("UPS", "DHL.DE") else BLUE) for l in s_lbl]

    fig, ax = plt.subplots(figsize=(9.2, 4.7))
    bars = ax.bar(s_lbl, s_ev, width=0.58, color=s_col)
    med_ev = float(ws_comp["K19"].value)
    parcel_ev = float(ws_comp["K22"].value)
    ax.axhline(med_ev, color=GREY, linestyle="--", linewidth=1.3, label=f"10-Peer Median: {med_ev:.1f}x")
    ax.axhline(parcel_ev, color=TEAL, linestyle="-.", linewidth=1.5, label=f"Direct Parcel Mean (UPS/DHL): {parcel_ev:.1f}x")
    for b, v in zip(bars, s_ev):
        ax.text(b.get_x() + b.get_width()/2, v + 0.3, f"{v:.1f}x", ha="center", fontsize=8.3, fontweight="bold")
    style_ax(ax, "Figure 17 - Comparable Companies EV / EBITDA Benchmarking (FDX Discount to Direct Parcel Peers)", "EV / EBITDA (x)")
    ax.set_ylim(0, 22)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    save_chart(fig, "chart_17_peer_multiples_ev_ebitda.png",
               "Yahoo Finance (2026-11-30) and FDX Comparable Companies tab (FDX EV excludes FDXF/InPost stakes & Op Leases).")
    index_entries.append(("chart_17_peer_multiples_ev_ebitda.png", "Valuation — Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 18: Comparable Companies Forward P/E & FCF Yield Dual-Panel
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.5))
    pe_lbl = ["FDX"] + peer_names
    pe_val = [fdx_fpe] + peer_fpe
    o1 = np.argsort(pe_val)
    ax1.barh([pe_lbl[i] for i in o1], [pe_val[i] for i in o1], color=[RED if pe_lbl[i]=="FDX" else (TEAL if pe_lbl[i] in ("UPS","DHL.DE") else BLUE) for i in o1], height=0.6)
    ax1.axvline(float(ws_comp["L19"].value), color=GREY, linestyle="--", linewidth=1.2)
    for idx_i, i in enumerate(o1):
        ax1.text(pe_val[i] + 0.4, idx_i, f"{pe_val[i]:.1f}x", va="center", fontsize=7.8, fontweight="bold")
    style_ax(ax1, "A. Forward P/E (x)", xlabel="Forward P/E (x)")
    ax1.set_xlim(0, 32)

    fcf_val = [fdx_fcf] + peer_fcf
    o2 = np.argsort(fcf_val)
    ax2.barh([pe_lbl[i] for i in o2], [fcf_val[i] for i in o2], color=[RED if pe_lbl[i]=="FDX" else (TEAL if pe_lbl[i] in ("UPS","DHL.DE") else BLUE) for i in o2], height=0.6)
    ax2.axvline(float(ws_comp["M19"].value)*100, color=GREY, linestyle="--", linewidth=1.2)
    for idx_i, i in enumerate(o2):
        ax2.text(fcf_val[i] + 0.15, idx_i, f"{fcf_val[i]:.1f}%", va="center", fontsize=7.8, fontweight="bold")
    style_ax(ax2, "B. Free Cash Flow Yield (%)", xlabel="FCF Yield (%)")
    ax2.set_xlim(0, 9.0)
    fig.suptitle("Figure 18 - Global Parcel & Logistics Forward P/E and FCF Yield Benchmarks", fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left")
    save_chart(fig, "chart_18_peer_multiples_fwd_pe_fcf.png",
               "Yahoo Finance (2026-11-30) and FDX Comparable Companies tab (FDX FY27E Diluted EPS $21.08 & FCF $4,718M).")
    index_entries.append(("chart_18_peer_multiples_fwd_pe_fcf.png", "Valuation — Comps", "Comparable Companies tab"))

    # -------------------------------------------------------------------------
    # CHART 19: Balance Sheet Debt, Operating Leases & Leverage Ratio
    # -------------------------------------------------------------------------
    gdebt = [v / 1000 for v in row_vals(ws_bs, 37)]
    oplease = [v / 1000 for v in row_vals(ws_bs, 39)]
    cash_st = [(ws_bs.cell(6, c).value + ws_bs.cell(7, c).value) / 1000 for c in range(3, 14)]
    lev_x = row_vals(ws_bs, 40)

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    ax1.bar(x, gdebt, width=0.52, color=NAVY, label="Gross Financial Debt ($B)")
    ax1.bar(x, oplease, width=0.52, bottom=gdebt, color=LGREY, label="ASC 842 Operating Lease Liab ($B)")
    ax1.plot(x, cash_st, color=TEAL, marker="s", linewidth=2.1, label="Cash & Short-Term Inv ($B)")
    style_ax(ax1, "Figure 19 - Debt Profile, ASC 842 Leases & Gross Leverage Ratio (FY22A–FY31E)", "USD Billions ($B)")
    ax1.set_xticks(x); ax1.set_xticklabels(short_p, rotation=25, ha="right")
    ax1.set_ylim(0, 48)
    ax2 = ax1.twinx()
    ax2.plot(x, lev_x, color=ORANGE, marker="o", linewidth=2.2, linestyle="--", label="Gross Fin Debt / EBITDA (x)")
    ax2.axhline(3.5, color=RED, linestyle=":", linewidth=1.2, label="Credit Covenant Max (3.5x)")
    ax2.set_ylabel("Gross Financial Debt / EBITDA (x)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 4.2)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=7.8, ncol=2)
    save_chart(fig, "chart_19_balance_sheet_leverage_leases.png",
               "FedEx FY24 & FY26 10-Ks, Q3 CY26 10-Q Note 5/10, and Base Case Balance Sheet [ASSUMPTION].")
    index_entries.append(("chart_19_balance_sheet_leverage_leases.png", "Balance Sheet & Credit", "Balance Sheet tab"))

    # -------------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF Sensitivity 5x5 Heatmap (WACC x g) — Float Safe!
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(64, 69)]
    g_vals = [float(ws_dcf.cell(63, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(64, 69)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])

    fig, ax = plt.subplots(figsize=(8.0, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=spot_px,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
                annot_kws={"size": 10, "weight": "bold"}, ax=ax)
    # Highlight center Base Case cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold", color="#222222")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold", color="#222222")
    ax.set_title("Figure 20 - DCF Sensitivity Analysis: Implied Share Price ($) [WACC vs. Terminal g]",
                 fontsize=12, fontweight="bold", color=NAVY, pad=12, loc="left")
    plt.yticks(rotation=0)
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png",
               "FDX Financial Model DCF tab (live SUMPRODUCT 5x5 grid; Base WACC 10.01%, g 2.50% = $326.67/sh; Spot = $316.04).")
    index_entries.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF (Core Priority)", "DCF tab (Rows 63-68)"))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise Value to Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C44"].value) / 1000
    pv_tv = float(ws_dcf["C48"].value) / 1000
    imp_ev = float(ws_dcf["C49"].value) / 1000
    g_debt = float(ws_dcf["C15"].value) / 1000
    pf_cash = float(ws_dcf["C18"].value) / 1000
    eq_inv = float(ws_dcf["C19"].value) / 1000
    imp_eq = float(ws_dcf["C56"].value) / 1000
    dcf_px = float(ws_dcf["C58"].value)

    b_lbls = ["PV of 5Y\nUFCFs", "PV of Term.\nValue (72.5%)", "Implied\nEV", "Less: Gross\nFin Debt", "Plus: PF Cash\n& FDXF 19.9%", "Plus: InPost\n& Eq Inv", "Implied\nEquity Value"]
    b_bot = [0, pv_ufcf, 0, imp_ev - g_debt, imp_ev - g_debt, imp_ev - g_debt + pf_cash, 0]
    b_ht = [pv_ufcf, pv_tv, imp_ev, g_debt, pf_cash, eq_inv, imp_eq]
    b_col = [BLUE, NAVY, PURPLE, RED, TEAL, SKY, NAVY]
    b_txt = [f"${pv_ufcf:.1f}B", f"+${pv_tv:.1f}B", f"${imp_ev:.1f}B", f"-${g_debt:.1f}B", f"+${pf_cash:.1f}B", f"+${eq_inv:.1f}B", f"${imp_eq:.1f}B\n(${dcf_px:.2f}/sh)"]

    fig, ax = plt.subplots(figsize=(9.4, 4.8))
    xb = np.arange(len(b_lbls))
    ax.bar(xb, b_ht, bottom=b_bot, width=0.56, color=b_col, edgecolor="white", linewidth=1)
    for i in range(len(b_lbls)):
        ax.text(xb[i], b_bot[i] + b_ht[i] + 1.8, b_txt[i], ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=b_col[i])
    style_ax(ax, "Figure 21 - Base Case Perpetuity DCF: Enterprise Value to Implied Equity Value Bridge ($B)", "USD Billions ($B)")
    ax.set_xticks(xb); ax.set_xticklabels(b_lbls, fontsize=8.2)
    ax.set_ylim(0, 98)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    save_chart(fig, "chart_29_dcf_ev_to_equity_bridge.png",
               "FDX Financial Model DCF tab (WACC 10.01%, g 2.50%, 236.82M TSM diluted shares; SBC expensed).")
    index_entries.append(("chart_29_dcf_ev_to_equity_bridge.png", "Valuation — DCF", "DCF tab (Rows 44-58)"))

    # -------------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field (+ Bear/Base/Bull Range!)
    # -------------------------------------------------------------------------
    ff_methods = [
        "DCF — Perpetuity Growth\n(40% wt | ±50bp WACC/g)",
        "DCF — Exit EV/EBITDA\n(20% wt | 8.0x–9.0x)",
        "Comps — EV / FY27E EBITDA\n(25% wt | 8.5x–10.5x)",
        "Comps — Forward P/E\n(15% wt | 14.5x–17.5x)",
        "Scenario Range\n(Bear / Base / Bull)",
        "52-Week Trading Range\n(0% wt | Market Ref.)",
    ]
    ff_lows = [
        float(ws_val["C18"].value),
        float(ws_val["C19"].value),
        float(ws_val["C20"].value),
        float(ws_val["C21"].value),
        float(ws_val["F28"].value),
        float(ws_val["C22"].value),
    ]
    ff_bases = [
        float(ws_val["D18"].value),
        float(ws_val["D19"].value),
        float(ws_val["D20"].value),
        float(ws_val["D21"].value),
        float(ws_val["F29"].value),
        spot_px,
    ]
    ff_highs = [
        float(ws_val["E18"].value),
        float(ws_val["E19"].value),
        float(ws_val["E20"].value),
        float(ws_val["E21"].value),
        float(ws_val["F30"].value),
        float(ws_val["E22"].value),
    ]
    ff_cols = [NAVY, BLUE, TEAL, SKY, PURPLE, LGREY]

    fig, ax = plt.subplots(figsize=(9.4, 5.2))
    yf_pos = np.arange(len(ff_methods))
    for i, (lo, bs_v, hi, col) in enumerate(zip(ff_lows, ff_bases, ff_highs, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.54, color=col, alpha=0.84, edgecolor="#333333", linewidth=0.6)
        ax.scatter([bs_v], [i], color="white", edgecolors="#111111", s=45, zorder=5)
        ax.text(lo - 4, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color="#222222")
        ax.text(hi + 4, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color="#222222")
    ax.axvline(spot_px, color=RED, linestyle="--", linewidth=1.9, label=f"Current Price (2026-11-30): ${spot_px:.2f}")
    ax.axvline(tgt_px, color="#111111", linestyle="-", linewidth=2.0, label=f"12M Blended Target (Hold): ${tgt_px:.0f} (+11.1%)")
    ax.invert_yaxis()
    ax.set_yticks(yf_pos); ax.set_yticklabels(ff_methods, fontsize=8.8)
    ax.set_xlim(175, 470)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    style_ax(ax, "FedEx Corporation (FDX) Valuation Football Field ($ per Share)", xlabel="Implied Equity Value per Diluted Share ($)")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.02), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=8.6)
    ax.set_title("FedEx Corporation (FDX) Valuation Football Field ($ per Share)", fontsize=12.0, fontweight="bold", color=NAVY, pad=26, loc="left")
    save_chart(fig, "chart_32_valuation_football_field.png",
               "FDX Financial Model Valuation Summary tab (60% DCF / 40% Parcel Trading Comps; Spot $316.04, Target $351.00).")
    index_entries.append(("chart_32_valuation_football_field.png", "Valuation Summary (Core Priority)", "Valuation Summary tab"))

    # Write chart_index.txt + verify every PNG via PIL
    idx_lines = [
        "FEDEX CORPORATION (NYSE: FDX) — INSTITUTIONAL CHART INDEX",
        "Date Stamp: 2026-11-30 | Resolution: 300 DPI | Total Generated Charts: " + str(len(index_entries)),
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 90,
        "",
        "GENERATED CHARTS:",
    ]
    for i, (fn, sec, src) in enumerate(index_entries, 1):
        p = CHART_DIR / fn
        with Image.open(p) as im:
            w_px, h_px = im.size
        sz_kb = p.stat().st_size / 1024
        idx_lines.append(f"  {i:02d}. {fn:46s} | {sec:36s} | {w_px}x{h_px}px ({sz_kb:.0f} KB) | {src}")

    idx_lines.extend([
        "",
        "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "  - Customer Cohort Retention / ARR / LTV-CAC charts: Omitted (not applicable to parcel integrator; undisclosed in 10-K).",
        "  - Private Funding / R&D Intensity charts: Omitted (mature public carrier; R&D not separately disclosed on GAAP IS).",
        "  - Precedent M&A Multiples chart: Omitted (0% valuation weight; $81B EV global integrator is not a takeover candidate).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"Generated {len(index_entries)} verified 300 DPI charts + chart_index.txt in {CHART_DIR}")


if __name__ == "__main__":
    main()
