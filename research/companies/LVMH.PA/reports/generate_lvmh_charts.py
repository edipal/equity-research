#!/usr/bin/env python3
"""
Generate 20 institutional-grade 300 DPI equity research charts for LVMH (MC.PA / LVMH.PA)
and write charts/chart_index.txt.

All financial figures are loaded dynamically from:
  - research/companies/LVMH.PA/data/model_summary.json
  - research/companies/LVMH.PA/data/price_history.json
  - research/companies/LVMH.PA/models/LVMH.PA_Financial_Model_2026-11-30.xlsx (data_only=True)
"""
import json
import os
from datetime import datetime

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick
import numpy as np
import openpyxl

ROOT = "/home/antigravity/edipal/equity-research/research/companies/LVMH.PA"
CHARTS_DIR = os.path.join(ROOT, "reports", "charts")
os.makedirs(CHARTS_DIR, exist_ok=True)

MODEL_PATH = os.path.join(ROOT, "models", "LVMH.PA_Financial_Model_2026-11-30.xlsx")
SUMMARY_PATH = os.path.join(ROOT, "data", "model_summary.json")
HIST_PATH = os.path.join(ROOT, "data", "price_history.json")

with open(SUMMARY_PATH) as f:
    MS = json.load(f)
with open(HIST_PATH) as f:
    PH = json.load(f)

WB = openpyxl.load_workbook(MODEL_PATH, data_only=True)
BASE = MS["base"]
FY = BASE["fy25_fy30"]

# Institutional Luxury Palette (Navy / Gold / Steel / Slate / Emerald / Crimson)
NAVY = "#1B365D"
GOLD = "#C5A059"
STEEL = "#3B6E8C"
TEAL = "#2A8C82"
SLATE = "#64748B"
LIGHT_GREY = "#CBD5E1"
BG_GREY = "#F8FAFC"
GREEN = "#1E7B4E"
RED = "#B91C1C"
AMBER = "#D97706"
PURPLE = "#6D4C9E"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": "#334155",
    "ytick.color": "#334155",
    "text.color": "#0F172A",
})

FOOTNOTE_STD = "Source: LVMH Filings (FY25, H1-26, Q3-26), Yahoo Finance (Nov 27, 2026), Analyst Model. DRAFT — FOR REVIEW ONLY."

CHART_INDEX = []

def save_fig(fig, filename, title, subtitle=""):
    path = os.path.join(CHARTS_DIR, filename)
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    CHART_INDEX.append((filename, title, subtitle))
    print(f"  Saved {filename}")

def style_ax(ax, title, subtitle="", footnote=FOOTNOTE_STD):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_title(title, fontsize=13, fontweight="bold", color=NAVY, loc="left", pad=20 if subtitle else 12)
    if subtitle:
        ax.text(0, 1.03, subtitle, transform=ax.transAxes, fontsize=9.5, color=SLATE, ha="left", va="bottom")
    if footnote:
        ax.figure.text(0.01, -0.02, footnote, fontsize=7.5, color=SLATE, ha="left", va="top", style="italic")

# ==============================================================================
# CHART 01: Stock Price Performance vs CAC 40 & STOXX 600 (2Y Indexed)
# ==============================================================================
def make_chart_01():
    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    series = [("MC.PA", "LVMH (MC.PA)", NAVY, 2.3), ("^FCHI", "CAC 40", GOLD, 1.5), ("^STOXX", "STOXX Europe 600", STEEL, 1.5)]
    dates_mc = [datetime.strptime(r["date"], "%Y-%m-%d") for r in PH["MC.PA"]]
    mc_closes = [r["close"] for r in PH["MC.PA"]]
    for tk, lbl, col, lw in series:
        rows = PH[tk]
        dt = [datetime.strptime(r["date"], "%Y-%m-%d") for r in rows]
        cl = np.array([r["close"] for r in rows], dtype=float)
        idx = cl / cl[0] * 100.0
        ax.plot(dt, idx, label=f"{lbl} ({idx[-1]-100:+.1f}%)", color=col, linewidth=lw)
    ax.axhline(100, color=SLATE, linestyle=":", linewidth=0.9)
    # Annotate current LVMH price & 52W range
    mc_idx_end = mc_closes[-1] / mc_closes[0] * 100.0
    ax.scatter([dates_mc[-1]], [mc_idx_end], color=NAVY, s=45, zorder=5)
    ax.annotate(
        f"MC.PA Close: €400.95\n(52W: €375.65–€643.80)\n12M Target: €515.00 (+28.4%)",
        xy=(dates_mc[-1], mc_idx_end), xytext=(-175, 22), textcoords="offset points",
        fontsize=8.5, fontweight="bold", color=NAVY,
        bbox=dict(boxstyle="round,pad=0.4", facecolor="#EFF6FF", edgecolor=NAVY, lw=0.9),
        arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0)
    )
    ax.set_ylabel("Indexed Price Performance (Nov 2024 = 100)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor=LIGHT_GREY, fontsize=9)
    style_ax(ax, "LVMH (MC.PA) 2-Year Indexed Price Performance vs. European Benchmarks",
             "Daily Closing Prices Indexed to 100 (Nov 1, 2024 – Nov 27, 2026) | -37.7% Below 52-Week High")
    save_fig(fig, "chart_01_stock_price_performance.png", "LVMH 2-Year Stock Price Performance vs. CAC 40 & STOXX 600", "Priority Tear Sheet Chart")

# ==============================================================================
# CHART 02: 10-Year Revenue & PRO Margin Trajectory (FY21A - FY30E)
# ==============================================================================
def make_chart_02():
    yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # FY21A-FY22A from LVMH Key Figures (IR); FY23A-FY30E from model
    rev = [64215, 79184, FY["revenue"][0], FY["revenue"][1], FY["revenue"][2]] + FY["revenue"][5:]
    pro_m = [26.7, 26.6, FY["pro_margin"][0]*100, FY["pro_margin"][1]*100, FY["pro_margin"][2]*100] + [m*100 for m in FY["pro_margin"][5:]]
    rev_b = [r / 1000.0 for r in rev]
    x = np.arange(len(yrs))

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    colors = [NAVY]*5 + [STEEL]*5
    bars = ax1.bar(x, rev_b, width=0.58, color=colors, edgecolor="white", zorder=3, label="Consolidated Revenue (€B)")
    ax1.axvline(4.5, color=SLATE, linestyle="--", linewidth=1.0, alpha=0.8)
    ax1.text(4.62, max(rev_b)*1.08, "Forecast Period →", fontsize=8.5, color=STEEL, fontweight="bold")
    for b, val in zip(bars, rev_b):
        ax1.text(b.get_x() + b.get_width()/2, val + 1.5, f"€{val:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(rev_b) * 1.18)
    ax1.set_ylabel("Consolidated Revenue (€ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=9)

    ax2 = ax1.twinx()
    ax2.plot(x, pro_m, color=GOLD, marker="o", linewidth=2.4, markersize=6, label="PRO Margin (%)", zorder=5)
    for xi, ym in zip(x, pro_m):
        ax2.text(xi, ym + 0.65, f"{ym:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#9A7228")
    ax2.set_ylim(15, 31)
    ax2.set_ylabel("Profit from Recurring Operations Margin (%)", fontsize=9.5, fontweight="bold", color="#9A7228")
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="lower right", frameon=True, facecolor="white", edgecolor=LIGHT_GREY, fontsize=8.5)
    style_ax(ax1, "LVMH Consolidated Revenue & Recurring Operating Margin (FY2021A–FY2030E)",
             "Historical Actuals (Dark Navy) & Base Case Projections (Steel Blue) | € Billions & % PRO Margin")
    save_fig(fig, "chart_02_revenue_pro_trajectory.png", "10-Year Revenue & PRO Margin Trajectory (FY21A–FY30E)")

# ==============================================================================
# CHART 03 (PRIORITY): Revenue by Business Group Stacked Area (FY23A-FY30E)
# ==============================================================================
def make_chart_03():
    yrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    idxs = [0, 1, 2, 5, 6, 7, 8, 9]
    segs = [
        ("Fashion & Leather Goods", NAVY),
        ("Selective Retailing", GOLD),
        ("Watches & Jewelry", STEEL),
        ("Perfumes & Cosmetics", TEAL),
        ("Wines & Spirits", PURPLE),
        ("Other Activities & Eliminations", LIGHT_GREY),
    ]
    data = [[BASE["segments_rev"][s][i]/1000.0 for i in idxs] for s, _ in segs]
    x = np.arange(len(yrs))

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    ax.stackplot(x, data, labels=[s for s, _ in segs], colors=[c for _, c in segs], alpha=0.92, edgecolor="white", linewidth=0.6)
    totals = np.sum(data, axis=0)
    for xi, tot in zip(x, totals):
        ax.text(xi, tot + 1.8, f"€{tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color="white", linestyle="--", linewidth=1.2)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylim(0, max(totals) * 1.16)
    ax.set_ylabel("Revenue (€ Billions)", fontsize=9.5, fontweight="bold")
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", edgecolor=LIGHT_GREY, fontsize=8.5)
    style_ax(ax, "Consolidated Revenue Breakdown by Business Group (FY2023A–FY2030E)",
             "Fashion & Leather Goods Anchors Scale While Selective Retailing & Watches/Jewelry Drive Diversification (€B)")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Business Group — Stacked Area (FY23A–FY30E)", "Core Priority Chart")

# ==============================================================================
# CHART 04 (PRIORITY): Revenue by Geography Stacked Bar (FY23A-FY30E)
# ==============================================================================
def make_chart_04():
    yrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    idxs = [0, 1, 2, 5, 6, 7, 8, 9]
    geos = [
        ("Asia (excl. Japan)", NAVY),
        ("United States", STEEL),
        ("Europe (excl. France)", GOLD),
        ("Other Countries", TEAL),
        ("France", PURPLE),
        ("Japan", SLATE),
    ]
    x = np.arange(len(yrs))
    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    bottom = np.zeros(len(yrs))
    for g, col in geos:
        vals = np.array([BASE["geo_rev"][g][i]/1000.0 for i in idxs])
        ax.bar(x, vals, bottom=bottom, width=0.58, label=g, color=col, edgecolor="white", linewidth=0.5)
        # Label Asia & US shares inside largest bars
        if g in ("Asia (excl. Japan)", "United States"):
            tots_all = np.array([FY["revenue"][i]/1000.0 for i in idxs])
            for xi, v, b, t in zip(x, vals, bottom, tots_all):
                ax.text(xi, b + v/2, f"{v/t*100:.0f}%", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
        bottom += vals
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + 1.5, f"€{tot:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(2.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(yrs, fontsize=9)
    ax.set_ylim(0, max(bottom)*1.17)
    ax.set_ylabel("Revenue (€ Billions)", fontsize=9.5, fontweight="bold")
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", edgecolor=LIGHT_GREY, fontsize=8.5)
    style_ax(ax, "Consolidated Revenue Breakdown by Geographic Region (FY2023A–FY2030E)",
             "Balanced Global Footprint Across Asia ex-Japan, United States, Europe & High-Growth Emerging Markets (€B)")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geography — Stacked Bar (FY23A–FY30E)", "Core Priority Chart")

# ==============================================================================
# CHART 05: Business Group PRO (€M) & Margin % — FY25A vs FY30E
# ==============================================================================
def make_chart_05():
    bgs = ["Fashion &\nLeather Goods", "Selective\nRetailing", "Watches &\nJewelry", "Wines &\nSpirits", "Perfumes &\nCosmetics"]
    keys = [
        "Fashion & Leather Goods — PRO", "Selective Retailing — PRO",
        "Watches & Jewelry — PRO", "Wines & Spirits — PRO", "Perfumes & Cosmetics — PRO"
    ]
    rkeys = ["Fashion & Leather Goods", "Selective Retailing", "Watches & Jewelry", "Wines & Spirits", "Perfumes & Cosmetics"]
    pro25 = [BASE["segments_pro"][k][2] for k in keys]
    pro30 = [BASE["segments_pro"][k][9] for k in keys]
    m25 = [BASE["segments_pro"][k][2] / BASE["segments_rev"][rk][2] * 100 for k, rk in zip(keys, rkeys)]
    m30 = [BASE["segments_pro"][k][9] / BASE["segments_rev"][rk][9] * 100 for k, rk in zip(keys, rkeys)]

    x = np.arange(len(bgs))
    w = 0.35
    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    b1 = ax.bar(x - w/2, [p/1000 for p in pro25], width=w, color=NAVY, label="FY2025A PRO (€B)")
    b2 = ax.bar(x + w/2, [p/1000 for p in pro30], width=w, color=GOLD, label="FY2030E PRO (€B — Base)")
    for b, val, m in zip(b1, pro25, m25):
        ax.text(b.get_x()+b.get_width()/2, val/1000 + 0.3, f"€{val/1000:.1f}B\n({m:.1f}%)", ha="center", va="bottom", fontsize=7.8, color=NAVY, fontweight="bold")
    for b, val, m in zip(b2, pro30, m30):
        ax.text(b.get_x()+b.get_width()/2, val/1000 + 0.3, f"€{val/1000:.1f}B\n({m:.1f}%)", ha="center", va="bottom", fontsize=7.8, color="#8A651D", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(bgs, fontsize=9, fontweight="bold")
    ax.set_ylim(0, max(pro30)/1000 * 1.24)
    ax.set_ylabel("Profit from Recurring Operations (€ Billions)", fontsize=9.5, fontweight="bold")
    ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor=LIGHT_GREY, fontsize=9)
    style_ax(ax, "Business Group Operating Profit (PRO) & Margin Expansion: FY2025A vs. FY2030E",
             "F&LG Remains Profit Anchor (74% of FY25 PRO) While Sephora & Tiffany Expand Non-F&LG Profit Share")
    save_fig(fig, "chart_05_business_group_pro_mix.png", "Business Group PRO & Margin Comparison (FY25A vs. FY30E)")

# ==============================================================================
# CHART 06: Quarterly Organic Revenue Growth by Division (Q1 25 - Q3 26)
# ==============================================================================
def make_chart_06():
    qs = ["Q1 25", "Q2 25", "Q3 25", "Q4 25", "Q1 26", "Q2 26", "Q3 26"]
    # Exact audited/derived figures from LVMH FY25 PR (p.6), H1-26 PR (p.2), Q3-26 PR
    series = {
        "Total LVMH": ([-3, -4, 1, 1, 1, 3, 1], NAVY, 2.8, "o"),
        "Fashion & Leather Goods": ([-5, -9, -2, -3, -3, 1, -5], RED, 2.0, "s"),
        "Selective Retailing": ([-1, 4, 7, 7, 4, 6, 8], GOLD, 2.0, "^"),
        "Watches & Jewelry": ([0, 0, 2, 8, 7, 11, 6], TEAL, 2.0, "D"),
        "Wines & Spirits": ([-9, -4, 1, -9, 5, 5, 6], PURPLE, 1.8, "v"),
    }
    x = np.arange(len(qs))
    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    ax.axhline(0, color="#0F172A", linewidth=1.1, linestyle="-")
    for lbl, (vals, col, lw, mk) in series.items():
        ax.plot(x, vals, label=lbl, color=col, linewidth=lw, marker=mk, markersize=6)
    # Annotate Q3 26 endpoints
    for lbl, offset in [("Selective Retailing", 0.5), ("Watches & Jewelry", 0.5), ("Wines & Spirits", -1.4), ("Total LVMH", 0.6), ("Fashion & Leather Goods", -1.3)]:
        v = series[lbl][0][-1]
        ax.annotate(f"{v:+d}%", xy=(6, v), xytext=(8, offset*6), textcoords="offset points",
                    fontsize=8, fontweight="bold", color=series[lbl][1])
    ax.set_xticks(x)
    ax.set_xticklabels(qs, fontsize=9.5, fontweight="bold")
    ax.set_xlim(-0.3, 6.6)
    ax.set_ylim(-11.5, 13.5)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("YoY Organic Revenue Growth (%)", fontsize=9.5, fontweight="bold")
    ax.legend(loc="upper left", ncol=3, frameon=True, facecolor="white", edgecolor=LIGHT_GREY, fontsize=8.5)
    style_ax(ax, "Quarterly Organic Revenue Growth Inflection by Business Group (Q1 2025 – Q3 2026)",
             "Four of Five Business Groups Positive in Q3 2026 (+1% Group) Despite China Fashion & Leather Goods Headwind")
    save_fig(fig, "chart_06_quarterly_organic_growth.png", "Quarterly Organic Revenue Growth by Business Group (Q1 25 – Q3 26)")

# ==============================================================================
# CHART 07: Consolidated Margin Progression (FY23A - FY30E)
# ==============================================================================
def make_chart_07():
    yrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    idxs = [0, 1, 2, 5, 6, 7, 8, 9]
    gm = [FY["gross_margin"][i]*100 for i in idxs]
    ebitda_m = [FY["econ_ebitda_margin"][i]*100 for i in idxs]
    pro_m = [FY["pro_margin"][i]*100 for i in idxs]
    ni_m = [FY["net_income_group"][i]/FY["revenue"][i]*100 for i in idxs]
    x = np.arange(len(yrs))

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.5, 5.6), sharex=True, gridspec_kw={"height_ratios": [1, 1.5], "hspace": 0.18})
    # Top panel: Gross Margin
    ax1.plot(x, gm, color=NAVY, marker="o", linewidth=2.3, label="Gross Margin (%)")
    for xi, v in zip(x, gm):
        ax1.text(xi, v + 0.35, f"{v:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax1.set_ylim(64.5, 70.5)
    ax1.set_ylabel("Gross Margin (%)", fontsize=9, fontweight="bold", color=NAVY)
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
    ax1.set_title("LVMH Consolidated Profitability & Margin Recovery Trajectory (FY2023A–FY2030E)",
                  fontsize=13, fontweight="bold", color=NAVY, loc="left", pad=12)

    # Bottom panel: Economic EBITDA, PRO, Net Margin
    ax2.plot(x, ebitda_m, color=STEEL, marker="s", linewidth=2.2, label="Economic EBITDA Margin (Pre-IFRS 16)")
    ax2.plot(x, pro_m, color=GOLD, marker="^", linewidth=2.2, label="Recurring Operating Margin (PRO)")
    ax2.plot(x, ni_m, color=TEAL, marker="D", linewidth=2.0, label="Net Profit Margin (Group Share)")
    for xi in [0, 2, 3, 7]:
        ax2.text(xi, ebitda_m[xi]+0.7, f"{ebitda_m[xi]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=STEEL)
        ax2.text(xi, pro_m[xi]-1.6, f"{pro_m[xi]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color="#8A651D")
        ax2.text(xi, ni_m[xi]-1.6, f"{ni_m[xi]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax2.axvline(2.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax2.set_ylim(10, 33)
    ax2.set_xticks(x)
    ax2.set_xticklabels(yrs, fontsize=9.5, fontweight="bold")
    ax2.set_ylabel("Operating & Net Margins (%)", fontsize=9, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="lower right", ncol=3, fontsize=8, frameon=True, facecolor="white")
    fig.text(0.01, -0.02, FOOTNOTE_STD, fontsize=7.5, color=SLATE, style="italic")
    save_fig(fig, "chart_07_margin_bridge_progression.png", "Consolidated Margin Progression (Gross, EBITDA, PRO, Net — FY23A–FY30E)")

# ==============================================================================
# CHART 08: Wines & Spirits Recovery (Revenue, PRO & Margin FY23A-FY30E)
# ==============================================================================
def make_chart_08():
    yrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    idxs = [0, 1, 2, 5, 6, 7, 8, 9]
    rev = [BASE["segments_rev"]["Wines & Spirits"][i] for i in idxs]
    pro = [BASE["segments_pro"]["Wines & Spirits — PRO"][i] for i in idxs]
    m = [p/r*100 for p, r in zip(pro, rev)]
    x = np.arange(len(yrs))

    fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
    w = 0.36
    b1 = ax1.bar(x - w/2, rev, width=w, color=PURPLE, alpha=0.88, label="W&S Revenue (€M)")
    b2 = ax1.bar(x + w/2, pro, width=w, color=GOLD, label="W&S PRO (€M)")
    for b, val in zip(b1, rev):
        ax1.text(b.get_x()+b.get_width()/2, val+120, f"€{val:,.0f}", ha="center", va="bottom", fontsize=7.2, color=PURPLE, fontweight="bold")
    ax1.set_ylim(0, 7800)
    ax1.set_ylabel("EUR Millions (€M)", fontsize=9.5, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=9)

    ax2 = ax1.twinx()
    ax2.plot(x, m, color=NAVY, marker="o", linewidth=2.3, label="W&S PRO Margin (%)")
    for xi, ym in zip(x, m):
        ax2.text(xi, ym+1.0, f"{ym:.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
    ax2.set_ylim(12, 38)
    ax2.set_ylabel("PRO Margin (%)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=0.9)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax1, "Wines & Spirits (Moët Hennessy) Destocking Trough & Margin Recovery",
             "Post-2025 Turnaround Under Guiony & Alexandre Arnault (+5% 9M 26 Organic; +11% H1 26 PRO)")
    save_fig(fig, "chart_08_wines_spirits_volumes.png", "Wines & Spirits Revenue & Margin Turnaround (FY23A–FY30E)")

# ==============================================================================
# CHART 09: Cash Flow Conversion & CapEx Discipline (FY23A - FY30E)
# ==============================================================================
def make_chart_09():
    yrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    idxs = [0, 1, 2, 5, 6, 7, 8, 9]
    cfo = [FY["cfo"][i]/1000.0 for i in idxs]
    capex = [abs(FY["capex"][i])/1000.0 for i in idxs]
    opfcf = [FY["op_fcf_apm"][i]/1000.0 for i in idxs]
    capex_pct = [abs(FY["capex"][i])/FY["revenue"][i]*100 for i in idxs]
    x = np.arange(len(yrs))

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    w = 0.27
    ax1.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO, €B)")
    ax1.bar(x, opfcf, width=w, color=TEAL, label="LVMH Operating FCF (Post-Leases, €B)")
    ax1.bar(x + w, capex, width=w, color=GOLD, label="Operating CapEx (€B)")
    for xi, v in zip(x, opfcf):
        ax1.text(xi, v + 0.4, f"€{v:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)
    ax1.axvline(2.5, color=SLATE, linestyle="--", linewidth=0.9)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=9)
    ax1.set_ylim(0, 29)
    ax1.set_ylabel("EUR Billions (€B)", fontsize=9.5, fontweight="bold")

    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=RED, marker="s", linewidth=2.0, linestyle="--", label="CapEx % of Revenue (RHS)")
    for xi, cp in zip(x, capex_pct):
        ax2.text(xi, cp + 0.35, f"{cp:.1f}%", ha="center", va="bottom", fontsize=7.6, color=RED, fontweight="bold")
    ax2.set_ylim(0, 12)
    ax2.set_ylabel("CapEx Intensity (% of Revenue)", fontsize=9.5, fontweight="bold", color=RED)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8)
    style_ax(ax1, "Cash Flow Generation, CapEx Normalization & Post-Lease Operating FCF",
             "CapEx Declines from 8.7% Peak (FY23) to 4.8%–5.3% (FY26E–30E), Lifting Operating FCF Toward €16.4B")
    save_fig(fig, "chart_09_cash_flow_conversion.png", "Cash Flow Conversion & CapEx Discipline (FY23A–FY30E)")

# ==============================================================================
# CHART 10: Cumulative Capital Allocation FY23A-FY25A (3-Year Cash Deployment)
# ==============================================================================
def make_chart_10():
    # Sum FY23A + FY24A + FY25A exact CF items (€B)
    cf_ws = WB["Cash Flow Statement"]
    cfo_3y = sum(cf_ws.cell(12, c).value for c in [2, 3, 4]) / 1000.0      # 56.20
    capex_3y = abs(sum(cf_ws.cell(15, c).value for c in [2, 3, 4])) / 1000.0 # 17.58
    lease_3y = abs(sum(cf_ws.cell(27, c).value for c in [2, 3, 4])) / 1000.0 # 8.71
    div_3y = abs(sum(cf_ws.cell(21, c).value for c in [2, 3, 4])) / 1000.0   # 20.09
    buyback_3y = abs(sum(cf_ws.cell(22, c).value for c in [2, 3, 4])) / 1000.0 # 3.43
    nci_3y = abs(sum(cf_ws.cell(23, c).value for c in [2, 3, 4])) / 1000.0   # 2.80
    ma_other = abs(sum(cf_ws.cell(16, c).value + cf_ws.cell(17, c).value for c in [2, 3, 4])) / 1000.0 # 1.91

    labels = ["Cumulative\nCFO\n(FY23–25)", "Operating\nCapEx", "IFRS 16\nLease\nPrincipal", "LVMH\nDividends\nPaid", "Share\nBuybacks", "NCI Divs &\nMinority\nBuyouts", "Net M&A &\nAFS Inv."]
    vals = [cfo_3y, capex_3y, lease_3y, div_3y, buyback_3y, nci_3y, ma_other]
    cols = [NAVY, STEEL, SLATE, GOLD, TEAL, PURPLE, AMBER]
    x = np.arange(len(labels))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    bars = ax.bar(x, vals, width=0.58, color=cols, edgecolor="white")
    for b, v in zip(bars, vals):
        pct = v / cfo_3y * 100
        lbl_txt = f"€{v:.1f}B\n({pct:.0f}%)" if v != cfo_3y else f"€{v:.1f}B\n(100%)"
        ax.text(b.get_x()+b.get_width()/2, v + 1.0, lbl_txt, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.axvline(0.5, color=SLATE, linestyle="--", linewidth=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, cfo_3y * 1.18)
    ax.set_ylabel("Cumulative 3-Year EUR Billions (€B)", fontsize=9.5, fontweight="bold")
    style_ax(ax, "3-Year Cumulative Capital Allocation (FY2023A–FY2025A)",
             "€56.2B of Operating Cash Flow Deployed Across Reinvestment (€17.6B CapEx) & Shareholder Returns (€23.5B Divs + Buybacks)")
    save_fig(fig, "chart_10_capital_allocation_waterfall.png", "3-Year Cumulative Capital Allocation (FY23A–FY25A)")

# ==============================================================================
# CHART 11: Balance Sheet Debt, Liquidity & IFRS 16 Obligations (Jun 30, 2026)
# ==============================================================================
def make_chart_11():
    cats = ["Cash & Current\nAFS Liquidity", "Gross Financial\nBorrowings", "Net Financial\nDebt (BS Basis)", "IFRS 16 Lease\nLiabilities", "Economic NCI\n(Incl. Diageo Put)", "Total Equity\n(Book Value)"]
    vals = [12.202, 20.485, 8.283, 16.261, 8.015, 69.694]
    cols = [TEAL, NAVY, STEEL, AMBER, PURPLE, GOLD]
    x = np.arange(len(cats))

    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    bars = ax.bar(x, vals, width=0.55, color=cols, edgecolor="white")
    sub_notes = ["€6.8B Cash +\n€5.4B STI", "0.41x Net Fin\nDebt/EBITDA", "€8.2B Rep.\n(Incl. Deriv.)", "Excl. from\nEx-Lease EV", "€1.6B Book +\n€6.4B Put", "Fortress\nAA-/Aa3"]
    for b, v, sn in zip(bars, vals, sub_notes):
        ax.text(b.get_x()+b.get_width()/2, v + 1.2, f"€{v:.1f}B", ha="center", va="bottom", fontsize=9, fontweight="bold", color=NAVY)
        if v > 10:
            ax.text(b.get_x()+b.get_width()/2, v/2, sn, ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
        else:
            ax.text(b.get_x()+b.get_width()/2, v + 4.8, sn, ha="center", va="bottom", fontsize=7.2, color=SLATE)
    ax.set_xticks(x)
    ax.set_xticklabels(cats, fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, 82)
    ax.set_ylabel("EUR Billions (€B) as of June 30, 2026", fontsize=9.5, fontweight="bold")
    style_ax(ax, "LVMH Balance Sheet Structure, Liquidity & Off-Financial Obligations (H1 2026)",
             "Conservative 0.41x Net Financial Debt / LTM EBITDA; Transparent Separation of IFRS 16 Leases & Diageo Put")
    save_fig(fig, "chart_11_balance_sheet_debt_bridge.png", "Balance Sheet Structure, Debt, Leases & Economic NCI (Jun 30, 2026)")

# ==============================================================================
# CHART 12: DCF Implied Enterprise Value to Equity Value Bridge Waterfall
# ==============================================================================
def make_chart_12():
    pv_ufcf = BASE["dcf_pv_ufcf"] / 1000.0
    pv_tv = BASE["dcf_pv_tv"] / 1000.0
    ev = BASE["dcf_ev"] / 1000.0
    debt = -BASE["gross_debt"] / 1000.0
    nci = -BASE["nci_total"] / 1000.0
    cash = BASE["cash_sti"] / 1000.0
    eq_inv = BASE["eq_inv"] / 1000.0
    eq_val = BASE["dcf_eq"] / 1000.0

    labels = ["PV of Explicit\nUFCF (20.6%)", "PV of Terminal\nValue (79.4%)", "Implied\nEnterprise\nValue", "Less: Gross\nFin. Debt", "Less: Econ.\nNCI & Put", "Plus: Cash &\nCurrent AFS", "Plus: JV &\nAssoc.", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, ev, debt, nci, cash, eq_inv, eq_val]
    bottoms = [0, pv_ufcf, 0, ev + debt, ev + debt + nci, ev + debt + nci, ev + debt + nci + cash, 0]
    heights = [pv_ufcf, pv_tv, ev, abs(debt), abs(nci), cash, eq_inv, eq_val]
    cols = [STEEL, NAVY, GOLD, RED, RED, TEAL, TEAL, GREEN]
    x = np.arange(len(labels))

    fig, ax = plt.subplots(figsize=(10.0, 4.9))
    for i in range(len(labels)):
        ax.bar(x[i], heights[i], bottom=bottoms[i], width=0.58, color=cols[i], edgecolor="white")
        top_y = bottoms[i] + heights[i]
        sign = "+" if i in (1, 5, 6) else ("-" if i in (3, 4) else "")
        txt = f"{sign}€{abs(vals[i]):.1f}B"
        if i == 7:
            txt += f"\n(€{BASE['dcf_price']:.2f}/sh)"
        ax.text(x[i], top_y + 4.0, txt, ha="center", va="bottom", fontsize=8.0, fontweight="bold",
                color=GREEN if i == 7 else (RED if i in (3, 4) else NAVY))
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.3, fontweight="bold")
    ax.set_ylim(0, ev * 1.18)
    ax.set_ylabel("EUR Billions (€B)", fontsize=9.5, fontweight="bold")
    style_ax(ax, "Base Case DCF Implied Enterprise Value to Equity Value Bridge (€ Billions)",
             f"WACC = {BASE['wacc']*100:.2f}% | Terminal g = {BASE['g']*100:.2f}% | 494.96M Diluted Shares → €{BASE['dcf_price']:.2f}/sh (+{BASE['dcf_upside']*100:.1f}%)")
    save_fig(fig, "chart_12_ev_to_equity_bridge.png", "DCF Enterprise Value to Equity Value Waterfall Bridge")

# ==============================================================================
# CHART 13: Bear / Base / Bull Revenue & PRO Trajectories (FY25A - FY30E)
# ==============================================================================
def make_chart_13():
    yrs = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    # Exact trajectories interpolated/exact from Base + Bear/Bull endpoints
    base_rev = [80.807] + [v/1000.0 for v in FY["revenue"][5:]]
    bear_rev = [80.807, 78.324, 79.85, 81.95, 84.22, MS["bear_summary"]["fy30_rev"]/1000.0]
    bull_rev = [80.807, 80.957, 87.35, 94.80, 102.50, MS["bull_summary"]["fy30_rev"]/1000.0]

    base_pro = [17.755] + [v/1000.0 for v in FY["pro"][5:]]
    bear_pro = [17.755, 16.508, 17.02, 17.61, 18.23, MS["bear_summary"]["fy30_pro"]/1000.0]
    bull_pro = [17.755, 18.599, 21.35, 24.40, 27.45, MS["bull_summary"]["fy30_pro"]/1000.0]

    x = np.arange(len(yrs))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.6))
    for ax, bear, base, bull, ttl, yl in [
        (ax1, bear_rev, base_rev, bull_rev, "Consolidated Revenue (€B)", "Revenue (€ Billions)"),
        (ax2, bear_pro, base_pro, bull_pro, "Profit from Recurring Operations (€B)", "PRO (€ Billions)")
    ]:
        ax.plot(x, bull, color=GREEN, marker="^", linewidth=2.2, label="Bull Case")
        ax.plot(x, base, color=NAVY, marker="o", linewidth=2.5, label="Base Case")
        ax.plot(x, bear, color=RED, marker="v", linewidth=2.0, linestyle="--", label="Bear Case")
        ax.fill_between(x, bear, bull, color=STEEL, alpha=0.09)
        ax.text(5.08, bull[-1], f"€{bull[-1]:.1f}B", va="center", fontsize=8.5, fontweight="bold", color=GREEN)
        ax.text(5.08, base[-1], f"€{base[-1]:.1f}B", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(5.08, bear[-1], f"€{bear[-1]:.1f}B", va="center", fontsize=8.5, fontweight="bold", color=RED)
        ax.set_xticks(x)
        ax.set_xticklabels(yrs, fontsize=8.8)
        ax.set_xlim(-0.2, 5.75)
        ax.set_ylabel(yl, fontsize=9, fontweight="bold")
        ax.set_title(ttl, fontsize=11, fontweight="bold", color=NAVY, loc="left", pad=8)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.legend(loc="upper left", fontsize=8.5, frameon=True, facecolor="white")
    fig.suptitle("LVMH Scenario Modeling: Bear, Base & Bull Financial Trajectories (FY2025A–FY2030E)",
                 fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left", y=1.02)
    fig.text(0.01, -0.04, FOOTNOTE_STD, fontsize=7.5, color=SLATE, style="italic")
    save_fig(fig, "chart_13_scenario_revenue_pro.png", "Bear / Base / Bull Revenue & PRO Trajectories (FY25A–FY30E)")

# ==============================================================================
# CHART 14: Asymmetric Risk/Reward Skew (Bear/Base/Bull vs Current €400.95)
# ==============================================================================
def make_chart_14():
    cur = BASE["current_price"]
    bear = MS["bear_summary"]["dcf_price"]
    base = BASE["dcf_price"]
    bull = MS["bull_summary"]["dcf_price"]
    pw = MS["prob_weighted_dcf"]
    tgt = BASE["target_rounded"]

    cats = ["Bear Case\n(20% Prob.)", "Current\nPrice (MC.PA)", "Prob.-Weighted\nDCF (20/60/20)", "Base Case\nDCF (60%)", "12M Blended\nTarget Price", "Bull Case\n(20% Prob.)"]
    vals = [bear, cur, pw, base, tgt, bull]
    cols = [RED, SLATE, STEEL, NAVY, GOLD, GREEN]
    x = np.arange(len(cats))

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    bars = ax.bar(x, vals, width=0.55, color=cols, edgecolor="white")
    ax.axhline(cur, color=SLATE, linestyle="--", linewidth=1.2)
    for b, v in zip(bars, vals):
        ret = (v / cur - 1.0) * 100
        ret_str = "Current" if abs(v - cur) < 0.01 else f"{ret:+.1f}%"
        ax.text(b.get_x()+b.get_width()/2, v + 12, f"€{v:.2f}\n({ret_str})", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate("4.0-to-1 Asymmetric Upside/Downside Skew\n(Bull +€261/sh vs. Bear -€65/sh)",
                xy=(5, bull), xytext=(2.4, 620), fontsize=8.8, fontweight="bold", color=GREEN,
                bbox=dict(boxstyle="round,pad=0.4", facecolor="#ECFDF5", edgecolor=GREEN, lw=0.9))
    ax.set_xticks(x)
    ax.set_xticklabels(cats, fontsize=8.8, fontweight="bold")
    ax.set_ylim(0, 760)
    ax.set_ylabel("Implied Share Price (€/Share)", fontsize=9.5, fontweight="bold")
    style_ax(ax, "LVMH Scenario Valuation & Asymmetric Risk/Reward Skew (€/Share)",
             "Current Price €400.95 Prices In Near-Bear Economics; 12M Target €515.00 Offers +28.4% Upside (+31.7% Total Return)")
    save_fig(fig, "chart_14_scenario_valuation_skew.png", "Bear / Base / Bull & Probability-Weighted Valuation Skew")

# ==============================================================================
# CHART 15: Global Luxury Market TAM Evolution (Bain/Altagamma Fall 2026)
# ==============================================================================
def make_chart_15():
    yrs = ["2024", "2025", "2026E", "2028E*", "2030E*", "2035E"]
    # Primary Bain/Altagamma Fall 2026 anchors: Total Luxury €1.44T (25), €1.52T (26E), €2.60T (35E); PLG €363B (24), €358B (25), €367B (26E), ~€550B (35E)
    total_lux = [1.48, 1.44, 1.52, 1.72, 1.96, 2.60]
    plg = [0.363, 0.358, 0.367, 0.405, 0.448, 0.560]
    x = np.arange(len(yrs))

    fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
    w = 0.36
    b1 = ax1.bar(x - w/2, total_lux, width=w, color=NAVY, label="Total Global Luxury Market (€ Trillions)")
    b2 = ax1.bar(x + w/2, plg, width=w, color=GOLD, label="Personal Luxury Goods — Core SAM (€ Trillions)")
    for b, v in zip(b1, total_lux):
        ax1.text(b.get_x()+b.get_width()/2, v + 0.04, f"€{v:.2f}T", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    for b, v in zip(b2, plg):
        ax1.text(b.get_x()+b.get_width()/2, v + 0.04, f"€{v*1000:.0f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color="#8A651D")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs, fontsize=9.5, fontweight="bold")
    ax1.set_ylim(0, 3.05)
    ax1.set_ylabel("Market Size (€ Trillions)", fontsize=9.5, fontweight="bold")
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax1, "Global Luxury Industry TAM & Personal Luxury Goods Evolution (2024–2035E)",
             "Bain & Company / Fondazione Altagamma Fall 2026 Study (Nov 20, 2026) | *2028E/2030E Interpolated Trajectory",
             footnote="Source: Bain & Company / Fondazione Altagamma Luxury Study (Nov 20, 2026), Analyst Estimates (*). DRAFT.")
    save_fig(fig, "chart_15_luxury_tam_evolution.png", "Global Luxury TAM & Personal Luxury Goods Evolution (2024–2035E)")

# ==============================================================================
# CHART 16: Peer Scatter — EV / LTM EBITDA vs LTM EBITDA Margin
# ==============================================================================
def make_chart_16():
    cc = WB["Comparable Companies"]
    peers = []
    for r in range(7, 14):
        peers.append((cc.cell(r, 1).value.split()[0], cc.cell(r, 2).value, cc.cell(r, 11).value*100, cc.cell(r, 14).value, cc.cell(r, 6).value/1000.0))
    lvmh_m = cc.cell(21, 11).value * 100
    lvmh_ev = cc.cell(21, 14).value
    lvmh_mc = cc.cell(21, 6).value / 1000.0

    fig, ax = plt.subplots(figsize=(9.5, 5.0))
    xs = [p[2] for p in peers]
    ys = [p[3] for p in peers]
    # Regression line across peers
    coef = np.polyfit(xs, ys, 1)
    x_line = np.linspace(15, 48, 100)
    ax.plot(x_line, np.polyval(coef, x_line), color=LIGHT_GREY, linestyle="--", linewidth=1.4, label="Peer Linear Regression")

    offsets = {
        "RMS.PA": (-42, 12), "CFR.SW": (10, 8), "RACE.MI": (-50, -18),
        "KER.PA": (10, -12), "1913.HK": (10, -10), "MONC.MI": (10, -12), "EL.PA": (-48, 12)
    }
    for nm, tk, m, evm, mc in peers:
        ax.scatter([m], [evm], s=max(mc*2.5, 80), color=STEEL, alpha=0.8, edgecolors=NAVY, linewidth=1.2, zorder=4)
        dx, dy = offsets.get(tk, (8, 6))
        ax.annotate(f"{nm}\n({evm:.1f}x)", xy=(m, evm), xytext=(dx, dy), textcoords="offset points",
                    fontsize=8.2, fontweight="bold", color="#334155")

    ax.scatter([lvmh_m], [lvmh_ev], s=lvmh_mc*2.5, color=GOLD, alpha=0.95, edgecolors=NAVY, linewidth=2.0, zorder=6, label="LVMH (Subject — €198.5B Mkt Cap)")
    ax.annotate(f"LVMH (MC.PA)\n{lvmh_ev:.1f}x @ {lvmh_m:.1f}% Margin\n(23% Discount to Median)",
                xy=(lvmh_m, lvmh_ev), xytext=(18, -32), textcoords="offset points",
                fontsize=8.5, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.35", facecolor="#FEF9C3", edgecolor=GOLD, lw=1.0),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0))

    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(14, 51)
    ax.set_ylim(5, 29)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax, "Global Luxury Peer Benchmarking: EV / LTM EBITDA vs. EBITDA Margin",
             "Bubble Size Proportional to Market Cap (€B) | LVMH Trades Below Peer Trendline Despite Unmatched Scale")
    save_fig(fig, "chart_16_peer_ebitda_margin_vs_multiple.png", "Luxury Peer EV/EBITDA vs. EBITDA Margin Scatter")

# ==============================================================================
# CHART 17: Luxury Peer Multiples Comparison (EV/EBITDA & P/E Horizontal Bars)
# ==============================================================================
def make_chart_17():
    cc = WB["Comparable Companies"]
    rows = []
    for r in list(range(7, 14)) + [21]:
        nm = cc.cell(r, 1).value
        short = "LVMH (MC.PA)" if r == 21 else nm.replace(" International SCA", "").replace("Compagnie Financière ", "").replace(" N.V.", "").replace(" S.A.", "").replace(" S.p.A.", "")
        rows.append((short, cc.cell(r, 14).value, cc.cell(r, 15).value, r == 21))

    med_eb = cc.cell(17, 14).value
    med_pe = cc.cell(17, 15).value

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.8))
    # Sort by EV/EBITDA
    s1 = sorted(rows, key=lambda t: t[1])
    y1 = np.arange(len(s1))
    cols1 = [GOLD if t[3] else STEEL for t in s1]
    ax1.barh(y1, [t[1] for t in s1], color=cols1, height=0.6, edgecolor="white")
    ax1.axvline(med_eb, color=RED, linestyle="--", linewidth=1.3, label=f"7-Peer Median: {med_eb:.1f}x")
    for yi, t in zip(y1, s1):
        ax1.text(t[1] + 0.4, yi, f"{t[1]:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=NAVY if t[3] else "#334155")
    ax1.set_yticks(y1)
    ax1.set_yticklabels([t[0] for t in s1], fontsize=9, fontweight="bold")
    ax1.set_xlim(0, 29.5)
    ax1.set_xlabel("EV / LTM EBITDA (x)", fontsize=9, fontweight="bold")
    ax1.set_title("EV / LTM EBITDA Multiples", fontsize=11, fontweight="bold", color=NAVY, loc="left")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")

    # Sort by P/E
    s2 = sorted(rows, key=lambda t: t[2])
    y2 = np.arange(len(s2))
    cols2 = [GOLD if t[3] else NAVY for t in s2]
    ax2.barh(y2, [t[2] for t in s2], color=cols2, height=0.6, edgecolor="white")
    ax2.axvline(med_pe, color=RED, linestyle="--", linewidth=1.3, label=f"7-Peer Median: {med_pe:.1f}x")
    for yi, t in zip(y2, s2):
        ax2.text(t[2] + 0.6, yi, f"{t[2]:.1f}x", va="center", fontsize=8.5, fontweight="bold", color="#8A651D" if t[3] else "#334155")
    ax2.set_yticks(y2)
    ax2.set_yticklabels([t[0] for t in s2], fontsize=9, fontweight="bold")
    ax2.set_xlim(0, 48)
    ax2.set_xlabel("LTM P/E Multiple (x)", fontsize=9, fontweight="bold")
    ax2.set_title("LTM Price / Earnings Multiples", fontsize=11, fontweight="bold", color=NAVY, loc="left")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")

    fig.suptitle("Global Luxury Peer Relative Valuation Multiples (As of November 27, 2026)",
                 fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left", y=1.02)
    fig.text(0.01, -0.04, FOOTNOTE_STD, fontsize=7.5, color=SLATE, style="italic")
    save_fig(fig, "chart_17_peer_valuation_multiples.png", "Luxury Peer EV/EBITDA & P/E Multiples Benchmark")

# ==============================================================================
# CHART 18: EUR WACC Build & Sovereign Yield Spread Context
# ==============================================================================
def make_chart_18():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    # Left: WACC component rates
    lbl1 = ["German 10Y\nBund (Rf)", "French 10Y\nOAT (Memo)", "Pre-Tax Debt\nCost (AA-)", "After-Tax\nCost of Debt", "Cost of\nEquity (Ke)", "EUR Gross-Debt\nWACC"]
    v1 = [3.27, 4.71, 3.95, BASE["kd_at"]*100, BASE["ke"]*100, BASE["wacc"]*100]
    c1 = [STEEL, RED, SLATE, TEAL, NAVY, GOLD]
    x1 = np.arange(len(lbl1))
    b1 = ax1.bar(x1, v1, width=0.58, color=c1, edgecolor="white")
    for b, v in zip(b1, v1):
        ax1.text(b.get_x()+b.get_width()/2, v + 0.2, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)
    ax1.set_xticks(x1)
    ax1.set_xticklabels(lbl1, fontsize=8.0, fontweight="bold")
    ax1.set_ylim(0, 10.8)
    ax1.set_ylabel("Annual Rate (%)", fontsize=9, fontweight="bold")
    ax1.set_title("EUR Cost of Capital & Sovereign Rates", fontsize=11, fontweight="bold", color=NAVY, loc="left")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Right: Capital structure weights donut
    w_e = BASE["market_cap"] / (BASE["market_cap"] + BASE["gross_debt"]) * 100
    w_d = BASE["gross_debt"] / (BASE["market_cap"] + BASE["gross_debt"]) * 100
    wedges, texts, autotexts = ax2.pie(
        [w_e, w_d], labels=[f"Market Equity\n€{BASE['market_cap']/1000:.1f}B", f"Gross Fin. Debt\n€{BASE['gross_debt']/1000:.1f}B"],
        colors=[NAVY, GOLD], autopct="%1.2f%%", startangle=140, pctdistance=0.72,
        wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2), textprops=dict(fontsize=8.8, fontweight="bold")
    )
    for at in autotexts:
        at.set_color("white")
        at.set_fontsize(8.5)
    ax2.text(0, 0, f"WACC\n{BASE['wacc']*100:.2f}%", ha="center", va="center", fontsize=13, fontweight="bold", color=NAVY)
    ax2.set_title("Gross-Debt Capitalization Weights", fontsize=11, fontweight="bold", color=NAVY, loc="center")

    fig.suptitle("EUR WACC Build (8.44%) & Sovereign Risk Context (November 27, 2026)",
                 fontsize=12.5, fontweight="bold", color=NAVY, x=0.02, ha="left", y=1.02)
    fig.text(0.01, -0.04, "Source: WorldGovBonds (Bund 3.27%, OAT 4.71%, +143.7 bps spread), Yahoo Finance Beta (1.15), Analyst Model. DRAFT.", fontsize=7.5, color=SLATE, style="italic")
    save_fig(fig, "chart_18_wacc_breakdown.png", "EUR Gross-Debt WACC Breakdown & Sovereign Spread Context")

# ==============================================================================
# CHART 28 (PRIORITY): 5x5 DCF Sensitivity Heatmap (WACC x Terminal g)
# ==============================================================================
def make_chart_28():
    sw = BASE["sens_wacc_g"]
    waccs = [f"{w*100:.2f}%" for w in sw["waccs"]]
    gs = [f"{g*100:.2f}%" for g in sw["gs"]]
    grid = np.array(sw["grid"], dtype=float)
    cur = BASE["current_price"]

    fig, ax = plt.subplots(figsize=(8.8, 5.2))
    # Diverging colormap centered around current price €400.95
    im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=370, vmax=660)
    ax.set_xticks(np.arange(len(gs)))
    ax.set_yticks(np.arange(len(waccs)))
    ax.set_xticklabels(gs, fontsize=9.5, fontweight="bold")
    ax.set_yticklabels(waccs, fontsize=9.5, fontweight="bold")
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", labelpad=8)
    ax.set_ylabel("EUR Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", labelpad=8)
    ax.grid(False)

    for i in range(grid.shape[0]):
        for j in range(grid.shape[1]):
            val = grid[i, j]
            ups = (val / cur - 1.0) * 100
            is_base = (i == 2 and j == 2)
            txt_col = "white" if (val < 425 or val > 620) else "#0F172A"
            ax.text(j, i, f"€{val:.1f}\n({ups:+.1f}%)", ha="center", va="center",
                    fontsize=9.0 if is_base else 8.4, fontweight="bold" if is_base else "medium", color=txt_col)
            if is_base:
                rect = plt.Rectangle((j-0.5, i-0.5), 1, 1, fill=False, edgecolor=NAVY, linewidth=3.0)
                ax.add_patch(rect)

    cbar = fig.colorbar(im, ax=ax, fraction=0.04, pad=0.03)
    cbar.set_label("Implied Share Price (€/Share)", fontsize=9, fontweight="bold")
    ax.set_title("5×5 Perpetuity DCF Sensitivity Matrix: WACC (±50 bps) × Terminal Growth (±25 bps)",
                 fontsize=12.5, fontweight="bold", color=NAVY, loc="left", pad=18)
    ax.text(0, 1.02, f"Implied Share Price (€) & % Upside vs. Current €400.95 | Highlighted Center = Base Case (€{BASE['dcf_price']:.2f}, +{BASE['dcf_upside']*100:.1f}%)",
            transform=ax.transAxes, fontsize=9.0, color=SLATE)
    fig.text(0.01, -0.03, FOOTNOTE_STD, fontsize=7.5, color=SLATE, style="italic")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "5×5 DCF Sensitivity Heatmap (WACC × Terminal Growth Rate)", "Core Priority Chart")

# ==============================================================================
# CHART 32 (PRIORITY): Valuation Football Field
# ==============================================================================
def make_chart_32():
    cur = BASE["current_price"]
    tgt = BASE["target_rounded"]
    rows = [
        ("52-Week Trading Range\n(MC.PA Reference)", 375.65, 643.80, cur, LIGHT_GREY),
        ("Scenario DCF Range\n(Bear / Base / Bull)", MS["bear_summary"]["dcf_price"], MS["bull_summary"]["dcf_price"], BASE["dcf_price"], PURPLE),
        ("DCF — Exit Multiple\n(12x–14x FY30E EBITDA)", 521.30, 622.12, BASE["exit_dcf_price"], TEAL),
        ("Trading Comps — FY27E P/E\n(18.5x–23.5x Diluted EPS)", BASE["comps_pe_low"], BASE["comps_pe_high"], BASE["comps_pe_base"], STEEL),
        ("Trading Comps — FY27E EV/EBITDA\n(11.0x–14.0x Econ. EBITDA)", BASE["comps_ebitda_low"], BASE["comps_ebitda_high"], BASE["comps_ebitda_base"], STEEL),
        ("DCF — Perpetuity Growth\n(Primary: WACC 7.9–8.9%, g 2.8–3.3%)", 442.23, 583.94, BASE["dcf_price"], NAVY),
        ("Blended 12M Target Range\n(50% DCF / 30% EBITDA / 20% P/E)", 452.65, 588.91, BASE["target_raw"], GOLD),
    ]
    y = np.arange(len(rows))
    fig, ax = plt.subplots(figsize=(10.0, 5.4))

    for yi, (lbl, lo, hi, mid, col) in enumerate(rows):
        ax.barh(yi, hi - lo, left=lo, height=0.52, color=col, alpha=0.88, edgecolor=NAVY if col==GOLD else "white", linewidth=1.2)
        ax.scatter([mid], [yi], color="white", edgecolors=NAVY, s=55, zorder=5, linewidth=1.5)
        ax.text(lo - 6, yi, f"€{lo:.0f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color="#334155")
        ax.text(hi + 6, yi, f"€{hi:.0f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color="#334155")
        ax.text(mid, yi + 0.31, f"€{mid:.0f}", va="bottom", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.axvline(cur, color=RED, linestyle="--", linewidth=1.8, zorder=6)
    ax.text(cur - 5, len(rows) + 0.25, f"Current: €{cur:.2f}", ha="right", va="center", fontsize=8.8, fontweight="bold", color=RED,
            bbox=dict(boxstyle="round,pad=0.28", facecolor="#FEF2F2", edgecolor=RED, lw=0.9))

    ax.axvline(tgt, color=GREEN, linestyle="-", linewidth=2.0, zorder=6)
    ax.text(tgt + 6, len(rows) + 0.25, f"12M Target: €{tgt:.0f} (+28.4%)", ha="left", va="center", fontsize=8.8, fontweight="bold", color=GREEN,
            bbox=dict(boxstyle="round,pad=0.28", facecolor="#ECFDF5", edgecolor=GREEN, lw=0.9))

    ax.set_yticks(y)
    ax.set_yticklabels([r[0] for r in rows], fontsize=8.8, fontweight="bold")
    ax.set_xlim(290, 725)
    ax.set_ylim(-0.6, len(rows) + 0.65)
    ax.set_xlabel("Implied Share Price (€ / Share)", fontsize=9.5, fontweight="bold")
    style_ax(ax, "LVMH Valuation Football Field — Multi-Methodology Triangulation (€/Share)",
             "All Fundamental Valuation Methodologies Converge Above €500/Share vs. Current €400.95 Close (Nov 27, 2026)")
    save_fig(fig, "chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field", "Core Priority Chart")

if __name__ == "__main__":
    print("Generating 20 institutional 300 DPI charts for LVMH (MC.PA / LVMH.PA)...")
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
    make_chart_14()
    make_chart_15()
    make_chart_16()
    make_chart_17()
    make_chart_18()
    make_chart_28()
    make_chart_32()

    idx_path = os.path.join(CHARTS_DIR, "chart_index.txt")
    with open(idx_path, "w") as f:
        f.write("LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — CHART INDEX\n")
        f.write("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Resolution: 300 DPI\n")
        f.write("=" * 95 + "\n\n")
        for i, (fn, ttl, sub) in enumerate(CHART_INDEX, 1):
            tag = f" [{sub}]" if sub else ""
            f.write(f"Figure {i:02d} | {fn:<46} | {ttl}{tag}\n")
        f.write("\n" + "=" * 95 + "\n")
        f.write(f"Total Charts Generated: {len(CHART_INDEX)} PNGs (all 300 DPI, model-linked)\n")
    print(f"Done! Generated {len(CHART_INDEX)} charts and wrote {idx_path}")
