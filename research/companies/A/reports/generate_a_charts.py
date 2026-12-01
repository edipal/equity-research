#!/usr/bin/env python3
"""
Generate 20 publication-quality (300 DPI) institutional equity research charts
for Agilent Technologies, Inc. (NYSE: A) directly from verified SEC data,
Yahoo Finance history, and the LibreOffice-recalculated model_snapshot.json.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/A/data"
CHART_DIR = REPO_ROOT / "research/companies/A/reports/charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

SNAP = json.load(open(DATA_DIR / "model_snapshot.json"))
A_HIST = pd.read_csv(DATA_DIR / "A_price_history.csv")
SP_HIST = pd.read_csv(DATA_DIR / "SP500_price_history.csv")
A_HIST["Date"] = pd.to_datetime(A_HIST["Date"], utc=True).dt.tz_localize(None)
SP_HIST["Date"] = pd.to_datetime(SP_HIST["Date"], utc=True).dt.tz_localize(None)

# Institutional Palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
LIGHT_BLUE = "#8FAADC"
TEAL = "#2A9D8F"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
SLATE = "#64748B"
LIGHT_GREY = "#E2E8F0"
DARK_TEXT = "#1E293B"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.titlecolor": NAVY,
    "axes.labelsize": 10,
    "axes.labelcolor": DARK_TEXT,
    "xtick.color": DARK_TEXT,
    "ytick.color": DARK_TEXT,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#E2E8F0",
    "legend.fontsize": 8.5,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
})

PERIODS = SNAP["periods"]
SHORT_P = [p.replace("FY20", "FY") for p in PERIODS]
CUR_PX = SNAP["headline"]["current_price"]
TGT_PX = SNAP["headline"]["target_rounded"]

INDEX_LINES = []


def save_chart(fig, fname: str, title: str, source: str, category: str):
    fig.text(0.01, 0.008, f"Source: {source}  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color=SLATE, style="italic")
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.18)
    plt.close(fig)
    INDEX_LINES.append(f"{fname} | {category} | {title} | Source: {source}")
    print(f"Generated {fname}")


# 1. Stock Price vs S&P 500 (2-Year Relative Performance + Target Marker)
def make_chart_01():
    cutoff = A_HIST["Date"].max() - pd.DateOffset(years=2)
    a2 = A_HIST[A_HIST["Date"] >= cutoff].copy()
    s2 = SP_HIST[SP_HIST["Date"] >= cutoff].copy()
    m = pd.merge(a2[["Date", "Close"]], s2[["Date", "Close"]], on="Date", suffixes=("_A", "_SP"))
    m["SP_Rebased"] = m["Close_SP"] / m["Close_SP"].iloc[0] * m["Close_A"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(m["Date"], m["Close_A"], color=NAVY, lw=2.2, label=f"Agilent (NYSE: A) — Close: ${CUR_PX:.2f}")
    ax.plot(m["Date"], m["SP_Rebased"], color=SLATE, lw=1.4, ls="--", label="S&P 500 (Rebased to Agilent Start)")
    ax.axhline(TGT_PX, color=AMBER, lw=1.5, ls=":", label=f"12M Target Price: ${TGT_PX:.0f} (HOLD, -8.9%)")
    ax.fill_between(m["Date"], m["Close_A"], TGT_PX, where=(m["Close_A"] > TGT_PX), color=AMBER, alpha=0.07)

    # Annotate 52W Low and 52W High
    w52 = m[m["Date"] >= m["Date"].max() - pd.DateOffset(years=1)]
    hi_row = w52.loc[w52["Close_A"].idxmax()]
    lo_row = w52.loc[w52["Close_A"].idxmin()]
    ax.scatter([hi_row["Date"], lo_row["Date"]], [hi_row["Close_A"], lo_row["Close_A"]], color=[TEAL, CRIMSON], zorder=5, s=36)
    ax.annotate(f"52W High: $188.99\n(2026-11-24)", xy=(hi_row["Date"], hi_row["Close_A"]),
                xytext=(-118, 4), textcoords="offset points", fontsize=8, fontweight="bold", color=TEAL,
                bbox=dict(facecolor="white", alpha=0.85, edgecolor="none", pad=1),
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=0.9))
    ax.annotate(f"52W Low: $107.98\n(2026-05-20)", xy=(lo_row["Date"], lo_row["Close_A"]),
                xytext=(16, -6), textcoords="offset points", fontsize=8, fontweight="bold", color=CRIMSON,
                bbox=dict(facecolor="white", alpha=0.85, edgecolor="none", pad=1),
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=0.9))
    ax.set_ylim(92, 204)

    ax.set_title("Agilent Technologies (NYSE: A) — 2-Year Share Price vs. Rebased S&P 500", pad=10)
    ax.set_ylabel("Share Price (USD)")
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left")
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_01_stock_price_vs_sp500.png", "2-Year Share Price vs. S&P 500 & Target Price", "Yahoo Finance (2024-11 to 2026-11-27)", "Market Performance")


# 2. 10-Year Revenue Trajectory & YoY Growth
def make_chart_02():
    revs = [SNAP["is"]["revenue"][p] for p in PERIODS]
    grs = [None] + [SNAP["is"]["rev_growth"][p] * 100 for p in PERIODS[1:]]
    colors = [NAVY]*4 + [STEEL] + [LIGHT_BLUE]*5

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(PERIODS))
    bars = ax1.bar(x, revs, color=colors, width=0.62, edgecolor="white")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax1.text(4.65, max(revs)*0.97, "Explicit Forecast →", fontsize=8.5, color=SLATE, fontweight="bold")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 140, f"${v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_TEXT)
    ax1.set_ylabel("Net Revenue ($M)")
    ax1.set_ylim(0, max(revs)*1.18)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(SHORT_P, rotation=20)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], grs[1:], color=AMBER, marker="o", lw=2.0, markersize=5, label="YoY Growth (%)")
    for xi, gv in zip(x[1:], grs[1:]):
        ax2.text(xi, gv + 0.9, f"{gv:+.1f}%", ha="center", va="bottom", fontsize=7.5, color=AMBER, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", color=AMBER)
    ax2.set_ylim(-10, 16)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Consolidated Revenue Trajectory & YoY Growth (FY22A–FY31E, Base Case)", pad=10)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_02_revenue_trajectory_10yr.png", "10-Year Revenue Trajectory & YoY Growth", "SEC 10-K, Q4 FY26 Form 8-K, Analyst Model", "Financial Forecast")


# 3. CORE PRIORITY: Revenue by Segment Stacked Area (FY23A-FY31E)
def make_chart_03():
    p_seg = PERIODS[1:]  # FY23A..FY31E
    sp = [p.replace("FY20", "FY") for p in p_seg]
    ldg = [SNAP["segments"]["LDG"][p] for p in p_seg]
    acg = [SNAP["segments"]["ACG"][p] for p in p_seg]
    amg = [SNAP["segments"]["AMG"][p] for p in p_seg]
    x = np.arange(len(p_seg))

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.stackplot(x, acg, ldg, amg, labels=[
        "Agilent CrossLab Group (ACG — 41.1% FY26P)",
        "Life Sciences & Diagnostics Markets (LDG — 39.7% FY26P)",
        "Applied Markets Group (AMG — 19.2% FY26P)"
    ], colors=[NAVY, STEEL, TEAL], alpha=0.88)
    ax.axvline(3.5, color="white", ls="--", lw=1.4)
    ax.text(3.65, 9600, "Forecast →", fontsize=8.5, color=DARK_TEXT, fontweight="bold", bbox=dict(facecolor="white", alpha=0.8, edgecolor="none"))

    totals = [a + l + m for a, l, m in zip(acg, ldg, amg)]
    for xi, tot in zip(x, totals):
        ax.text(xi, tot + 170, f"${tot:,.0f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_TEXT)

    ax.set_title("Revenue by Reportable Segment — Post-FY25 Reorg Stacked Area (FY23A–FY31E)", pad=10)
    ax.set_ylabel("Segment Revenue ($M)")
    ax.set_ylim(0, max(totals)*1.16)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xticks(x)
    ax.set_xticklabels(sp, rotation=15)
    ax.grid(True, axis="y", alpha=0.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left")
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_03_revenue_by_segment.png", "Revenue by Reportable Segment (Stacked Area, FY23A–FY31E)", "FY25 Form 10-K Note 21, Q4 FY26 Form 8-K, Analyst Model", "Core Priority — Segments")


# 4. CORE PRIORITY: Revenue by Geography Stacked Bar + Country Mix
def make_chart_04():
    yrs = ["FY2023A", "FY2024A", "FY2025A"]
    amer = [2732, 2573, 2806]
    eur = [1754, 1770, 1923]
    apac = [2347, 2167, 2219]
    us = [2410, 2246, 2342]
    cn = [1383, 1217, 1224]
    row = [3040, 3047, 3382]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.3))
    x = np.arange(len(yrs))
    ax1.bar(x, amer, color=NAVY, width=0.55, label="Americas (40.4% FY25)")
    ax1.bar(x, eur, bottom=amer, color=STEEL, width=0.55, label="Europe (27.7% FY25)")
    ax1.bar(x, apac, bottom=np.array(amer)+np.array(eur), color=TEAL, width=0.55, label="Asia Pacific (31.9% FY25)")
    for i in range(len(yrs)):
        tot = amer[i] + eur[i] + apac[i]
        ax1.text(i, tot + 120, f"${tot:,}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
        ax1.text(i, amer[i]/2, f"${amer[i]:,}", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
        ax1.text(i, amer[i]+eur[i]/2, f"${eur[i]:,}", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
        ax1.text(i, amer[i]+eur[i]+apac[i]/2, f"${apac[i]:,}", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
    ax1.set_title("Revenue by Region ($M)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(yrs)
    ax1.set_ylim(0, 8200)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper center", fontsize=7.8)

    ax2.bar(x, us, color=NAVY, width=0.55, label="United States (33.7% FY25)")
    ax2.bar(x, cn, bottom=us, color=CRIMSON, width=0.55, label="China incl. HK (17.6% FY25)")
    ax2.bar(x, row, bottom=np.array(us)+np.array(cn), color=LIGHT_BLUE, width=0.55, label="Rest of World (48.7% FY25)")
    for i in range(len(yrs)):
        cn_pct = cn[i] / (us[i]+cn[i]+row[i]) * 100
        ax2.text(i, us[i]/2, f"${us[i]:,}", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
        ax2.text(i, us[i]+cn[i]/2, f"${cn[i]:,}\n({cn_pct:.1f}%)", ha="center", va="center", fontsize=7.5, color="white", fontweight="bold")
        ax2.text(i, us[i]+cn[i]+row[i]/2, f"${row[i]:,}", ha="center", va="center", fontsize=8, color=DARK_TEXT, fontweight="bold")
    ax2.set_title("Country Mix — China Share Compression ($M)")
    ax2.set_xticks(x)
    ax2.set_xticklabels(yrs)
    ax2.set_ylim(0, 8200)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.grid(True, axis="y")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper center", fontsize=7.8)

    fig.suptitle("Agilent Technologies — Geographic Revenue Disaggregation (FY23A–FY25A)", fontsize=12.5, fontweight="bold", color=NAVY, y=0.99)
    fig.tight_layout(rect=[0, 0.03, 1, 0.94])
    save_chart(fig, "chart_04_revenue_by_geography.png", "Revenue by Geography & Country Mix (Stacked Bar)", "FY25 Form 10-K Notes 4 & 21", "Core Priority — Geography")


# 5. Six End Markets Mix & 9M FY26 Growth
def make_chart_05():
    em = ["Pharma &\nBiopharma", "Chemicals &\nAdv. Mat.", "Diagnostics\n& Clinical", "Environ. &\nForensics", "Food", "Academia &\nGovt."]
    fy25 = [2507, 1561, 1029, 674, 637, 540]
    g9m = [10.6, 10.2, 11.8, 8.1, -0.2, -3.5]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
    y = np.arange(len(em))
    ax1.barh(y, fy25, color=NAVY, height=0.58)
    ax1.invert_yaxis()
    for yi, v in zip(y, fy25):
        ax1.text(v + 40, yi, f"${v:,}M ({v/6948*100:.1f}%)", va="center", fontsize=8, fontweight="bold")
    ax1.set_title("FY2025A Revenue by End Market ($M)")
    ax1.set_yticks(y)
    ax1.set_yticklabels(em)
    ax1.set_xlim(0, 3400)
    ax1.grid(True, axis="x")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    bar_c = [TEAL if v >= 0 else CRIMSON for v in g9m]
    ax2.barh(y, g9m, color=bar_c, height=0.58)
    ax2.invert_yaxis()
    ax2.axvline(0, color=DARK_TEXT, lw=0.9)
    for yi, v in zip(y, g9m):
        off = 0.4 if v >= 0 else -0.4
        ha = "left" if v >= 0 else "right"
        ax2.text(v + off, yi, f"{v:+.1f}%", va="center", ha=ha, fontsize=8.5, fontweight="bold", color=TEAL if v >= 0 else CRIMSON)
    ax2.set_title("9M FY2026 Reported YoY Growth (%)")
    ax2.set_yticks(y)
    ax2.set_yticklabels([""]*len(em))
    ax2.set_xlim(-7, 16)
    ax2.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.grid(True, axis="x")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("End-Market Disaggregation: Broad Growth Across Commercial Verticals, Low Academia Risk", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
    fig.tight_layout(rect=[0, 0.03, 1, 0.94])
    save_chart(fig, "chart_05_revenue_by_end_market.png", "Six End Markets Revenue Mix & 9M FY26 YoY Growth", "FY25 Form 10-K Note 4 & Q3 FY26 Form 10-Q Note 4", "End Markets")


# 6. Recurring Non-Instrumentation vs Instrumentation Share
def make_chart_06():
    lbls = ["FY2023A", "FY2024A", "FY2025A", "9M FY2026"]
    non_inst = [4091, 4156, 4521, 3592]
    inst = [2742, 2354, 2427, 1919]
    tot = [a + b for a, b in zip(non_inst, inst)]
    rec_pct = [a / t * 100 for a, t in zip(non_inst, tot)]
    inst_pct = [b / t * 100 for b, t in zip(inst, tot)]

    fig, ax = plt.subplots(figsize=(7.8, 4.2))
    x = np.arange(len(lbls))
    ax.bar(x, rec_pct, color=NAVY, width=0.52, label="Non-Instrumentation / Recurring (Consumables, Services, CDMO, Software)")
    ax.bar(x, inst_pct, bottom=rec_pct, color=LIGHT_BLUE, width=0.52, label="Instrumentation (LC, GC, MS, Spectroscopy)")
    for i in range(len(lbls)):
        ax.text(i, rec_pct[i]/2, f"{rec_pct[i]:.1f}%\n(${non_inst[i]:,}M)", ha="center", va="center", color="white", fontweight="bold", fontsize=9)
        ax.text(i, rec_pct[i]+inst_pct[i]/2, f"{inst_pct[i]:.1f}%\n(${inst[i]:,}M)", ha="center", va="center", color=DARK_TEXT, fontweight="bold", fontsize=9)
    ax.set_title("Revenue Quality Shift: Recurring Non-Instrumentation Reaches ~65.2% of Mix", pad=10)
    ax.set_ylabel("Share of Consolidated Revenue (%)")
    ax.set_ylim(0, 114)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(lbls)
    ax.legend(loc="upper center", ncol=1, fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_06_recurring_vs_instruments.png", "Recurring Non-Instrumentation vs. Instrumentation Revenue Share", "FY25 Form 10-K Note 4 & Q3 FY26 Form 10-Q Note 4", "Business Quality")


# 7. Segment Non-GAAP Operating Margins (FY23A-FY26P)
def make_chart_07():
    yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026P"]
    acg = [31.6, 33.7, 32.5, 33.1]
    amg = [26.0, 24.1, 22.9, 26.0]
    ldg = [24.2, 19.6, 19.7, 22.1]
    x = np.arange(len(yrs))
    w = 0.25

    fig, ax = plt.subplots(figsize=(8.0, 4.2))
    b1 = ax.bar(x - w, acg, width=w, color=NAVY, label="ACG (CrossLab — 33.1% FY26P)")
    b2 = ax.bar(x, amg, width=w, color=TEAL, label="AMG (Applied Markets — 26.0% FY26P)")
    b3 = ax.bar(x + w, ldg, width=w, color=STEEL, label="LDG (Life Sciences & Dx — 22.1% FY26P)")
    for bars in (b1, b2, b3):
        for b in bars:
            h = b.get_height()
            ax.text(b.get_x() + b.get_width()/2, h + 0.5, f"{h:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax.set_title("Segment Non-GAAP Operating Margin Inflection Across All 3 Groups (FY23A–FY26P)", pad=10)
    ax.set_ylabel("Segment Operating Margin (%)")
    ax.set_ylim(0, 40)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(yrs)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper right")
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_07_segment_margins_fy23_26.png", "Segment Non-GAAP Operating Margins (FY23A–FY26P)", "FY25 Form 10-K Note 21 & Q4 FY26 Form 8-K", "Segment Profitability")


# 8. 10-Year GAAP Gross, EBIT, EBITDA & Non-GAAP EBIT Margin Trajectory
def make_chart_08():
    gm = [SNAP["is"]["gross_margin"][p]*100 for p in PERIODS]
    ebit = [SNAP["is"]["ebit_margin"][p]*100 for p in PERIODS]
    ebitda = [SNAP["is"]["ebitda_margin"][p]*100 for p in PERIODS]
    ngeb = [SNAP["is"]["ng_ebit_margin"][p]*100 for p in PERIODS]
    x = np.arange(len(PERIODS))

    fig, ax = plt.subplots(figsize=(8.4, 4.4))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.2, label="GAAP Gross Margin (%)")
    ax.plot(x, ebitda, color=TEAL, marker="s", lw=2.0, label="GAAP EBITDA Margin (%)")
    ax.plot(x, ngeb, color=AMBER, marker="^", lw=1.8, ls="--", label="Non-GAAP Operating Margin (%) [Memo]")
    ax.plot(x, ebit, color=STEEL, marker="D", lw=2.2, label="GAAP Operating (EBIT) Margin (%)")
    ax.axvline(4.5, color=SLATE, ls=":", lw=1.1)
    for idx in [0, 4, 5, 9]:
        ax.text(idx, gm[idx]+1.2, f"{gm[idx]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(idx, ebit[idx]-2.8, f"{ebit[idx]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=STEEL)
    ax.set_title("Ignite Operating System Margin Expansion Trajectory (FY22A–FY31E)", pad=10)
    ax.set_ylabel("Margin (% of Net Revenue)")
    ax.set_ylim(14, 64)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(SHORT_P, rotation=18)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="center left", ncol=2, fontsize=8)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_08_gross_operating_margin_expansion.png", "10-Year Margin Expansion Trajectory (FY22A–FY31E)", "SEC 10-K, Q4 FY26 Form 8-K, Analyst Model", "Profitability")


# 9. FY2026P GAAP-to-Non-GAAP Operating Income Bridge (Waterfall)
def make_chart_09():
    steps = ["GAAP EBIT\n(Ex-Tariff)", "Tariff\nRefunds", "GAAP EBIT\n(Reported)", "Ignite\nTransform.", "Intangible\nAmort.", "Restruct.\n& M&A", "Other\nAdj.", "Non-GAAP\nEBIT"]
    vals = [1661, 44, 1705, 124, 86, 85, 68, 2068]
    bottoms = [0, 1661, 0, 1705, 1829, 1915, 2000, 0]
    heights = [1661, 44, 1705, 124, 86, 85, 68, 2068]
    colors = [STEEL, AMBER, NAVY, LIGHT_BLUE, LIGHT_BLUE, LIGHT_BLUE, LIGHT_BLUE, TEAL]

    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    x = np.arange(len(steps))
    bars = ax.bar(x, heights, bottom=bottoms, color=colors, width=0.58, edgecolor="white")
    for i, (h, b) in enumerate(zip(heights, bottoms)):
        top = b + h
        lbl = f"${h:,}M" if i in (0, 2, 7) else f"+${h:,}M"
        ax.text(i, top + 30, lbl, ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_TEXT)
    ax.text(2, 850, "22.6%\nMargin", ha="center", color="white", fontweight="bold", fontsize=8.5)
    ax.text(7, 1000, "27.4%\nMargin", ha="center", color="white", fontweight="bold", fontsize=8.5)
    ax.set_title("FY2026P GAAP to Non-GAAP Operating Income Bridge ($M) — SBC ($135M) Remains Expensed", pad=10)
    ax.set_ylabel("USD Millions")
    ax.set_ylim(0, 2380)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xticks(x)
    ax.set_xticklabels(steps, fontsize=8.2)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_09_gaap_vs_nongaap_ebit_bridge.png", "FY2026P GAAP-to-Non-GAAP Operating Income Bridge", "Q4 FY26 Form 8-K Exhibit 99.1 (filed 2026-11-23)", "Earnings Quality")


# 10. 10-Year GAAP vs Non-GAAP Diluted EPS + FY27 Guidance Band
def make_chart_10():
    gaap = [SNAP["is"]["gaap_eps"][p] for p in PERIODS]
    ng = [SNAP["is"]["ng_eps"][p] for p in PERIODS]
    x = np.arange(len(PERIODS))
    w = 0.36

    fig, ax = plt.subplots(figsize=(8.4, 4.3))
    b1 = ax.bar(x - w/2, gaap, width=w, color=NAVY, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x + w/2, ng, width=w, color=TEAL, label="Non-GAAP Diluted EPS ($ — Memo)")
    ax.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    # Highlight FY27 guidance range
    ax.plot([5+w/2-0.22, 5+w/2+0.22], [6.73, 6.73], color=AMBER, lw=2.2)
    ax.plot([5+w/2-0.22, 5+w/2+0.22], [6.86, 6.86], color=AMBER, lw=2.2)
    ax.annotate("FY27 Mgmt Guide\n$6.73–$6.86", xy=(5+w/2, 6.86), xytext=(3.6, 8.6),
                fontsize=8, fontweight="bold", color=AMBER, arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.0))
    for i in [0, 3, 4, 5, 9]:
        ax.text(i - w/2, gaap[i]+0.15, f"${gaap[i]:.2f}", ha="center", fontsize=7.3, fontweight="bold", color=NAVY)
        ax.text(i + w/2, ng[i]+0.15, f"${ng[i]:.2f}", ha="center", fontsize=7.3, fontweight="bold", color=TEAL)
    ax.set_title("Diluted EPS Growth: GAAP vs. Non-GAAP Trajectory (FY22A–FY31E, Base Case)", pad=10)
    ax.set_ylabel("Diluted EPS (USD)")
    ax.set_ylim(0, 11.6)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax.set_xticks(x)
    ax.set_xticklabels(SHORT_P, rotation=18)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left")
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_10_eps_trajectory_gaap_vs_nongaap.png", "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY22A–FY31E)", "SEC 10-K, Q4 FY26 Form 8-K, Analyst Model", "Earnings Forecast")


# 11. FCF, CapEx & FCF Conversion
def make_chart_11():
    fcf = [SNAP["cf"]["fcf"][p] for p in PERIODS]
    capex = [abs(SNAP["cf"]["capex"][p]) for p in PERIODS]
    conv = [SNAP["cf"]["fcf_conversion"][p]*100 for p in PERIODS]
    x = np.arange(len(PERIODS))

    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    ax1.bar(x, fcf, color=NAVY, width=0.55, label="Free Cash Flow ($M)")
    ax1.bar(x, capex, bottom=fcf, color=LIGHT_BLUE, width=0.55, label="Capital Expenditures ($M)  [Total Bar = CFO]")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    for xi, v in zip(x, fcf):
        ax1.text(xi, v/2, f"${v:,.0f}", ha="center", va="center", color="white", fontsize=7.5, fontweight="bold")
    ax1.set_ylabel("USD Millions (CFO = FCF + CapEx)")
    ax1.set_ylim(0, 3450)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(SHORT_P, rotation=18)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, conv, color=AMBER, marker="o", lw=2.0, label="FCF Conversion (FCF / GAAP NI)")
    ax2.axhline(100, color=AMBER, ls=":", lw=0.9, alpha=0.7)
    ax2.set_ylabel("FCF / GAAP Net Income (%)", color=AMBER)
    ax2.set_ylim(40, 145)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Cash Flow Generation: CFO, CapEx, Free Cash Flow & Conversion (FY22A–FY31E)", pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_11_fcf_and_conversion.png", "Free Cash Flow, CapEx & Net Income Conversion (FY22A–FY31E)", "SEC 10-K, Q4 FY26 Form 8-K, Analyst Model", "Cash Flow")


# 12. 5-Year Capital Allocation Deployment (FY22A-FY26P)
def make_chart_12():
    yrs = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026P"]
    capex = [291, 298, 378, 407, 354]
    ma = [52, 51, 862, 0, 951]  # BIOVECTRA FY24, Biocare FY26
    bb = [1139, 575, 1150, 425, 323]
    div = [250, 265, 274, 282, 288]
    x = np.arange(len(yrs))

    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    ax.bar(x, bb, color=NAVY, width=0.55, label=f"Share Repurchases (5Y: ${sum(bb):,}M)")
    ax.bar(x, ma, bottom=bb, color=AMBER, width=0.55, label=f"Acquisitions — BIOVECTRA & Biocare (5Y: ${sum(ma):,}M)")
    ax.bar(x, capex, bottom=np.array(bb)+np.array(ma), color=STEEL, width=0.55, label=f"CapEx (5Y: ${sum(capex):,}M)")
    ax.bar(x, div, bottom=np.array(bb)+np.array(ma)+np.array(capex), color=TEAL, width=0.55, label=f"Cash Dividends (5Y: ${sum(div):,}M)")
    for i in range(len(yrs)):
        tot = bb[i] + ma[i] + capex[i] + div[i]
        ax.text(i, tot + 55, f"${tot:,}M", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_title("5-Year Capital Allocation Mix: $8.6B Deployed Across Buybacks, Strategic M&A, CapEx & Dividends", pad=10)
    ax.set_ylabel("Capital Deployed ($M)")
    ax.set_ylim(0, 3150)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xticks(x)
    ax.set_xticklabels(yrs)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper right", fontsize=8)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_12_capital_allocation_waterfall.png", "5-Year Capital Allocation Deployment (FY22A–FY26P)", "SEC 10-K & Q4 FY26 Form 8-K Statements of Cash Flows", "Capital Allocation")


# 13. Balance Sheet De-Leveraging Trajectory
def make_chart_13():
    debt = [SNAP["bs"]["total_debt"][p] for p in PERIODS]
    cash = [SNAP["bs"]["cash"][p] for p in PERIODS]
    nlev = [SNAP["bs"]["net_lev"][p] for p in PERIODS]
    x = np.arange(len(PERIODS))
    w = 0.36

    fig, ax1 = plt.subplots(figsize=(8.4, 4.3))
    ax1.bar(x - w/2, debt, width=w, color=NAVY, label="Total Gross Debt ($M)")
    ax1.bar(x + w/2, cash, width=w, color=TEAL, label="Cash & Cash Equivalents ($M)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_ylabel("USD Millions")
    ax1.set_ylim(0, 8200)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xticks(x)
    ax1.set_xticklabels(SHORT_P, rotation=18)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False)

    ax2 = ax1.twinx()
    ax2.plot(x, nlev, color=CRIMSON, marker="D", lw=2.0, label="Net Debt / GAAP EBITDA (x)")
    ax2.axhline(0, color=DARK_TEXT, lw=0.8, ls=":")
    for idx in [0, 2, 4, 5, 9]:
        ax2.text(idx, nlev[idx]+0.12, f"{nlev[idx]:.2f}x", ha="center", fontsize=7.8, fontweight="bold", color=CRIMSON)
    ax2.set_ylabel("Net Leverage (Net Debt / EBITDA)", color=CRIMSON)
    ax2.set_ylim(-1.8, 2.0)
    ax2.spines["top"].set_visible(False)

    ax1.set_title("Fortress Balance Sheet: Transitioning to Net Cash by FY2028E Post-Biocare Financing", pad=10)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1+h2, l1+l2, loc="upper left", fontsize=8)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_13_balance_sheet_leverage_profile.png", "Gross Debt, Cash & Net Leverage Trajectory (FY22A–FY31E)", "SEC 10-K, Q4 FY26 Form 8-K, Analyst Model", "Balance Sheet")


# 14. Senior Unsecured Notes Maturity Schedule
def make_chart_14():
    yrs = ["2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034"]
    prin = [600, 0, 500, 500, 850, 600, 0, 600]
    cpns = ["4.20%", "", "2.75%", "2.10%", "2.30%", "4.90%\n(Biocare)", "", "4.75%"]
    cols = [AMBER if y == "2027" else (TEAL if y == "2032" else NAVY) for y in yrs]

    fig, ax = plt.subplots(figsize=(8.0, 4.1))
    bars = ax.bar(yrs, prin, color=cols, width=0.58)
    for b, p, c in zip(bars, prin, cpns):
        if p > 0:
            ax.text(b.get_x() + b.get_width()/2, p + 25, f"${p}M\n{c}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_TEXT)
    ax.set_title("Senior Unsecured Notes Maturity Tower ($3,650M Principal | 3.42% Weighted Avg Coupon)", pad=10)
    ax.set_ylabel("Principal Maturing ($M)")
    ax.set_ylim(0, 1080)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.text(0.02, 0.88, "Amber = Current maturity ($600M Sep 2027; modeled retired via cash)\nTeal = Newly issued June 2026 4.90% Senior Notes ($600M, Biocare)",
            transform=ax.transAxes, fontsize=8, bbox=dict(facecolor="#F8FAFC", edgecolor="#CBD5E1"))
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_14_debt_maturity_schedule.png", "Senior Unsecured Notes Maturity Tower (2027–2034)", "FY25 Form 10-K, Q3 FY26 10-Q Note 16, Jun 25 2026 8-K", "Credit Profile")


# 15. ROIC vs WACC Economic Spread
def make_chart_15():
    roic = [SNAP["bs"]["roic"][p]*100 for p in PERIODS]
    roe = [SNAP["bs"]["roe"][p]*100 for p in PERIODS]
    wacc_val = SNAP["wacc"]["wacc"]*100
    x = np.arange(len(PERIODS))

    fig, ax = plt.subplots(figsize=(8.2, 4.2))
    ax.plot(x, roic, color=NAVY, marker="o", lw=2.3, label="Return on Invested Capital (ROIC %)")
    ax.plot(x, roe, color=STEEL, marker="s", lw=1.8, ls="--", label="Return on Equity (ROE %)")
    ax.axhline(wacc_val, color=CRIMSON, lw=1.8, ls=":", label=f"WACC ({wacc_val:.2f}%)")
    ax.fill_between(x, roic, wacc_val, where=(np.array(roic) > wacc_val), color=TEAL, alpha=0.14, label="Positive ROIC–WACC Economic Spread")
    for idx in [0, 4, 5, 9]:
        ax.text(idx, roic[idx]+0.8, f"{roic[idx]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_title("Durable Value Creation: ROIC Consistently Exceeds WACC by +550 to +1,330 bps", pad=10)
    ax.set_ylabel("Return / Cost of Capital (%)")
    ax.set_ylim(5, 29)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xticks(x)
    ax.set_xticklabels(SHORT_P, rotation=18)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower right", fontsize=8)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_15_roic_vs_wacc_spread.png", "ROIC & ROE vs. WACC Economic Value Spread (FY22A–FY31E)", "SEC 10-K, Q4 FY26 Form 8-K, Analyst Model", "Capital Efficiency")


# 16. Peer Scatter: EV/LTM EBITDA vs LTM EBITDA Margin
def make_chart_16():
    peers = SNAP["comps"]["peers"]
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    xs = [p["ebitda_mgn"]*100 for p in peers]
    ys = [p["ev_ebitda"] for p in peers]
    sizes = [max(60, np.sqrt(p["mcap"])*0.55) for p in peers]
    ax.scatter(xs, ys, s=sizes, color=STEEL, alpha=0.72, edgecolor=NAVY, lw=1.1, label="Life Sciences Tools Peers (8)")
    for p, x, y in zip(peers, xs, ys):
        off = (6, 4) if p["ticker"] not in ("DHR", "BIO") else (6, -10)
        ax.annotate(p["ticker"], (x, y), xytext=off, textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK_TEXT)

    # Plot Agilent
    a_x = SNAP["is"]["ebitda_margin"]["FY2026P"]*100
    a_y = SNAP["comps"]["agilent"]["ev_ebitda"]
    ax.scatter([a_x], [a_y], s=190, color=AMBER, marker="*", edgecolor=DARK_TEXT, lw=1.0, zorder=6, label=f"Agilent (A): {a_x:.1f}% Mgn, {a_y:.1f}x EV/EBITDA")
    ax.annotate("A (Agilent)", (a_x, a_y), xytext=(-58, 8), textcoords="offset points", fontsize=9, fontweight="bold", color=AMBER)

    # Trendline
    z = np.polyfit(xs, ys, 1)
    xline = np.linspace(14, 34, 50)
    ax.plot(xline, np.polyval(z, xline), color=SLATE, ls="--", lw=1.2, label="Peer Regression Line")

    ax.set_title("Relative Valuation vs. Profitability: EV / LTM EBITDA vs. LTM EBITDA Margin", pad=10)
    ax.set_xlabel("LTM EBITDA Margin (%)")
    ax.set_ylabel("EV / LTM EBITDA (x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(13, 35)
    ax.set_ylim(16, 32)
    ax.grid(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower right", fontsize=8)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_16_peer_ev_ebitda_vs_margin.png", "Peer Regression: EV/EBITDA vs. EBITDA Margin", "Yahoo Finance & SEC Filings (as of 2026-11-27)", "Peer Comps")


# 17. Peer Multiples Bar Comparison (EV/EBITDA & NTM P/E)
def make_chart_17():
    peers = SNAP["comps"]["peers"]
    all_names = [p["ticker"] for p in peers] + ["A"]
    eb_vals = [p["ev_ebitda"] for p in peers] + [SNAP["comps"]["agilent"]["ev_ebitda"]]
    pe_vals = [p["ntm_pe"] for p in peers] + [SNAP["comps"]["agilent"]["ntm_pe"]]
    med_eb = SNAP["comps"]["median"]["ev_ebitda"]
    med_pe = SNAP["comps"]["median"]["ntm_pe"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.3))
    # Sort by EV/EBITDA
    ord1 = np.argsort(eb_vals)[::-1]
    n1 = [all_names[i] for i in ord1]
    v1 = [eb_vals[i] for i in ord1]
    c1 = [AMBER if nm == "A" else NAVY for nm in n1]
    y = np.arange(len(n1))
    ax1.barh(y, v1, color=c1, height=0.6)
    ax1.invert_yaxis()
    ax1.axvline(med_eb, color=CRIMSON, ls="--", lw=1.4, label=f"Peer Median: {med_eb:.1f}x")
    for yi, v in zip(y, v1):
        ax1.text(v + 0.4, yi, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax1.set_title("EV / LTM EBITDA (x)")
    ax1.set_yticks(y)
    ax1.set_yticklabels(n1, fontweight="bold")
    ax1.set_xlim(0, 34)
    ax1.grid(True, axis="x")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="lower right", fontsize=8)

    ord2 = np.argsort(pe_vals)[::-1]
    n2 = [all_names[i] for i in ord2]
    v2 = [pe_vals[i] for i in ord2]
    c2 = [AMBER if nm == "A" else STEEL for nm in n2]
    ax2.barh(y, v2, color=c2, height=0.6)
    ax2.invert_yaxis()
    ax2.axvline(med_pe, color=CRIMSON, ls="--", lw=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for yi, v in zip(y, v2):
        ax2.text(v + 0.5, yi, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
    ax2.set_title("Forward NTM P/E (Non-GAAP, x)")
    ax2.set_yticks(y)
    ax2.set_yticklabels(n2, fontweight="bold")
    ax2.set_xlim(0, 43)
    ax2.grid(True, axis="x")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="lower right", fontsize=8)

    fig.suptitle("Life Sciences Tools Peer Valuation Benchmarking (Amber = Agilent, As of 2026-11-27)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
    fig.tight_layout(rect=[0, 0.03, 1, 0.94])
    save_chart(fig, "chart_17_peer_valuation_multiples.png", "Peer Valuation Multiples: EV/EBITDA & NTM P/E", "Yahoo Finance & Analyst Model (as of 2026-11-27)", "Peer Comps")


# 18. DCF Exit Multiple Valuation Bridge
def make_chart_18():
    d = SNAP["dcf"]
    h = SNAP["headline"]
    pv_u = d["pv_ufcf"]
    pv_tv = d["emm_pv_tv"]
    ev = d["emm_ev"]
    debt = -h["gross_debt_m"]
    cash_inv = h["cash_m"] + h["lt_inv_m"]
    eq = ev + debt + cash_inv

    steps = ["PV of\nFY27–31 UFCF", "PV of Exit TV\n(21.0x EBITDA)", "Implied\nEV", "Less:\nGross Debt", "Plus: Cash\n& LT Inv.", "Implied\nEquity Value"]
    bottoms = [0, pv_u, 0, ev + debt, ev + debt, 0]
    heights = [pv_u, pv_tv, ev, abs(debt), cash_inv, eq]
    colors = [STEEL, NAVY, TEAL, CRIMSON, LIGHT_BLUE, AMBER]

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(steps))
    ax.bar(x, heights, bottom=bottoms, color=colors, width=0.56, edgecolor="white")
    lbls = [f"${pv_u:,.0f}M", f"+${pv_tv:,.0f}M", f"${ev:,.0f}M", f"-${abs(debt):,.0f}M", f"+${cash_inv:,.0f}M", f"${eq:,.0f}M\n(${d['emm_price']:.2f}/sh)"]
    tops = [pv_u, ev, ev, ev, eq, eq]
    for i, (t, lb) in enumerate(zip(tops, lbls)):
        ax.text(i, t + 900, lb, ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_TEXT)
    ax.set_title("DCF Exit Multiple Valuation Bridge (WACC 9.69% | 21.0x FY31E EBITDA | EOY t=5.0)", pad=10)
    ax.set_ylabel("USD Millions")
    ax.set_ylim(0, 58000)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xticks(x)
    ax.set_xticklabels(steps, fontsize=8.5)
    ax.grid(True, axis="y")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout(rect=[0, 0.03, 1, 1])
    save_chart(fig, "chart_18_dcf_ufcf_and_ev_bridge.png", "DCF Exit Multiple Enterprise-to-Equity Valuation Bridge", "Analyst Financial Model (A_Financial_Model_2026-11-30.xlsx)", "DCF Valuation")


# 19. CORE PRIORITY (chart_28): Dual 5x5 DCF Sensitivity Heatmap (Float Formatting!)
def make_chart_28():
    d = SNAP["dcf"]
    wacc_lbls = [f"{w*100:.2f}%" for w in d["sens_pgm_wacc"]]
    mult_lbls = [f"{m:.0f}x" for m in d["sens_emm_mult"]]
    tg_lbls = [f"{g*100:.2f}%" for g in d["sens_pgm_tg"]]
    grid_emm = np.array(d["sens_emm_grid"], dtype=float)
    grid_pgm = np.array(d["sens_pgm_grid"], dtype=float)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    for ax, mat, xlbls, title, xtitle in [
        (ax1, grid_emm, mult_lbls, "Exit Multiple DCF ($/sh)\nWACC vs. FY31E Exit EV/EBITDA", "Exit EV/EBITDA Multiple"),
        (ax2, grid_pgm, tg_lbls, "Perpetuity Growth DCF ($/sh)\nWACC vs. Terminal Growth (g)", "Perpetuity Terminal Growth (g)"),
    ]:
        im = ax.imshow(mat, cmap="RdYlGn", aspect="auto", vmin=mat.min()*0.95, vmax=mat.max()*1.05)
        ax.set_xticks(np.arange(len(xlbls)))
        ax.set_yticks(np.arange(len(wacc_lbls)))
        ax.set_xticklabels(xlbls, fontweight="bold")
        ax.set_yticklabels(wacc_lbls, fontweight="bold")
        ax.set_xlabel(xtitle)
        ax.set_ylabel("WACC (%)")
        ax.set_title(title, fontsize=10.5, fontweight="bold", color=NAVY, pad=8)
        for i in range(mat.shape[0]):
            for j in range(mat.shape[1]):
                val = mat[i, j]
                is_c = (i == 2 and j == 2)
                ax.text(j, i, f"${val:.2f}", ha="center", va="center",
                        fontsize=8.5, fontweight="bold" if is_c else "normal",
                        color="black",
                        bbox=dict(facecolor="white", edgecolor=NAVY, lw=1.6, pad=1.8) if is_c else None)
    fig.suptitle(f"DCF 2-Way Sensitivity Heatmaps (Center Highlighted = Base Case | Current Price: ${CUR_PX:.2f})", fontsize=11.5, fontweight="bold", color=NAVY, y=0.99)
    fig.tight_layout(rect=[0, 0.03, 1, 0.93])
    save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF 2-Way Sensitivity Heatmaps (Exit Multiple & Perpetuity Growth)", "Analyst Financial Model (DCF Tab Rows 58–71)", "Core Priority — Valuation")


# 20. CORE PRIORITY (chart_32): Valuation Football Field
def make_chart_32():
    vm = SNAP["valuation_methods"]
    h = SNAP["headline"]
    rows = [
        ("52-Week Trading Range\n(May–Nov 2026)", h["week52_low"], h["week52_high"], CUR_PX, SLATE),
        ("DCF — Perpetuity Growth\n(g 2.5%–3.5%, 10% Wt)", vm[1]["low"], vm[1]["high"], vm[1]["mid"], LIGHT_BLUE),
        ("DCF — Exit Multiple\n(17x–25x EBITDA, 45% Wt)", vm[0]["low"], vm[0]["high"], vm[0]["mid"], NAVY),
        ("Comps — EV / FY27E EBITDA\n(20.0x–25.5x, 25% Wt)", vm[2]["low"], vm[2]["high"], vm[2]["mid"], STEEL),
        ("Comps — FY27E Non-GAAP P/E\n(24.6x–32.0x IQR, 20% Wt)", vm[3]["low"], vm[3]["high"], vm[3]["mid"], TEAL),
        ("Bear / Base / Bull\nScenario Range", h["bear_target"], h["bull_target"], h["base_target"], AMBER),
    ]

    fig, ax = plt.subplots(figsize=(8.6, 4.7))
    y = np.arange(len(rows))
    for i, (lbl, lo, hi, mid, col) in enumerate(rows):
        ax.barh(i, hi - lo, left=lo, height=0.48, color=col, alpha=0.85, edgecolor=DARK_TEXT, lw=0.7)
        ax.scatter([mid], [i], color="white", edgecolor=DARK_TEXT, s=46, zorder=5)
        ax.text(lo - 2.2, i, f"${lo:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=DARK_TEXT)
        ax.text(hi + 2.2, i, f"${hi:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=DARK_TEXT)
        ax.text(mid, i - 0.33, f"${mid:.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=DARK_TEXT)

    ax.axvline(CUR_PX, color=CRIMSON, lw=1.8, ls="--", label=f"Current Share Price: ${CUR_PX:.2f} (2026-11-27)")
    ax.axvline(TGT_PX, color=NAVY, lw=2.0, ls="-", label=f"12M Blended Target: ${TGT_PX:.0f} (HOLD, -8.9%)")

    ax.invert_yaxis()
    ax.set_yticks(y)
    ax.set_yticklabels([r[0] for r in rows], fontsize=8.8, fontweight="bold")
    ax.set_xlabel("Implied Equity Value Per Share (USD)")
    ax.set_xlim(65, 240)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Agilent Technologies (NYSE: A) — Valuation Football Field & Price Target Summary", pad=28)
    ax.grid(True, axis="x")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, fontsize=8.5)
    fig.tight_layout(rect=[0, 0.03, 1, 0.96])
    save_chart(fig, "chart_32_valuation_football_field.png", "Valuation Football Field Across Methodologies & Scenarios", "Analyst Financial Model & Yahoo Finance (2026-11-27)", "Core Priority — Valuation")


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
    make_chart_14()
    make_chart_15()
    make_chart_16()
    make_chart_17()
    make_chart_18()
    make_chart_28()
    make_chart_32()

    idx_path = CHART_DIR / "chart_index.txt"
    header = [
        "AGILENT TECHNOLOGIES, INC. (NYSE: A) — CHART INDEX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Market Close: 2026-11-27",
        f"Total Charts Generated: {len(INDEX_LINES)} (all 300 DPI PNGs; 4/4 Core Priority Charts included)",
        "Omitted Undisclosed Charts: SaaS ARR/cohort retention, customer LTV/CAC, and private funding rounds are N/A (not disclosed / non-SaaS analytical instruments issuer).",
        "-" * 110,
    ]
    idx_path.write_text("\n".join(header + INDEX_LINES) + "\n", encoding="utf-8")
    print(f"\nWrote {idx_path} with {len(INDEX_LINES)} charts.")
