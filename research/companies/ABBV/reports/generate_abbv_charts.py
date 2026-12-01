#!/usr/bin/env python3
"""
Task 4: Chart Generation for AbbVie Inc. (NYSE: ABBV) Initiating Coverage
Generates 20 institutional-grade 300 DPI PNG charts + chart_index.txt directly from
model_snapshot.json (LibreOffice-recalculated Excel model) and verified yfinance CSVs.
Includes all 4 Core Priority Charts: chart_03, chart_04, chart_28, chart_32.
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
import seaborn as sns

# Paths
REPO_ROOT = Path(__file__).resolve().parents[4]
ABBV_DIR = REPO_ROOT / "research" / "companies" / "ABBV"
DATA_DIR = ABBV_DIR / "data"
CHARTS_DIR = ABBV_DIR / "reports" / "charts"
CHARTS_DIR.mkdir(parents=True, exist_ok=True)

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())
META = SNAP["meta"]

# Institutional Color Palette (Navy / Slate / Steel / Teal / Accent)
NAVY = "#1F4E79"
STEEL = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
TEAL = "#2B8CBE"
SLATE = "#595959"
GRAY = "#A6A6A6"
AMBER = "#C55A11"
CRIMSON = "#C00000"
GREEN = "#38761D"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
})

FY_PERIODS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
FY_LABELS  = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
FCST_X = 4.5  # vertical separator between FY25A and FY26E


def get_series(dct: dict, scale: float = 1.0) -> list[float]:
    return [dct[p] / scale for p in FY_PERIODS]


def add_footer(fig, source_text: str) -> None:
    fig.text(0.01, -0.02, f"Source: {source_text} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#555555", style="italic")


def save_fig(fig, filename: str) -> None:
    out = CHARTS_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"Saved {filename} ({out.stat().st_size:,} bytes)")


def make_all_charts() -> list[tuple[str, str, str]]:
    manifest: list[tuple[str, str, str]] = []

    # ------------------------------------------------------------------
    # CHART 01: 3-Year Stock Price Performance vs. S&P 500 & XLV
    # ------------------------------------------------------------------
    abbv = pd.read_csv(DATA_DIR / "hist_ABBV.csv", parse_dates=["Date"], index_col="Date")
    gspc = pd.read_csv(DATA_DIR / "hist_GSPC.csv", parse_dates=["Date"], index_col="Date")
    xlv  = pd.read_csv(DATA_DIR / "hist_XLV.csv",  parse_dates=["Date"], index_col="Date")
    for df in (abbv, gspc, xlv):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    cutoff = pd.Timestamp("2023-11-27")
    end_dt = pd.Timestamp("2026-11-27")
    a3 = abbv.loc[(abbv.index >= cutoff) & (abbv.index <= end_dt), "Close"]
    s3 = gspc.loc[(gspc.index >= cutoff) & (gspc.index <= end_dt), "Close"]
    x3 = xlv.loc[(xlv.index >= cutoff) & (xlv.index <= end_dt), "Close"]
    df3 = pd.concat([a3.rename("ABBV"), s3.rename("SP500"), x3.rename("XLV")], axis=1).dropna()
    idx_df = df3 / df3.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 5.2), gridspec_kw={"height_ratios": [1.3, 1.0]}, sharex=True)
    ax1.plot(df3.index, df3["ABBV"], color=NAVY, lw=2.0, label=f"ABBV Close (${META['current_price']:.2f})")
    ax1.axhline(META["target_rounded"], color=AMBER, ls="--", lw=1.4, label=f"12M Target Price (${META['target_rounded']:.0f})")
    ax1.fill_between(df3.index, df3["ABBV"].min()*0.95, df3["ABBV"], color=PALE_BLUE, alpha=0.20)
    ax1.set_title("AbbVie Inc. (NYSE: ABBV) — 3-Year Stock Price & Relative Performance", fontsize=12, fontweight="bold", color=NAVY, pad=10)
    ax1.set_ylabel("Share Price ($)", fontsize=9, fontweight="bold")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.legend(loc="upper left", fontsize=8.5, frameon=True)
    ax1.grid(True, alpha=0.6)

    ax2.plot(idx_df.index, idx_df["ABBV"], color=NAVY, lw=1.9, label=f"ABBV ({idx_df['ABBV'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["SP500"], color=SLATE, lw=1.4, ls="--", label=f"S&P 500 ({idx_df['SP500'].iloc[-1]-100:+.1f}%)")
    ax2.plot(idx_df.index, idx_df["XLV"], color=LIGHT_BLUE, lw=1.4, ls=":", label=f"XLV Healthcare ({idx_df['XLV'].iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#888888", lw=0.8)
    ax2.set_ylabel("Indexed (Nov 2023 = 100)", fontsize=9, fontweight="bold")
    ax2.legend(loc="upper left", fontsize=8, ncol=3, frameon=True)
    ax2.grid(True, alpha=0.6)
    add_footer(fig, "Yahoo Finance daily closing prices through November 27, 2026")
    save_fig(fig, "chart_01_stock_price_performance.png")
    manifest.append(("chart_01_stock_price_performance.png", "3-Year Stock Price & Relative Performance (ABBV vs. S&P 500 & XLV)", "Figure 1 / Tear Sheet"))

    # ------------------------------------------------------------------
    # CHART 02: Total Net Revenues ($B) & YoY Growth % (FY21A-FY30E)
    # ------------------------------------------------------------------
    revs = get_series(SNAP["is"]["revenue"], 1000.0)
    yoy = [None] + [(revs[i] / revs[i-1] - 1) * 100 for i in range(1, len(revs))]
    x = np.arange(len(FY_LABELS))
    colors = [NAVY]*5 + [STEEL]*5

    fig, ax1 = plt.subplots(figsize=(8.4, 4.6))
    bars = ax1.bar(x, revs, color=colors, width=0.62, zorder=3)
    ax1.axvline(FCST_X, color="#666666", ls="--", lw=1.1)
    ax1.text(FCST_X + 0.12, max(revs)*1.03, "Forecast [ASSUMPTION] →", fontsize=8, color=STEEL, fontweight="bold")
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width()/2, v + 1.3, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#222222")
    ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.set_xticks(x)
    ax1.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax1.grid(axis="y", alpha=0.6)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=AMBER, marker="o", lw=2.0, markersize=5.5, label="YoY Growth %", zorder=4)
    ax2.axhline(0, color="#999999", lw=0.7)
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(-15, 22)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("AbbVie Consolidated Net Revenues ($B) & YoY Growth Trajectory (FY21A–FY30E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    add_footer(fig, "AbbVie FY2025/FY2023 Form 10-K, Q3 2026 Form 10-Q, Analyst Model [ASSUMPTION] (FY26E-FY30E)")
    save_fig(fig, "chart_02_total_revenue_trajectory.png")
    manifest.append(("chart_02_total_revenue_trajectory.png", "Consolidated Net Revenues ($B) & YoY Growth (FY21A–FY30E)", "Financial Overview"))

    # ------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue by Therapeutic Franchise (Stacked Area)
    # ------------------------------------------------------------------
    fr_keys = [
        ("Total Immunology", "Immunology", NAVY),
        ("Total Neuroscience", "Neuroscience", STEEL),
        ("Total Oncology", "Oncology", TEAL),
        ("Total Aesthetics", "Aesthetics", LIGHT_BLUE),
        ("Total Eye Care & Other Key Products", "Eye Care & Other", GRAY),
    ]
    series_fr = [get_series(SNAP["revenue_by_franchise"][k], 1000.0) for k, _, _ in fr_keys]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    ax.stackplot(x, series_fr, labels=[lbl for _, lbl, _ in fr_keys], colors=[c for _, _, c in fr_keys], alpha=0.90)
    ax.axvline(FCST_X, color="white", ls="--", lw=1.4)
    ax.axvline(FCST_X, color="#333333", ls="--", lw=1.0)
    ax.text(FCST_X + 0.12, max(revs)*1.02, "Forecast [ASSUMPTION] →", fontsize=8.2, color=NAVY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(revs) * 1.15)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}B"))
    ax.set_title("Revenue by Therapeutic Franchise — Stacked Area (FY21A–FY30E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper left", ncol=3, fontsize=8.2, frameon=True, facecolor="white")
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "AbbVie FY2025/FY2023 Form 10-K Note 16, Analyst Model [ASSUMPTION] (FY26E-FY30E)")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")
    manifest.append(("chart_03_revenue_by_product_stacked_area.png", "CORE PRIORITY: Revenue by Therapeutic Franchise (Stacked Area, FY21A–FY30E)", "Revenue Model"))

    # ------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
    # ------------------------------------------------------------------
    us_rev = get_series(SNAP["revenue_by_franchise"]["United States"], 1000.0)
    intl_rev = get_series(SNAP["revenue_by_franchise"]["International"], 1000.0)
    us_pct = [u / (u + i) * 100 for u, i in zip(us_rev, intl_rev)]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.7))
    ax1.bar(x, us_rev, color=NAVY, width=0.60, label="United States ($B)", zorder=3)
    ax1.bar(x, intl_rev, bottom=us_rev, color=LIGHT_BLUE, width=0.60, label="International ($B)", zorder=3)
    ax1.axvline(FCST_X, color="#555555", ls="--", lw=1.1)
    for i, (u, it) in enumerate(zip(us_rev, intl_rev)):
        ax1.text(i, u + it + 1.2, f"${u+it:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax1.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)
    ax1.grid(axis="y", alpha=0.5)

    ax2 = ax1.twinx()
    ax2.plot(x, us_pct, color=AMBER, marker="s", lw=1.8, markersize=5, label="U.S. Share (%)")
    ax2.set_ylabel("U.S. Share of Revenue (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(60, 88)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=3, fontsize=8.2, frameon=True)
    ax1.set_title("Revenue by Geography — United States vs. International (FY21A–FY30E)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    add_footer(fig, "AbbVie FY2025/FY2023 Form 10-K Note 16, Q3 2026 10-Q, Analyst Model [ASSUMPTION] (FY26E-FY30E)")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")
    manifest.append(("chart_04_revenue_by_geography_stacked_bar.png", "CORE PRIORITY: Revenue by Geography (U.S. vs. International Stacked Bar, FY21A–FY30E)", "Revenue Model"))

    # ------------------------------------------------------------------
    # CHART 05: Immunology Post-Humira Pivot (Skyrizi + Rinvoq vs. Humira)
    # ------------------------------------------------------------------
    sky = get_series(SNAP["revenue_by_franchise"]["Skyrizi"], 1000.0)
    rin = get_series(SNAP["revenue_by_franchise"]["Rinvoq"], 1000.0)
    hum = get_series(SNAP["revenue_by_franchise"]["Humira"], 1000.0)
    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    ax.bar(x, sky, color=NAVY, width=0.58, label="Skyrizi (IL-23, U.S. CoM 2033)")
    ax.bar(x, rin, bottom=sky, color=STEEL, width=0.58, label="Rinvoq (JAK1, U.S. LOE Apr 2037)")
    ax.plot(x, hum, color=CRIMSON, marker="D", lw=2.2, markersize=5.5, label="Humira (Legacy Anti-TNF)")
    ax.axvline(FCST_X, color="#666666", ls="--", lw=1.1)
    for i in range(len(x)):
        ax.text(i, sky[i] + rin[i] + 0.9, f"${sky[i]+rin[i]:.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(s+r for s, r in zip(sky, rin)) * 1.18)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    ax.set_title("Immunology Reinvention: Skyrizi + Rinvoq Scaling Past $46B vs. Humira Tail", fontsize=11.2, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "AbbVie FY2025/FY2023 Form 10-K, Q3 2026 Form 10-Q, Analyst Model [ASSUMPTION]")
    save_fig(fig, "chart_05_immunology_transition.png")
    manifest.append(("chart_05_immunology_transition.png", "Immunology Post-Humira Pivot: Skyrizi + Rinvoq vs. Humira (FY21A–FY30E)", "Franchise Deep-Dive"))

    # ------------------------------------------------------------------
    # CHART 06: Neuroscience Growth Engine
    # ------------------------------------------------------------------
    neuro_items = [
        ("Vraylar", NAVY),
        ("Botox Therapeutic", STEEL),
        ("Ubrelvy", TEAL),
        ("Qulipta", LIGHT_BLUE),
        ("Vyalev", AMBER),
    ]
    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    bottom = np.zeros(len(x))
    for k, col in neuro_items:
        vals = np.array(get_series(SNAP["revenue_by_franchise"][k], 1000.0))
        ax.bar(x, vals, bottom=bottom, width=0.58, color=col, label=k)
        bottom += vals
    tot_n = np.array(get_series(SNAP["revenue_by_franchise"]["Total Neuroscience"], 1000.0))
    oth_n = tot_n - bottom
    ax.bar(x, oth_n, bottom=bottom, width=0.58, color=GRAY, label="Duodopa / Juvmo / Other")
    ax.axvline(FCST_X, color="#555555", ls="--", lw=1.1)
    for i, v in enumerate(tot_n):
        ax.text(i, v + 0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, tot_n.max() * 1.18)
    ax.legend(loc="upper left", ncol=3, fontsize=8, frameon=True)
    ax.set_title("Neuroscience Franchise Expansion: Migraine CGRPs, Parkinson's & Botox Ther.", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "AbbVie FY2025/FY2023 Form 10-K, Q3 2026 Form 10-Q, Analyst Model [ASSUMPTION]")
    save_fig(fig, "chart_06_neuroscience_growth_engine.png")
    manifest.append(("chart_06_neuroscience_growth_engine.png", "Neuroscience Franchise Breakdown & Growth Trajectory (FY21A–FY30E)", "Franchise Deep-Dive"))

    # ------------------------------------------------------------------
    # CHART 07: Oncology Transformation (Imbruvica IRA vs Next-Gen)
    # ------------------------------------------------------------------
    onc_items = [("Imbruvica", CRIMSON), ("Venclexta", NAVY), ("Elahere", STEEL), ("Epkinly", TEAL)]
    fig, ax = plt.subplots(figsize=(8.4, 4.5))
    bottom = np.zeros(len(x))
    for k, col in onc_items:
        vals = np.array(get_series(SNAP["revenue_by_franchise"][k], 1000.0))
        ax.bar(x, vals, bottom=bottom, width=0.58, color=col, label=k)
        bottom += vals
    tot_o = np.array(get_series(SNAP["revenue_by_franchise"]["Total Oncology"], 1000.0))
    oth_o = np.maximum(0, tot_o - bottom)
    ax.bar(x, oth_o, bottom=bottom, width=0.58, color=AMBER, label="Other Onc (incl. Etentamig)")
    ax.axvline(FCST_X, color="#555555", ls="--", lw=1.1)
    ax.annotate("Imbruvica IRA MFP\nEffective Jan 2026", xy=(5, 1.8), xytext=(5.6, 8.2),
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.2), fontsize=8, fontweight="bold", color=CRIMSON)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(tot_o.max(), 8.8) * 1.12)
    ax.legend(loc="upper left", ncol=3, fontsize=8, frameon=True)
    ax.set_title("Oncology Portfolio Pivot: Offsetting Imbruvica IRA Pressure with ADCs & Bispecifics", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "AbbVie FY2025/FY2023 Form 10-K, Q3 2026 Form 10-Q, Analyst Model [ASSUMPTION]")
    save_fig(fig, "chart_07_oncology_transformation.png")
    manifest.append(("chart_07_oncology_transformation.png", "Oncology Portfolio Pivot: Imbruvica IRA Decline vs. Venclexta, Elahere, Epkinly & Etentamig", "Franchise Deep-Dive"))

    # ------------------------------------------------------------------
    # CHART 08: Aesthetics Portfolio
    # ------------------------------------------------------------------
    bot_c = np.array(get_series(SNAP["revenue_by_franchise"]["Botox Cosmetic"], 1000.0))
    juv   = np.array(get_series(SNAP["revenue_by_franchise"]["Juvederm Collection"], 1000.0))
    tot_a = np.array(get_series(SNAP["revenue_by_franchise"]["Total Aesthetics"], 1000.0))
    oth_a = tot_a - bot_c - juv
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.bar(x, bot_c, width=0.58, color=NAVY, label="Botox Cosmetic")
    ax.bar(x, juv, bottom=bot_c, width=0.58, color=STEEL, label="Juvederm Collection")
    ax.bar(x, oth_a, bottom=bot_c+juv, width=0.58, color=PALE_BLUE, label="Other Aesthetics (SkinMedica, etc.)")
    ax.axvline(FCST_X, color="#555555", ls="--", lw=1.1)
    for i, v in enumerate(tot_a):
        ax.text(i, v + 0.14, f"${v:.2f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("Net Revenues ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, tot_a.max() * 1.20)
    ax.legend(loc="upper left", ncol=3, fontsize=8.2, frameon=True)
    ax.set_title("Aesthetics Portfolio: Botox Cosmetic Recovery & Gradual Filler Stabilization", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "AbbVie FY2025/FY2023 Form 10-K, Q3 2026 Form 10-Q, Analyst Model [ASSUMPTION]")
    save_fig(fig, "chart_08_aesthetics_portfolio.png")
    manifest.append(("chart_08_aesthetics_portfolio.png", "Aesthetics Portfolio Breakdown: Botox Cosmetic, Juvederm & Other (FY21A–FY30E)", "Franchise Deep-Dive"))

    # ------------------------------------------------------------------
    # CHART 09: Top 10 International Markets (FY2025A Exact 10-K)
    # ------------------------------------------------------------------
    countries = ["Germany", "Japan", "Canada", "China", "France", "United Kingdom", "Spain", "Italy", "Brazil", "Australia"]
    c_vals = [1738, 1274, 1222, 1006, 806, 626, 609, 580, 478, 459]
    fig, ax = plt.subplots(figsize=(8.0, 4.4))
    y_pos = np.arange(len(countries))
    bars = ax.barh(y_pos, c_vals, color=STEEL, height=0.65)
    ax.invert_yaxis()
    for b, v in zip(bars, c_vals):
        ax.text(v + 25, b.get_y() + b.get_height()/2, f"${v:,}M", va="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(countries, fontsize=8.8)
    ax.set_xlabel("FY2025A Net Revenues ($ Millions)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(0, 2050)
    ax.set_title("AbbVie Top 10 International Markets — FY2025A Net Revenues ($14.56B Total Intl.)", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="x", alpha=0.5)
    add_footer(fig, "AbbVie FY2025 Form 10-K Note 16 (filed February 20, 2026); All Other Countries = $5,759M")
    save_fig(fig, "chart_09_international_country_mix.png")
    manifest.append(("chart_09_international_country_mix.png", "Top 10 International Country Markets (FY2025A Net Revenues)", "Geographic Analysis"))

    # ------------------------------------------------------------------
    # CHART 10: Gross Margin & Operating Margin (GAAP vs Adjusted)
    # ------------------------------------------------------------------
    gm_gaap = [v * 100 for v in get_series(SNAP["is"]["gm"])]
    gm_adj  = [v * 100 for v in get_series(SNAP["is"]["adj_gm"])]
    ebit_m  = [v * 100 for v in get_series(SNAP["is"]["ebit_m"])]
    ebit_adj_m = [SNAP["is"]["adj_ebit"][p] / SNAP["is"]["revenue"][p] * 100 for p in FY_PERIODS]

    fig, ax = plt.subplots(figsize=(8.4, 4.6))
    ax.plot(x, gm_adj, color=NAVY, marker="o", lw=2.0, label="Adjusted Gross Margin % (ex-Amort.)")
    ax.plot(x, gm_gaap, color=STEEL, marker="s", lw=1.8, ls="--", label="GAAP Gross Margin %")
    ax.plot(x, ebit_adj_m, color=TEAL, marker="^", lw=2.0, label="Adjusted Operating Margin %")
    ax.plot(x, ebit_m, color=AMBER, marker="D", lw=1.9, ls="--", label="GAAP Operating Margin %")
    ax.axvline(FCST_X, color="#666666", ls=":", lw=1.2)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("Margin (% of Net Revenues)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(10, 95)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", ncol=2, fontsize=8, frameon=True)
    ax.set_title("Profitability Profile: GAAP vs. Adjusted Gross & Operating Margins (FY21A–FY30E)", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(True, alpha=0.5)
    add_footer(fig, "AbbVie Form 10-K/10-Q, Earnings Releases, Analyst Model [ASSUMPTION] (FY24 GAAP EBIT depressed by $4.5B emraclidine impairment)")
    save_fig(fig, "chart_10_gross_and_operating_margins.png")
    manifest.append(("chart_10_gross_and_operating_margins.png", "GAAP vs. Adjusted Gross & Operating Margin Trajectory (FY21A–FY30E)", "Profitability"))

    # ------------------------------------------------------------------
    # CHART 11: GAAP EBITDA ($B) & Margin % (SBC Strictly Expensed)
    # ------------------------------------------------------------------
    ebitda = get_series(SNAP["is"]["ebitda"], 1000.0)
    eb_m   = [v * 100 for v in get_series(SNAP["is"]["ebitda_m"])]
    fig, ax1 = plt.subplots(figsize=(8.4, 4.5))
    bars = ax1.bar(x, ebitda, color=[NAVY]*5 + [STEEL]*5, width=0.60, zorder=3)
    ax1.axvline(FCST_X, color="#666666", ls="--", lw=1.1)
    for b, v in zip(bars, ebitda):
        ax1.text(b.get_x()+b.get_width()/2, v + 0.8, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax1.set_ylabel("GAAP EBITDA ($ Billions)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(ebitda) * 1.22)
    ax1.grid(axis="y", alpha=0.5)
    ax2 = ax1.twinx()
    ax2.plot(x, eb_m, color=AMBER, marker="o", lw=2.0, label="GAAP EBITDA Margin %")
    ax2.set_ylabel("EBITDA Margin (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(20, 60)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("GAAP EBITDA ($B) & Margin Trajectory (SBC Strictly Expensed, FY21A–FY30E)", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    add_footer(fig, "AbbVie Form 10-K, Analyst Model [ASSUMPTION] (FY24-25 include $4.5B impairment & $5.0B IPR&D)")
    save_fig(fig, "chart_11_ebitda_and_margin_trajectory.png")
    manifest.append(("chart_11_ebitda_and_margin_trajectory.png", "GAAP EBITDA ($B) & Margin Trajectory (SBC Expensed, FY21A–FY30E)", "Profitability"))

    # ------------------------------------------------------------------
    # CHART 12: GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS
    # ------------------------------------------------------------------
    g_eps = get_series(SNAP["is"]["gaap_eps"])
    a_eps = get_series(SNAP["is"]["adj_eps"])
    w = 0.36
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    b1 = ax.bar(x - w/2, g_eps, width=w, color=LIGHT_BLUE, label="GAAP Diluted EPS ($)")
    b2 = ax.bar(x + w/2, a_eps, width=w, color=NAVY, label="Non-GAAP Adjusted Diluted EPS ($)")
    ax.axvline(FCST_X, color="#555555", ls="--", lw=1.1)
    for b, v in zip(b2, a_eps):
        ax.text(b.get_x()+b.get_width()/2, v + 0.35, f"${v:.2f}", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("Diluted EPS ($)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(a_eps) * 1.20)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    ax.set_title("Earnings Power: GAAP vs. Non-GAAP Adjusted Diluted EPS (FY21A–FY30E)", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "AbbVie Form 10-K, Q3 2026 Guidance ($13.95-$13.99), Analyst Model [ASSUMPTION] (FY27E-30E Adj EPS incl. $1.5B/yr IPR&D)")
    save_fig(fig, "chart_12_gaap_vs_adjusted_eps.png")
    manifest.append(("chart_12_gaap_vs_adjusted_eps.png", "GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS (FY21A–FY30E)", "Earnings Quality"))

    # ------------------------------------------------------------------
    # CHART 13: CFO, Levered FCF & Skyrizi Contingent Consideration Outflows
    # ------------------------------------------------------------------
    cfo = get_series(SNAP["cf"]["cfo"], 1000.0)
    fcf = get_series(SNAP["cf"]["fcf"], 1000.0)
    cc_out = [-v for v in get_series(SNAP["cf"]["cc_pmt"], 1000.0)]
    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.bar(x - 0.19, cfo, width=0.36, color=NAVY, label="Operating Cash Flow (CFO, after Skyrizi CC)")
    ax.bar(x + 0.19, fcf, width=0.36, color=STEEL, label="Levered Free Cash Flow (CFO - CapEx)")
    ax.plot(x, cc_out, color=CRIMSON, marker="o", lw=2.0, label="Skyrizi Contingent Consideration Cash Outflows")
    ax.axvline(FCST_X, color="#555555", ls="--", lw=1.1)
    for i, v in enumerate(fcf):
        ax.text(i + 0.19, v + 0.6, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=STEEL)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, max(cfo) * 1.18)
    ax.legend(loc="upper left", fontsize=8.2, frameon=True)
    ax.set_title("Cash Flow Generation vs. Escalating Skyrizi Royalty Outflows (FY21A–FY30E)", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "AbbVie Form 10-K/10-Q, Analyst Model [ASSUMPTION]")
    save_fig(fig, "chart_13_free_cash_flow_and_conversion.png")
    manifest.append(("chart_13_free_cash_flow_and_conversion.png", "Operating Cash Flow, Levered FCF & Skyrizi Royalty Cash Outflows (FY21A–FY30E)", "Cash Flow"))

    # ------------------------------------------------------------------
    # CHART 14: Cumulative 5-Year Capital Allocation (FY26E-FY30E)
    # ------------------------------------------------------------------
    fcst_p = FY_PERIODS[5:]
    cum_cfo = sum(SNAP["cf"]["cfo"][p] for p in fcst_p) / 1000.0
    cum_div = -sum(SNAP["cf"]["dividends"][p] for p in fcst_p) / 1000.0
    cum_capex = -sum(SNAP["cf"]["capex"][p] for p in fcst_p) / 1000.0
    cum_acq = (10594 + sum(SNAP["is"]["iprd"][p] for p in fcst_p)) / 1000.0
    cum_bb = -sum(SNAP["cf"]["buybacks"][p] for p in fcst_p) / 1000.0
    net_debt_red = (SNAP["bs"]["gross_debt"]["FY2026E"] - SNAP["bs"]["gross_debt"]["FY2030E"]) / 1000.0

    cats = ["Cumulative\nCFO (5Y)", "Cash\nDividends", "Post-FY26\nDebt Paydown", "Apogee M&A\n+ IPR&D", "Share\nBuybacks", "CapEx"]
    vals_ca = [cum_cfo, cum_div, net_debt_red, cum_acq, cum_bb, cum_capex]
    cols_ca = [NAVY, GREEN, STEEL, AMBER, TEAL, SLATE]
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    bars = ax.bar(cats, vals_ca, color=cols_ca, width=0.58)
    for b, v in zip(bars, vals_ca):
        ax.text(b.get_x()+b.get_width()/2, v + 2.2, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.8, fontweight="bold")
    ax.set_ylabel("Cumulative 5-Year Cash ($ Billions)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, cum_cfo * 1.15)
    ax.set_title("5-Year Capital Allocation Priorities (FY26E–FY30E Cumulative, $B) [ASSUMPTION]", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "Analyst Model [ASSUMPTION] — FY26E Apogee ($10.6B) funded via $13.5B net debt issuance; FY27E-30E deleveraging $21.5B")
    save_fig(fig, "chart_14_capital_allocation_waterfall.png")
    manifest.append(("chart_14_capital_allocation_waterfall.png", "Cumulative 5-Year Capital Allocation Priorities (FY26E–FY30E)", "Capital Allocation"))

    # ------------------------------------------------------------------
    # CHART 15: Balance Sheet Deleveraging & Contingent Consideration
    # ------------------------------------------------------------------
    gd = get_series(SNAP["bs"]["gross_debt"], 1000.0)
    nd = get_series(SNAP["bs"]["net_debt"], 1000.0)
    cc_b = get_series(SNAP["bs"]["cc_end"], 1000.0)
    nd_eb = get_series(SNAP["bs"]["nd_ebitda"])

    fig, ax1 = plt.subplots(figsize=(8.6, 4.6))
    ax1.bar(x - 0.19, gd, width=0.36, color=NAVY, label="Gross Financial Debt ($B)")
    ax1.bar(x + 0.19, nd, width=0.36, color=STEEL, label="Net Financial Debt ($B)")
    ax1.plot(x, cc_b, color=AMBER, marker="s", lw=2.0, label="Skyrizi Contingent Consideration FV ($B)")
    ax1.axvline(FCST_X, color="#555555", ls="--", lw=1.1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax1.set_ylabel("USD Billions ($B)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(gd) * 1.18)
    ax1.grid(axis="y", alpha=0.5)

    ax2 = ax1.twinx()
    ax2.plot(x, nd_eb, color=CRIMSON, marker="D", lw=1.8, ls="--", label="Net Debt / GAAP EBITDA (x)")
    ax2.set_ylabel("Net Debt / EBITDA (x)", fontsize=9.5, fontweight="bold", color=CRIMSON)
    ax2.set_ylim(0, 4.5)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", ncol=2, fontsize=7.8, frameon=True)
    ax1.set_title("Balance Sheet Profile: Post-Apogee Deleveraging & Skyrizi Contingent Consideration", fontsize=10.8, fontweight="bold", color=NAVY, pad=12)
    add_footer(fig, "AbbVie Form 10-K, Q3 2026 10-Q ($80.9B Gross Debt, $27.3B CC FV), Analyst Model [ASSUMPTION]")
    save_fig(fig, "chart_15_debt_deleveraging_and_cc.png")
    manifest.append(("chart_15_debt_deleveraging_and_cc.png", "Post-Apogee Deleveraging & Skyrizi Contingent Consideration Trajectory (FY21A–FY30E)", "Balance Sheet"))

    # ------------------------------------------------------------------
    # CHART 16: Dividend King Track Record
    # ------------------------------------------------------------------
    dps = get_series(SNAP["is"]["dps"])
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    bars = ax.bar(x, dps, color=[NAVY]*5 + [GREEN]*5, width=0.58)
    ax.axvline(FCST_X, color="#555555", ls="--", lw=1.1)
    for b, v in zip(bars, dps):
        ax.text(b.get_x()+b.get_width()/2, v + 0.18, f"${v:.2f}", ha="center", va="bottom", fontsize=8.0, fontweight="bold")
    ax.annotate("+5.2% 2027 Raise\n($1.82/qtr, Feb 2027)", xy=(6, 7.28), xytext=(4.2, 8.6),
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.3), fontsize=8.2, fontweight="bold", color=GREEN)
    ax.set_xticks(x)
    ax.set_xticklabels(FY_LABELS, fontsize=8.5)
    ax.set_ylabel("Annual Cash Dividend Per Share ($)", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 9.8)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    ax.set_title("S&P 500 Dividend King: Annual Dividend Per Share Growth (FY21A–FY30E)", fontsize=11.0, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="y", alpha=0.5)
    add_footer(fig, "AbbVie FY2025 Form 10-K Note 13, Q3 2026 Earnings Release (Oct 30, 2026), Analyst Model [ASSUMPTION]")
    save_fig(fig, "chart_16_dividend_king_growth.png")
    manifest.append(("chart_16_dividend_king_growth.png", "Dividend King Annual Cash Dividend Per Share Trajectory (FY21A–FY30E)", "Capital Return"))

    # ------------------------------------------------------------------
    # CHART 17: Peer Scatter — Revenue Growth vs. EBITDA Margin
    # ------------------------------------------------------------------
    peers = SNAP["peers"]
    fig, ax = plt.subplots(figsize=(8.2, 4.8))
    for p in peers:
        tkr = p["name"].split("(")[-1].split(")")[0]
        is_abbv = (tkr == "ABBV")
        rg = p["rev_gr"] * 100
        em = p["ebitda_m"] * 100
        sz = max(70, p["mcap"] / 2500)
        ax.scatter(rg, em, s=sz, color=CRIMSON if is_abbv else STEEL, alpha=0.85 if is_abbv else 0.72, edgecolors=NAVY, lw=1.2, zorder=4 if is_abbv else 3)
        dx, dy = (0.9, 0.8) if tkr not in ("BMY", "NVS") else (0.9, -1.6)
        ax.annotate(tkr, (rg, em), xytext=(rg + dx, em + dy), fontsize=8.5, fontweight="bold" if is_abbv else "normal", color=CRIMSON if is_abbv else "#222222")
    ax.axvline(6.8, color="#888888", ls="--", lw=0.9, label="Peer Median Growth (6.8%)")
    ax.axhline(40.6, color="#888888", ls=":", lw=0.9, label="Peer Median EBITDA Margin (40.6%)")
    ax.set_xlabel("Revenue Growth (% YoY)", fontsize=9.5, fontweight="bold")
    ax.set_ylabel("LTM EBITDA Margin (%)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(-4, 44)
    ax.set_ylim(28, 59)
    ax.legend(loc="lower right", fontsize=8.2, frameon=True)
    ax.set_title("Large-Cap Biopharma Operating Positioning: Growth vs. EBITDA Margin (Bubble = Mkt Cap)", fontsize=10.8, fontweight="bold", color=NAVY, pad=12)
    ax.grid(True, alpha=0.5)
    add_footer(fig, "Yahoo Finance market data as of November 27, 2026 & ABBV Model (LTM GAAP EBITDA 43.8%, FY26E Growth 10.6%)")
    save_fig(fig, "chart_17_peer_growth_vs_margin.png")
    manifest.append(("chart_17_peer_growth_vs_margin.png", "Large-Cap Biopharma Peer Positioning: Growth vs. EBITDA Margin", "Comparable Companies"))

    # ------------------------------------------------------------------
    # CHART 18: Peer Trading Multiples (LTM EV/EBITDA & NTM P/E)
    # ------------------------------------------------------------------
    tkrs = [p["name"].split("(")[-1].split(")")[0] for p in peers]
    ev_eb = [p["ev_ebitda_ltm"] for p in peers]
    n_pe  = [p["ntm_pe"] for p in peers]
    # Sort by EV/EBITDA descending
    order = np.argsort(ev_eb)[::-1]
    tkrs_s = [tkrs[i] for i in order]
    ev_eb_s = [ev_eb[i] for i in order]
    n_pe_s  = [n_pe[i] for i in order]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.6))
    y_i = np.arange(len(tkrs_s))
    c1 = [AMBER if t == "ABBV" else STEEL for t in tkrs_s]
    ax1.barh(y_i, ev_eb_s, color=c1, height=0.62)
    ax1.invert_yaxis()
    ax1.axvline(15.4, color=NAVY, ls="--", lw=1.2, label="Peer Median (15.4x)")
    for i, v in enumerate(ev_eb_s):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if tkrs_s[i]=="ABBV" else "normal")
    ax1.set_yticks(y_i)
    ax1.set_yticklabels(tkrs_s, fontsize=8.5, fontweight="bold")
    ax1.set_xlabel("LTM EV / EBITDA (x)", fontsize=9, fontweight="bold")
    ax1.set_xlim(0, 32)
    ax1.legend(loc="lower right", fontsize=8)
    ax1.grid(axis="x", alpha=0.5)

    order2 = np.argsort(n_pe)[::-1]
    tkrs_s2 = [tkrs[i] for i in order2]
    n_pe_s2 = [n_pe[i] for i in order2]
    c2 = [AMBER if t == "ABBV" else NAVY for t in tkrs_s2]
    ax2.barh(y_i, n_pe_s2, color=c2, height=0.62)
    ax2.invert_yaxis()
    ax2.axvline(16.0, color=CRIMSON, ls="--", lw=1.2, label="Peer Median (16.0x)")
    for i, v in enumerate(n_pe_s2):
        ax2.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if tkrs_s2[i]=="ABBV" else "normal")
    ax2.set_yticks(y_i)
    ax2.set_yticklabels(tkrs_s2, fontsize=8.5, fontweight="bold")
    ax2.set_xlabel("NTM Forward P/E (x)", fontsize=9, fontweight="bold")
    ax2.set_xlim(0, 32)
    ax2.legend(loc="lower right", fontsize=8)
    ax2.grid(axis="x", alpha=0.5)

    fig.suptitle("Large-Cap Biopharma Trading Valuation Multiples (As of November 27, 2026)", fontsize=11.5, fontweight="bold", color=NAVY, y=1.01)
    add_footer(fig, "Yahoo Finance market close November 27, 2026 & ABBV Financial Model (ABBV NTM P/E 19.4x incl. $1.5B IPR&D; 18.0x Street)")
    save_fig(fig, "chart_18_peer_valuation_multiples.png")
    manifest.append(("chart_18_peer_valuation_multiples.png", "Large-Cap Biopharma Peer Trading Multiples (LTM EV/EBITDA & NTM P/E)", "Comparable Companies"))

    # ------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC x g)
    # ------------------------------------------------------------------
    sg = SNAP["sensitivity_wacc_g"]
    mat = np.array(sg["grid"], dtype=float)
    w_lbls = [f"{w*100:.2f}%" for w in sg["waccs"]]
    g_lbls = [f"{g*100:.2f}%" for g in sg["gs"]]

    fig, ax = plt.subplots(figsize=(8.0, 4.8))
    sns.heatmap(
        mat, annot=True, fmt=".2f", cmap="RdYlGn", center=META["current_price"],
        xticklabels=g_lbls, yticklabels=w_lbls, linewidths=0.8, linecolor="white",
        cbar_kws={"label": "Implied Share Price ($)"}, ax=ax, annot_kws={"size": 9.5, "weight": "bold"}
    )
    # Prefix '$' on annotations & box the center cell (2,2)
    for t in ax.texts:
        t.set_text(f"${t.get_text()}")
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_title(f"DCF Sensitivity Analysis: Implied Share Price ($) vs. Current ${META['current_price']:.2f} (Base = ${META['dcf_perp_px']:.2f})",
                 fontsize=10.8, fontweight="bold", color=NAVY, pad=12)
    add_footer(fig, "ABBV Financial Model DCF Tab (live SUMPRODUCT 5x5 grid; deducts $27.3B Skyrizi CC in equity bridge)")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    manifest.append(("chart_28_dcf_sensitivity_heatmap.png", "CORE PRIORITY: DCF 5x5 Sensitivity Heatmap (WACC x Terminal Growth g)", "Valuation Analysis"))

    # ------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Multi-Methodology Valuation Football Field
    # ------------------------------------------------------------------
    ff = SNAP["football_field"]
    ff_rows = [
        ("DCF — Perpetuity Growth\n(50% Wt | 7.46% WACC, 2.25% g)", ff[0]["low"], ff[0]["base"], ff[0]["high"], NAVY),
        ("Trading Comps — FY27E EV/EBITDA\n(25% Wt | 15.0x–18.5x)", ff[1]["low"], ff[1]["base"], ff[1]["high"], STEEL),
        ("Trading Comps — FY27E Adj. P/E\n(25% Wt | 16.0x–19.5x)", ff[2]["low"], ff[2]["base"], ff[2]["high"], TEAL),
        ("DCF — Exit Multiple Cross-Check\n(0% Wt | 14.5x–16.5x FY30E)", ff[3]["low"], ff[3]["base"], ff[3]["high"], LIGHT_BLUE),
        ("Precedent Biopharma M&A\n(0% Wt | 18.0x–22.0x LTM)", ff[4]["low"], ff[4]["base"], ff[4]["high"], GRAY),
        ("52-Week Trading Range\n(NYSE through Nov 27, 2026)", 190.75, META["current_price"], 302.98, SLATE),
    ]
    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    y_pos = np.arange(len(ff_rows))
    for i, (lbl, lo, bs, hi, col) in enumerate(ff_rows):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.82, edgecolor="#333333", lw=0.7)
        ax.plot(bs, i, marker="D", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lo - 4, i, f"${lo:.0f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color="#222222")
        ax.text(hi + 4, i, f"${hi:.0f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color="#222222")
        ax.text(bs, i - 0.34, f"Base: ${bs:.0f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=NAVY)

    ax.axvline(META["current_price"], color=CRIMSON, ls="-", lw=1.8, label=f"Current Price: ${META['current_price']:.2f}")
    ax.axvline(META["target_rounded"], color=GREEN, ls="--", lw=1.8, label=f"12M Target Price: ${META['target_rounded']:.0f} (HOLD)")
    ax.invert_yaxis()
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.5, fontweight="bold")
    ax.set_xlabel("Implied Equity Value Per Share ($)", fontsize=9.5, fontweight="bold")
    ax.set_xlim(165, 385)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    ax.set_title("AbbVie Inc. (ABBV) — Multi-Methodology Valuation Football Field", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    ax.grid(axis="x", alpha=0.5)
    add_footer(fig, "ABBV Financial Model Valuation Summary Tab & Yahoo Finance (as of November 27, 2026)")
    save_fig(fig, "chart_32_valuation_football_field.png")
    manifest.append(("chart_32_valuation_football_field.png", "CORE PRIORITY: Multi-Methodology Valuation Football Field", "Valuation Summary"))

    return manifest


if __name__ == "__main__":
    items = make_all_charts()
    idx_lines = [
        "ABBVIE INC. (NYSE: ABBV) — CHART INDEX (TASK 4 DELIVERABLES)",
        f"Report Date: 2026-11-30 | Market Close: 2026-11-27 (${META['current_price']:.2f}) | Target: ${META['target_rounded']:.2f} ({META['rating']})",
        f"Total Charts Generated: {len(items)} (All 300 DPI PNGs | Core Priority Charts: chart_03, chart_04, chart_28, chart_32)",
        "=" * 96,
        "",
    ]
    for i, (fn, title, sec) in enumerate(items, 1):
        idx_lines.append(f"{i:02d}. {fn:46s} | [{sec}] {title}")
    idx_lines.extend([
        "",
        "=" * 96,
        "OMISSIONS LOG (No-Fabrication Rule):",
        "- SaaS / Customer Cohort Retention / ARR / CAC Charts: Omitted — AbbVie is a global biopharmaceutical company",
        "  operating as a single pharmaceutical segment selling through three U.S. wholesalers; SaaS metrics do not apply.",
        "- Historical Private Funding Rounds Chart: Omitted — AbbVie has been a public NYSE issuer since Jan 1, 2013 spin-off.",
    ])
    (CHARTS_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n")
    print(f"\nGenerated {len(items)} charts and chart_index.txt successfully!")
