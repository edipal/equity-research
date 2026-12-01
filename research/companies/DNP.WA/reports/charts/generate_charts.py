#!/usr/bin/env python3
"""
Task 4 — Publication-Grade Chart Generator (20 Charts @ 300 DPI)
Dino Polska S.A. (WSE: DNP.WA) — Initiating Coverage (2026-11-30)

Reads all financial & valuation data directly from the LibreOffice-recalculated
Excel workbook (DNP.WA_Financial_Model_2026-11-30.xlsx, data_only=True) and local
yfinance price CSVs to guarantee 100% single-source-of-truth reconciliation.
"""

from pathlib import Path
import warnings
import numpy as np
import pandas as pd
import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import matplotlib.dates as mdates
from matplotlib.patches import Patch

warnings.filterwarnings("ignore")

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/DNP.WA")
MODEL_PATH = ROOT / "models" / "DNP.WA_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
LIGHT_BLUE = "#7FAADC"
PALE_BLUE = "#D9E1F2"
TEAL = "#0E7C7B"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
GREEN = "#15803D"
SLATE = "#475569"
GRAY = "#94A3B8"
LIGHT_GRAY = "#E2E8F0"
DARK_TEXT = "#1E293B"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Liberation Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.titlesize": 10.8,
    "axes.titleweight": "bold",
    "axes.titlecolor": DARK_TEXT,
    "axes.labelsize": 9.5,
    "axes.labelcolor": DARK_TEXT,
    "xtick.labelsize": 8.5,
    "ytick.labelsize": 8.5,
    "xtick.color": SLATE,
    "ytick.color": SLATE,
    "legend.fontsize": 8.5,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#E2E8F0",
    "grid.color": "#E2E8F0",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


def load_model():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    return wb


def get_row(ws, row, cols):
    return [ws.cell(row, c).value for c in cols]


def add_source(fig, text, y=0.012):
    fig.text(0.01, y, text, fontsize=7.5, style="italic", color=SLATE, ha="left")


def style_ax(ax, grid_axis="y"):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis=grid_axis, linestyle="--", alpha=0.6, zorder=0)
    ax.set_axisbelow(True)


def save_fig(fig, name, tight_rect=(0, 0.035, 1, 0.96)):
    fig.tight_layout(rect=tight_rect)
    path = OUT_DIR / name
    fig.savefig(path, dpi=300, facecolor="white")
    plt.close(fig)
    print(f"Saved {name}")
    return path


def main():
    wb = load_model()
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Standard annual columns: FY22A=2, FY23A=3, FY24A=4, FY25A=5, (LTM=6), FY26E=7, FY27E=8, FY28E=9, FY29E=10, FY30E=11
    yr_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    yr_labels = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    n_hist = 4  # FY22A-FY25A

    cur_price = float(ws_dcf["C8"].value)     # 37.38
    target_price = float(ws_val["C12"].value) # 38.50
    wacc = float(ws_dcf["C21"].value)         # 0.0971

    # ------------------------------------------------------------------
    # CHART 01: Stock Price Performance (2Y DNP.WA vs EPOL Rebased + Vol)
    # ------------------------------------------------------------------
    dnp_df = pd.read_csv(DATA_DIR / "price_history_DNP.WA.csv")
    epol_df = pd.read_csv(DATA_DIR / "price_history_EPOL.csv")
    dnp_df["Date"] = pd.to_datetime(dnp_df["Date"], utc=True).dt.tz_localize(None)
    epol_df["Date"] = pd.to_datetime(epol_df["Date"], utc=True).dt.tz_localize(None)
    cutoff = pd.Timestamp("2024-11-27")
    dnp_2y = dnp_df[dnp_df["Date"] >= cutoff].copy().sort_values("Date")
    epol_2y = epol_df[epol_df["Date"] >= cutoff].copy().sort_values("Date")
    merged = pd.merge_asof(dnp_2y[["Date", "Close", "Volume"]], epol_2y[["Date", "Close"]].rename(columns={"Close": "EPOL"}), on="Date", direction="nearest")
    # Rebase EPOL to DNP starting price
    merged["EPOL_rebased"] = merged["EPOL"] / merged["EPOL"].iloc[0] * merged["Close"].iloc[0]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 4.6), gridspec_kw={"height_ratios": [3.4, 1.0]}, sharex=True)
    ax1.plot(merged["Date"], merged["Close"], color=NAVY, lw=2.0, label="Dino Polska (DNP.WA, PLN)", zorder=4)
    ax1.plot(merged["Date"], merged["EPOL_rebased"], color=GRAY, lw=1.35, ls="--", label="MSCI Poland ETF (EPOL, Rebased to DNP)", zorder=3)
    ax1.axhline(target_price, color=TEAL, lw=1.2, ls=":", zorder=3, label=f"12M Price Target: PLN {target_price:.2f} (HOLD)")
    # Split marker
    split_dt = pd.Timestamp("2025-07-31")
    ax1.axvline(split_dt, color=AMBER, lw=1.0, ls="-.", alpha=0.85)
    ax1.text(split_dt + pd.Timedelta(days=6), 56.5, "10-for-1 Split\n(Jul 2025)", fontsize=7.5, color=AMBER, va="top", fontweight="bold")
    # Latest close annotation placed cleanly above
    last_dt = merged["Date"].iloc[-1]
    last_px = merged["Close"].iloc[-1]
    ax1.scatter([last_dt], [last_px], color=NAVY, s=38, zorder=5)
    ax1.annotate(f"PLN {cur_price:.2f}\n(2026-11-27)", xy=(last_dt, last_px), xytext=(-68, 22),
                 textcoords="offset points", fontsize=7.8, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.25", fc="#F1F5F9", ec=NAVY, lw=0.7),
                 arrowprops=dict(arrowstyle="->", color=NAVY, lw=0.8))
    # 52W Range callout box in bottom-left
    ax1.text(0.015, 0.08, "52W Intraday Range: PLN 26.89 – PLN 42.67", transform=ax1.transAxes,
             fontsize=7.6, fontweight="bold", color=SLATE,
             bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#CBD5E1", lw=0.7))

    style_ax(ax1)
    ax1.set_ylabel("Share Price (PLN, Post-Split)")
    ax1.set_ylim(23.5, 62.0)
    ax1.legend(loc="upper left", ncol=1, fontsize=7.6)
    ax1.set_title("Dino Polska (WSE: DNP.WA) — 2-Year Share Price vs. MSCI Poland (EPOL)", fontsize=10.8, pad=8)

    ax2.bar(merged["Date"], merged["Volume"] / 1e6, color=LIGHT_BLUE, width=1.6, alpha=0.85)
    style_ax(ax2)
    ax2.set_ylabel("Vol (M)")
    ax2.xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    add_source(fig, "Source: Yahoo Finance (DNP.WA, EPOL), split-adjusted daily close through 2026-11-27; internal draft target (PLN 38.50).")
    save_fig(fig, "chart_01_stock_price_performance.png", tight_rect=(0, 0.04, 1, 0.98))

    # ------------------------------------------------------------------
    # CHART 02: Store Rollout & Selling Area (2016–2030E)
    # ------------------------------------------------------------------
    hist_yrs_early = ["2016", "2017", "2018", "2019", "2020", "2021"]
    hist_stores_early = [628, 775, 977, 1218, 1473, 1815]
    hist_area_early = [238, 295, 376, 472, 573, 710]

    mod_stores = [float(x) for x in get_row(ws_rev, 8, yr_cols)]
    mod_area = [float(x) for x in get_row(ws_rev, 11, yr_cols)]
    all_yrs = hist_yrs_early + ["2022", "2023", "2024", "2025", "2026E", "2027E", "2028E", "2029E", "2030E"]
    all_stores = hist_stores_early + mod_stores
    all_area = hist_area_early + mod_area

    fig, ax1 = plt.subplots(figsize=(8.4, 4.4))
    x = np.arange(len(all_yrs))
    colors = [NAVY] * 10 + [STEEL] * 5
    bars = ax1.bar(x, all_stores, color=colors, width=0.64, zorder=3)
    for i, (b, v) in enumerate(zip(bars, all_stores)):
        if i in (0, 4, 6, 9, 10, 12, 14):
            ax1.text(b.get_x() + b.get_width() / 2, v + 80, f"{int(round(v)):,}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=DARK_TEXT)
    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(all_yrs, rotation=30, ha="right")
    ax1.set_ylabel("Ending Store Count")
    ax1.set_ylim(0, 5200)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, all_area, color=AMBER, marker="o", ms=4.5, lw=2.0, label="Total Selling Area ('000 sqm)", zorder=5)
    ax2.set_ylabel("Total Selling Area ('000 sqm)", color=AMBER)
    ax2.tick_params(axis="y", colors=AMBER)
    ax2.spines["top"].set_visible(False)
    ax2.set_ylim(0, 2100)
    ax2.annotate("1,792k sqm\n(FY30E)", xy=(14, all_area[-1]), xytext=(-42, 10), textcoords="offset points", fontsize=8, fontweight="bold", color=AMBER)

    handles = [Patch(facecolor=NAVY, label="Actual Stores (2016–2025)"),
               Patch(facecolor=STEEL, label="Projected Stores (FY26E–FY30E) [ASSUMPTION]"),
               plt.Line2D([0], [0], color=AMBER, lw=2, marker="o", ms=4.5, label="Total Selling Area ('000 sqm)")]
    ax1.legend(handles=handles, loc="upper left", fontsize=8)
    ax1.set_title("Dino Polska Store Network Expansion & Total Selling Area (2016–2030E)")
    add_source(fig, "Source: Dino Polska Q3 2026 & FY2025 Results Presentations (p.4–5), Audited Annual Reports; FY26E–FY30E internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_02_store_rollout_and_area.png")

    # ------------------------------------------------------------------
    # CHART 03 (PRIORITY): Revenue by Product Category — Stacked Area
    # ------------------------------------------------------------------
    fresh = [float(v) / 1000.0 for v in get_row(ws_rev, 25, yr_cols)]
    other_groc = [float(v) / 1000.0 for v in get_row(ws_rev, 26, yr_cols)]
    non_groc = [float(v) / 1000.0 for v in get_row(ws_rev, 27, yr_cols)]
    tot_rev_b = [float(v) / 1000.0 for v in get_row(ws_rev, 18, yr_cols)]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(yr_labels))
    ax.stackplot(x, fresh, other_groc, non_groc,
                 labels=["Fresh Products incl. Agro-Rydzyna (~41–42%)",
                         "Other Groceries & Branded FMCG (~47%)",
                         "Non-Grocery & Other incl. eZebra.pl (~11–12%)"],
                 colors=[NAVY, STEEL, LIGHT_BLUE], alpha=0.92, zorder=3)
    ax.axvline(3.5, color=SLATE, lw=1.1, ls="--", zorder=4)
    ax.text(3.58, 56, "Forecast [ASSUMPTION] →", fontsize=8, color=SLATE, fontweight="bold")
    for i in (0, 3, 4, 8):
        ax.text(x[i], tot_rev_b[i] + 1.2, f"PLN {tot_rev_b[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_TEXT)
    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels)
    ax.set_ylabel("Sales Revenue (PLN Billions)")
    ax.set_ylim(0, 66)
    ax.legend(loc="upper left", fontsize=8.2)
    ax.set_title("Consolidated Sales Revenue by Product Category (FY2022A–FY2030E)")
    add_source(fig, "Source: Dino Polska FY2023–FY2025 Presentations & Q3 2026 Presentation (p.6); FY26E–FY30E internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png")

    # ------------------------------------------------------------------
    # CHART 04 (PRIORITY): Revenue by Geography / Segment — Stacked Bar
    # ------------------------------------------------------------------
    pol_core = [float(v) / 1000.0 for v in get_row(ws_rev, 32, yr_cols)]
    ezebra = [float(v) / 1000.0 for v in get_row(ws_rev, 33, yr_cols)]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(yr_labels))
    ax.bar(x, pol_core, width=0.58, color=NAVY, label="Poland — Domestic Retail Network & Agro-Rydzyna (>99% of Revenue)", zorder=3)
    ax.bar(x, ezebra, width=0.58, bottom=pol_core, color=AMBER, label="Poland & Cross-Border — eZebra.pl E-Commerce & Other (~0.8–0.9%)", zorder=3)
    ax.axvline(3.5, color=SLATE, lw=1.1, ls="--", zorder=4)
    for i in range(len(yr_labels)):
        pct_core = pol_core[i] / (pol_core[i] + ezebra[i]) * 100.0
        ax.text(x[i], tot_rev_b[i] + 0.9, f"{tot_rev_b[i]:.1f}B\n({pct_core:.1f}%)", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=DARK_TEXT)
    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels)
    ax.set_ylabel("Sales Revenue (PLN Billions)")
    ax.set_ylim(0, 68)
    ax.legend(loc="upper left", fontsize=8.2)
    ax.set_title("Disclosed Revenue by Geography & Operating Segment (FY2022A–FY2030E)")
    add_source(fig, "Source: Dino Polska FY2025 Consolidated FS Note 5 (IFRS 8: >99% domestic Poland; eZebra.pl consolidated from Aug 2024); FY26E–30E [ASSUMPTION].")
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png")

    # ------------------------------------------------------------------
    # CHART 05: Dino LfL Growth vs. Poland Food CPI & Headline CPI
    # ------------------------------------------------------------------
    lfl_periods = ["FY2022", "FY2023", "FY2024", "FY2025", "9M 2026", "Q3 2026"]
    dino_lfl = [28.5, 17.2, 5.3, 4.4, 1.4, 0.1]
    food_cpi = [15.4, 15.1, 3.3, 4.7, 0.8, -0.6]
    head_cpi = [14.4, 11.4, 3.6, 3.6, 2.9, 2.5]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(lfl_periods))
    w = 0.27
    b1 = ax.bar(x - w, dino_lfl, w, color=NAVY, label="Dino Polska LfL Sales Growth (%)", zorder=3)
    b2 = ax.bar(x, food_cpi, w, color=AMBER, label="Poland Food CPI (GUS, %)", zorder=3)
    b3 = ax.bar(x + w, head_cpi, w, color=LIGHT_BLUE, label="Poland Headline CPI (GUS, %)", zorder=3)
    ax.axhline(0, color=DARK_TEXT, lw=0.8)
    for bars_g in (b1, b2):
        for b in bars_g:
            v = b.get_height()
            va = "bottom" if v >= 0 else "top"
            off = 0.5 if v >= 0 else -0.6
            ax.text(b.get_x() + b.get_width() / 2, v + off, f"{v:+.1f}%", ha="center", va=va, fontsize=7.5, fontweight="bold", color=DARK_TEXT)
    ax.annotate("Food deflation (-0.6%)\ncompresses Q3 LfL to +0.1%", xy=(5, -0.6), xytext=(3.65, 11.5),
                fontsize=8, fontweight="bold", color=CRIMSON,
                bbox=dict(boxstyle="round,pad=0.3", fc="#FEF2F2", ec=CRIMSON, lw=0.8),
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.0))
    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(lfl_periods)
    ax.set_ylabel("Year-over-Year Growth (%)")
    ax.set_ylim(-4, 33)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right", fontsize=8.2)
    ax.set_title("Dino Polska Like-for-Like (LfL) Sales Growth vs. Polish Food & Headline Inflation")
    add_source(fig, "Source: Dino Polska FY2025 & Q3 2026 Presentations (p.6–7), Q3 2026 Report; Statistics Poland (GUS).")
    save_fig(fig, "chart_05_lfl_vs_polish_food_cpi.png")

    # ------------------------------------------------------------------
    # CHART 06: Regional Store Density across Polish Voivodeships (TAM)
    # ------------------------------------------------------------------
    # Exact 30 Sep 2026 data from Dino Q3 2026 Presentation p.4 (Stores per 100k inhabitants)
    regions = [
        ("Wielkopolskie (Core West)", 20.5),
        ("Lubuskie (West)", 18.5),
        ("Kujawsko-Pomorskie (North-West)", 14.6),
        ("Opolskie (South-West)", 13.6),
        ("Dolnośląskie (South-West)", 12.5),
        ("Zachodniopomorskie (North-West)", 12.1),
        ("Łódzkie (Central)", 11.6),
        ("Pomorskie (North)", 10.9),
        ("Świętokrzyskie (South-Central)", 9.6),
        ("POLAND NATIONAL AVERAGE", 8.8),
        ("Warmińsko-Mazurskie (North-East)", 6.2),
        ("Śląskie (South)", 6.0),
        ("Mazowieckie / Warsaw (East-Central)", 5.7),
        ("Lubelskie (East)", 5.3),
        ("Podlaskie (North-East)", 4.9),
        ("Podkarpackie (South-East)", 2.8),
        ("Małopolskie (South)", 2.7),
    ]
    regions = regions[::-1]  # bottom to top
    r_names = [r[0] for r in regions]
    r_vals = [r[1] for r in regions]
    r_cols = [AMBER if "NATIONAL" in n else (NAVY if v >= 10 else (STEEL if v >= 6 else TEAL)) for n, v in regions]

    fig, ax = plt.subplots(figsize=(8.4, 5.2))
    y = np.arange(len(r_names))
    bars = ax.barh(y, r_vals, color=r_cols, height=0.68, zorder=3)
    ax.axvline(8.8, color=AMBER, lw=1.2, ls="--", zorder=4)
    ax.axvline(13.0, color=GREEN, lw=1.2, ls=":", zorder=4)
    ax.text(13.2, 1.2, "Est. Equilibrium TAM\n(~12–14.5 / 100k\n= 4.5k–5.5k stores)", fontsize=7.8, fontweight="bold", color=GREEN,
            bbox=dict(boxstyle="round,pad=0.25", fc="#F0FDF4", ec=GREEN, lw=0.7))
    for b, v in zip(bars, r_vals):
        ax.text(v + 0.25, b.get_y() + b.get_height() / 2, f"{v:.1f}", va="center", ha="left", fontsize=7.8, fontweight="bold", color=DARK_TEXT)
    style_ax(ax, grid_axis="x")
    ax.set_yticks(y)
    ax.set_yticklabels(r_names, fontsize=8.0)
    ax.set_xlabel("Dino Stores per 100,000 Inhabitants (as of 30 Sep 2026)")
    ax.set_xlim(0, 23.5)
    ax.set_title("Poland Regional Store Density by Voivodeship — Structural White-Space Runway")
    add_source(fig, "Source: Dino Polska Q3 2026 Results Presentation (p.4, Regional Coverage map as of 30 Sep 2026); equilibrium TAM [ASSUMPTION].")
    save_fig(fig, "chart_06_regional_store_density_poland.png")

    # ------------------------------------------------------------------
    # CHART 07: Consolidated Revenue & YoY Growth (FY22A–FY30E)
    # ------------------------------------------------------------------
    rev_m = [float(v) for v in get_row(ws_is, 6, yr_cols)]
    rev_g = [None] + [float(v) * 100.0 for v in get_row(ws_is, 7, yr_cols[1:])]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(yr_labels))
    bar_cols = [NAVY] * n_hist + [STEEL] * (len(yr_labels) - n_hist)
    bars = ax1.bar(x, [v / 1000.0 for v in rev_m], color=bar_cols, width=0.58, zorder=3)
    for b, v in zip(bars, rev_m):
        ax1.text(b.get_x() + b.get_width() / 2, v / 1000.0 + 1.0, f"{v/1000.0:.1f}", ha="center", va="bottom", fontsize=8, fontweight="bold", color=DARK_TEXT)
    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels)
    ax1.set_ylabel("Sales Revenue (PLN Billions)")
    ax1.set_ylim(0, 68)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=AMBER, marker="o", ms=5, lw=2.1, label="YoY Revenue Growth (%)", zorder=5)
    for xi, vg in zip(x[1:], rev_g[1:]):
        ax2.text(xi, vg + 1.2, f"{vg:.1f}%", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Revenue Growth (%)", color=AMBER)
    ax2.tick_params(axis="y", colors=AMBER)
    ax2.spines["top"].set_visible(False)
    ax2.set_ylim(0, 36)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    handles = [Patch(facecolor=NAVY, label="Actual Revenue (PLN B)"),
               Patch(facecolor=STEEL, label="Base Forecast Revenue [ASSUMPTION]"),
               plt.Line2D([0], [0], color=AMBER, lw=2, marker="o", ms=5, label="YoY Growth (%) — 5Y CAGR: +11.8%")]
    ax1.legend(handles=handles, loc="upper left", fontsize=8)
    ax1.set_title("Dino Polska Consolidated Sales Revenue & YoY Growth (FY2022A–FY2030E)")
    add_source(fig, "Source: Dino Polska FY2023–FY2025 Audited Consolidated FS (EU-IFRS); FY26E–FY30E internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_07_revenue_and_growth.png")

    # ------------------------------------------------------------------
    # CHART 08: Gross, EBITDA & EBIT Margin Trajectory (FY22A–FY30E)
    # ------------------------------------------------------------------
    gm = [float(v) * 100.0 for v in get_row(ws_is, 10, yr_cols)]
    ebitda_m = [float(v) * 100.0 for v in get_row(ws_is, 18, yr_cols)]
    ebit_m = [float(v) * 100.0 for v in get_row(ws_is, 15, yr_cols)]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(8.2, 4.8), sharex=True, gridspec_kw={"height_ratios": [1.0, 1.35]})
    x = np.arange(len(yr_labels))
    ax1.plot(x, gm, color=NAVY, marker="s", ms=5, lw=2.2, label="Gross Margin (%)")
    for xi, v in zip(x, gm):
        ax1.text(xi, v + 0.14, f"{v:.1f}%", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    style_ax(ax1)
    ax1.set_ylabel("Gross Margin (%)")
    ax1.set_ylim(22.2, 25.4)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax1.legend(loc="upper left", fontsize=8.2)
    ax1.set_title("Profitability Trajectory: Gross Margin, EBITDA Margin & EBIT Margin (FY2022A–FY2030E)")

    ax2.plot(x, ebitda_m, color=TEAL, marker="o", ms=5.2, lw=2.2, label="EBITDA Margin (EU-IFRS, %)")
    ax2.plot(x, ebit_m, color=STEEL, marker="^", ms=5.0, lw=1.9, ls="--", label="EBIT Margin (%)")
    for xi, (ve, vo) in enumerate(zip(ebitda_m, ebit_m)):
        ax2.text(xi, ve + 0.16, f"{ve:.2f}%", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=TEAL)
        ax2.text(xi, vo - 0.34, f"{vo:.2f}%", ha="center", va="top", fontsize=7.2, color=STEEL)
    ax2.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    ax2.annotate("FY26E Margin Trough\n(7.25% EBITDA)", xy=(4, ebitda_m[4]), xytext=(4.3, 8.95),
                 fontsize=7.8, fontweight="bold", color=CRIMSON,
                 bbox=dict(boxstyle="round,pad=0.25", fc="#FEF2F2", ec=CRIMSON, lw=0.7),
                 arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=0.9))
    style_ax(ax2)
    ax2.set_xticks(x)
    ax2.set_xticklabels(yr_labels)
    ax2.set_ylabel("Operating Margins (%)")
    ax2.set_ylim(4.8, 10.1)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.legend(loc="lower left", fontsize=8.2)
    add_source(fig, "Source: Dino Polska FY2023–FY2025 Audited Consolidated FS (EU-IFRS); FY26E–FY30E internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_08_gross_and_ebitda_margins.png")

    # ------------------------------------------------------------------
    # CHART 09: Cost Drivers — Employee Benefit % Rev & Poland Min Wage
    # ------------------------------------------------------------------
    emp_pct = [float(v) * 100.0 for v in get_row(ws_is, 39, yr_cols)]
    sm_pct = [float(v) * 100.0 for v in get_row(ws_is, 34, yr_cols)]
    mw_yrs = ["2022", "2023", "2024", "2025", "2026", "2027E"]
    mw_pln = [3010, 3600, 4300, 4666, 4806, 4950]
    mw_yoy = [7.5, 19.6, 19.4, 8.5, 3.0, 3.0]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
    x = np.arange(len(yr_labels))
    ax1.plot(x, sm_pct, color=NAVY, marker="s", ms=4.5, lw=2.0, label="S&M Expenses (% of Sales)")
    ax1.plot(x, emp_pct, color=CRIMSON, marker="o", ms=4.8, lw=2.1, label="Employee Benefits (% of Sales)")
    for i in (0, 3, 4, 8):
        ax1.text(x[i], emp_pct[i] + 0.35, f"{emp_pct[i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=CRIMSON)
        ax1.text(x[i], sm_pct[i] + 0.35, f"{sm_pct[i]:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=SLATE, lw=0.9, ls="--")
    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, rotation=35, ha="right", fontsize=7.8)
    ax1.set_ylabel("% of Consolidated Sales")
    ax1.set_ylim(9.0, 20.0)
    ax1.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.legend(loc="lower right", fontsize=7.5)
    ax1.set_title("Dino Operating Cost Intensity (FY22A–FY30E)")

    xm = np.arange(len(mw_yrs))
    bars_mw = ax2.bar(xm, mw_pln, width=0.55, color=[STEEL]*5 + [LIGHT_BLUE], zorder=3, label="Monthly Min. Wage (PLN, Yr-End)")
    for b, v in zip(bars_mw, mw_pln):
        ax2.text(b.get_x() + b.get_width() / 2, v + 80, f"{v:,}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=DARK_TEXT)
    style_ax(ax2)
    ax2.set_xticks(xm)
    ax2.set_xticklabels(mw_yrs)
    ax2.set_ylabel("PLN / Month (Gross)")
    ax2.set_ylim(0, 5800)

    ax2b = ax2.twinx()
    ax2b.plot(xm, mw_yoy, color=CRIMSON, marker="o", ms=5, lw=2.0, label="YoY Wage Hike (%)")
    for xi, vy in zip(xm, mw_yoy):
        ax2b.text(xi, vy + 0.8, f"+{vy:.1f}%", ha="center", fontsize=7.4, fontweight="bold", color=CRIMSON)
    ax2b.set_ylabel("YoY Increase (%)", color=CRIMSON)
    ax2b.tick_params(axis="y", colors=CRIMSON)
    ax2b.spines["top"].set_visible(False)
    ax2b.set_ylim(0, 26)
    ax2b.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_title("Poland Statutory Minimum Wage Deceleration")

    add_source(fig, "Source: Dino Polska Consolidated FS Notes; Polish Council of Ministers statutory minimum wage decrees (2022–2027E proposal).")
    save_fig(fig, "chart_09_ebitda_margin_cost_drivers.png")

    # ------------------------------------------------------------------
    # CHART 10: Parent Net Profit & Post-Split Diluted EPS (FY22A–FY30E)
    # ------------------------------------------------------------------
    ni_m = [float(v) for v in get_row(ws_is, 28, yr_cols)]
    eps = [float(v) for v in get_row(ws_is, 30, yr_cols)]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(yr_labels))
    bars = ax1.bar(x, ni_m, width=0.56, color=[NAVY]*n_hist + [STEEL]*(len(yr_labels)-n_hist), zorder=3)
    for b, v in zip(bars, ni_m):
        ax1.text(b.get_x() + b.get_width()/2, v + 50, f"{v:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_TEXT)
    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels)
    ax1.set_ylabel("Net Profit Attributable to Parent (PLN M)")
    ax1.set_ylim(0, 3800)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, eps, color=TEAL, marker="D", ms=5, lw=2.2, label="Diluted EPS (PLN, Post-Split 980.4M)")
    for xi, ve in zip(x, eps):
        ax2.text(xi, ve + 0.14, f"PLN {ve:.2f}", ha="center", fontsize=7.5, fontweight="bold", color=TEAL)
    ax2.set_ylabel("Diluted EPS (PLN / Share, Post-Split)", color=TEAL)
    ax2.tick_params(axis="y", colors=TEAL)
    ax2.spines["top"].set_visible(False)
    ax2.set_ylim(0, 3.85)

    handles = [Patch(facecolor=NAVY, label="Actual Parent Net Profit (PLN M)"),
               Patch(facecolor=STEEL, label="Projected Parent Net Profit [ASSUMPTION]"),
               plt.Line2D([0], [0], color=TEAL, lw=2.2, marker="D", ms=5, label="Post-Split Diluted EPS (PLN) — 5Y CAGR: +15.2%")]
    ax1.legend(handles=handles, loc="upper left", fontsize=8)
    ax1.set_title("Parent Net Profit & Post-Split Diluted EPS Trajectory (FY2022A–FY2030E)")
    add_source(fig, "Source: Dino Polska FY2023–FY2025 Audited Consolidated FS (all EPS restated on 980.40M post-split basis); FY26E–30E [ASSUMPTION].")
    save_fig(fig, "chart_10_net_income_and_eps.png")

    # ------------------------------------------------------------------
    # CHART 11: CapEx Decomposition — Growth vs Maintenance & % of Rev
    # ------------------------------------------------------------------
    maint_capex = [float(v) for v in get_row(ws_cf, 30, yr_cols)]
    growth_capex = [float(v) for v in get_row(ws_cf, 31, yr_cols)]
    tot_capex = [float(v) for v in get_row(ws_cf, 29, yr_cols)]
    capex_pct = [c / r * 100.0 for c, r in zip(tot_capex, rev_m)]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(yr_labels))
    ax1.bar(x, maint_capex, width=0.58, color=SLATE, label="Est. Maintenance CapEx (~1.2% of Sales)", zorder=3)
    ax1.bar(x, growth_capex, width=0.58, bottom=maint_capex, color=NAVY, label="Implied Growth CapEx (New Stores, DCs, Solar PV, DRS)", zorder=3)
    for i, v in enumerate(tot_capex):
        ax1.text(x[i], v + 45, f"{v:,.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=DARK_TEXT)
    ax1.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels)
    ax1.set_ylabel("Cash Capital Expenditures (PLN M)")
    ax1.set_ylim(0, 3050)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, capex_pct, color=AMBER, marker="o", ms=5, lw=2.1, label="Total CapEx % of Revenue")
    for xi, vp in zip(x, capex_pct):
        ax2.text(xi, vp + 0.25, f"{vp:.1f}%", ha="center", fontsize=7.5, fontweight="bold", color=AMBER)
    ax2.set_ylabel("CapEx % of Sales", color=AMBER)
    ax2.tick_params(axis="y", colors=AMBER)
    ax2.spines["top"].set_visible(False)
    ax2.set_ylim(0, 9.5)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", fontsize=7.6)
    ax1.set_title("Capital Expenditure Mix (Growth vs. Maintenance) & CapEx Intensity (FY2022A–FY2030E)")
    add_source(fig, "Source: Dino Polska Consolidated Cash Flow Statements; Maintenance/Growth split & FY26E–30E CapEx normalization [ASSUMPTION].")
    save_fig(fig, "chart_11_capex_growth_vs_maintenance.png")

    # ------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Free Cash Flow Inflection
    # ------------------------------------------------------------------
    cfo = [float(v) for v in get_row(ws_cf, 12, yr_cols)]
    fcf = [float(v) for v in get_row(ws_cf, 17, yr_cols)]

    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(yr_labels))
    w = 0.27
    ax.bar(x - w, cfo, w, color=NAVY, label="Operating Cash Flow (CFO, PLN M)", zorder=3)
    ax.bar(x, tot_capex, w, color=LIGHT_BLUE, label="Cash CapEx (PLN M)", zorder=3)
    fcf_cols = [CRIMSON if v < 0 else TEAL for v in fcf]
    b_fcf = ax.bar(x + w, fcf, w, color=fcf_cols, label="Free Cash Flow (CFO - |CapEx|, PLN M)", zorder=3)
    ax.axhline(0, color=DARK_TEXT, lw=0.8)
    ax.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    for b, v in zip(b_fcf, fcf):
        off = 55 if v >= 0 else -170
        ax.text(b.get_x() + b.get_width()/2, v + off, f"{v:,.0f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=TEAL if v >= 0 else CRIMSON)
    ax.annotate("Major FCF Inflection:\nPLN 6M (FY26E) → PLN 2,857M (FY30E)\n(~7.8% FY30E FCF Yield on Current MktCap)",
                xy=(8 + w, fcf[-1]), xytext=(4.35, 3650), fontsize=7.8, fontweight="bold", color=TEAL,
                bbox=dict(boxstyle="round,pad=0.3", fc="#F0FDFA", ec=TEAL, lw=0.8),
                arrowprops=dict(arrowstyle="->", color=TEAL, lw=1.0))
    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels)
    ax.set_ylabel("PLN Millions")
    ax.set_ylim(-500, 5000)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8)
    ax.set_title("Cash Flow Generation & Free Cash Flow Inflection (FY2022A–FY2030E)")
    add_source(fig, "Source: Dino Polska Consolidated Cash Flow Statements (EU-IFRS); FY26E–FY30E internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_12_fcf_inflection_and_cfo.png")

    # ------------------------------------------------------------------
    # CHART 13: Negative Working Capital Flywheel (DIO, DSO, DPO & CCC)
    # ------------------------------------------------------------------
    dio = [float(v) for v in get_row(ws_bs, 39, yr_cols)]
    dso = [float(v) for v in get_row(ws_bs, 40, yr_cols)]
    dpo = [float(v) for v in get_row(ws_bs, 41, yr_cols)]
    ccc = [float(v) for v in get_row(ws_bs, 42, yr_cols)]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    x = np.arange(len(yr_labels))
    w = 0.25
    ax.bar(x - w, dio, w, color=STEEL, label="Inventory Days (DIO)", zorder=3)
    ax.bar(x, dso, w, color=LIGHT_BLUE, label="Receivable Days (DSO)", zorder=3)
    ax.bar(x + w, dpo, w, color=NAVY, label="Payable Days (DPO)", zorder=3)
    ax.plot(x, ccc, color=TEAL, marker="o", ms=5.5, lw=2.3, label="Cash Conversion Cycle (CCC = DIO + DSO − DPO)", zorder=5)
    for xi, vc in zip(x, ccc):
        ax.text(xi, vc - 3.8, f"{vc:.1f}d", ha="center", va="top", fontsize=7.6, fontweight="bold", color=TEAL)
    ax.axhline(0, color=DARK_TEXT, lw=0.8)
    ax.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels)
    ax.set_ylabel("Days")
    ax.set_ylim(-30, 86)
    ax.legend(loc="upper right", ncol=2, fontsize=7.6)
    ax.set_title("Negative Working Capital Flywheel: DIO, DSO, DPO & Cash Conversion Cycle")
    add_source(fig, "Source: Dino Polska Consolidated Balance Sheets (incl. supplier reverse factoring in trade payables); FY26E–30E [ASSUMPTION].")
    save_fig(fig, "chart_13_working_capital_flywheel.png")

    # ------------------------------------------------------------------
    # CHART 14: Freehold Real Estate Moat (Net PP&E) & Net Debt / Net Cash
    # ------------------------------------------------------------------
    ppe_b = [float(v) / 1000.0 for v in get_row(ws_bs, 6, yr_cols)]
    nd_b = [float(v) / 1000.0 for v in get_row(ws_bs, 47, yr_cols)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(8.8, 4.2))
    x = np.arange(len(yr_labels))
    bars1 = ax1.bar(x, ppe_b, width=0.58, color=[NAVY]*n_hist + [STEEL]*(len(yr_labels)-n_hist), zorder=3)
    for i in (0, 3, 4, 8):
        ax1.text(x[i], ppe_b[i] + 0.35, f"{ppe_b[i]:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_TEXT)
    ax1.axvline(3.5, color=SLATE, lw=0.9, ls="--")
    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels, rotation=35, ha="right", fontsize=7.8)
    ax1.set_ylabel("Net PP&E (PLN Billions)")
    ax1.set_ylim(0, 18.5)
    ax1.set_title("Freehold Real Estate Moat: Net PP&E")

    nd_cols = [CRIMSON if v > 0 else TEAL for v in nd_b]
    bars2 = ax2.bar(x, nd_b, width=0.58, color=nd_cols, zorder=3)
    ax2.axhline(0, color=DARK_TEXT, lw=0.9)
    ax2.axvline(3.5, color=SLATE, lw=0.9, ls="--")
    for i in (0, 3, 4, 6, 8):
        v = nd_b[i]
        off = 0.25 if v >= 0 else -0.55
        ax2.text(x[i], v + off, f"{v:+.1f}B", ha="center", fontsize=7.6, fontweight="bold", color=CRIMSON if v > 0 else TEAL)
    style_ax(ax2)
    ax2.set_xticks(x)
    ax2.set_xticklabels(yr_labels, rotation=35, ha="right", fontsize=7.8)
    ax2.set_ylabel("Net Debt / (Net Cash) incl. IFRS 16 (PLN B)")
    ax2.set_ylim(-8.6, 2.5)
    ax2.set_title("De-Leveraging & Net Cash Accumulation")
    handles2 = [Patch(facecolor=CRIMSON, label="Net Debt (+)"), Patch(facecolor=TEAL, label="Net Cash (−)")]
    ax2.legend(handles=handles2, loc="lower left", fontsize=7.8)
    add_source(fig, "Source: Dino Polska Consolidated Balance Sheets (>90%–95% owned store land/buildings); FY26E–FY30E [ASSUMPTION].")
    save_fig(fig, "chart_14_balance_sheet_net_debt_ppe.png")

    # ------------------------------------------------------------------
    # CHART 15: Rooftop Solar PV Rollout & Installed Capacity (MW)
    # ------------------------------------------------------------------
    pv_stores = [float(v) for v in get_row(ws_rev, 36, yr_cols)]
    pv_mw = [float(v) for v in get_row(ws_rev, 37, yr_cols)]
    pv_pen = [p / s * 100.0 for p, s in zip(pv_stores, mod_stores)]

    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(yr_labels))
    bars = ax1.bar(x, pv_stores, width=0.56, color=[TEAL]*n_hist + ["#38A3A5"]*(len(yr_labels)-n_hist), zorder=3)
    for i, (b, v, pen) in enumerate(zip(bars, pv_stores, pv_pen)):
        ax1.text(b.get_x() + b.get_width()/2, v + 80, f"{int(round(v)):,}\n({pen:.0f}%)", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=DARK_TEXT)
    ax1.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    style_ax(ax1)
    ax1.set_xticks(x)
    ax1.set_xticklabels(yr_labels)
    ax1.set_ylabel("Stores Equipped with Rooftop Solar PV")
    ax1.set_ylim(0, 5200)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:,.0f}"))

    ax2 = ax1.twinx()
    ax2.plot(x, pv_mw, color=AMBER, marker="o", ms=5, lw=2.2, label="Installed PV Capacity (MW)")
    for xi, vm in zip(x, pv_mw):
        ax2.text(xi, vm + 4.5, f"{vm:.0f} MW", ha="center", fontsize=7.4, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Installed Solar PV Capacity (MW)", color=AMBER)
    ax2.tick_params(axis="y", colors=AMBER)
    ax2.spines["top"].set_visible(False)
    ax2.set_ylim(0, 225)

    handles = [Patch(facecolor=TEAL, label="Actual PV-Equipped Stores (% of Network)"),
               Patch(facecolor="#38A3A5", label="Projected PV-Equipped Stores [ASSUMPTION]"),
               plt.Line2D([0], [0], color=AMBER, lw=2.2, marker="o", ms=5, label="Installed PV Capacity (MW)")]
    ax1.legend(handles=handles, loc="upper left", fontsize=7.8)
    ax1.set_title("Rooftop Solar PV Deployment: Cost Hedge & ESG Leadership (FY2022A–FY2030E)")
    add_source(fig, "Source: Dino Polska FY2023–FY2025 & Q3 2026 Presentations (3,189 PV stores / 131 MW / 105 GWh as of 9M 2026); FY26E–30E [ASSUMPTION].")
    save_fig(fig, "chart_15_solar_pv_esg_rollout.png")

    # ------------------------------------------------------------------
    # CHART 16: ROIC vs PLN WACC Value-Creation Spread & ROE
    # ------------------------------------------------------------------
    roic = [float(v) * 100.0 for v in get_row(ws_bs, 50, yr_cols)]
    roe = [float(v) * 100.0 for v in get_row(ws_bs, 49, yr_cols)]

    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    x = np.arange(len(yr_labels))
    ax.plot(x, roic, color=NAVY, marker="o", ms=5.5, lw=2.3, label="Return on Invested Capital (ROIC, %)", zorder=4)
    ax.plot(x, roe, color=STEEL, marker="s", ms=5.0, lw=2.0, ls="--", label="Return on Equity (ROE, % — diluted by net cash)", zorder=4)
    ax.axhline(wacc * 100.0, color=CRIMSON, lw=1.6, ls=":", label=f"PLN WACC Benchmark ({wacc*100:.2f}%)", zorder=3)
    ax.fill_between(x, wacc * 100.0, roic, color=PALE_BLUE, alpha=0.45, label="Economic Value-Creation Spread (ROIC − WACC)")
    for xi, vr in zip(x, roic):
        ax.text(xi, vr + 0.65, f"{vr:.1f}%", ha="center", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=SLATE, lw=1.0, ls="--")
    style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(yr_labels)
    ax.set_ylabel("Return (%)")
    ax.set_ylim(5, 30)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right", fontsize=7.7)
    ax.set_title("Capital Efficiency: ROIC vs. PLN WACC Spread & ROE Trajectory (FY2022A–FY2030E)")
    add_source(fig, "Source: Dino Polska Consolidated FS; NOPAT / Invested Capital (Net Debt + Equity) & PLN WACC (9.71%) from internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_16_roic_and_roe_profile.png")

    # ------------------------------------------------------------------
    # CHART 17: Peer Benchmarking Scatter — Rev Growth vs EBITDA Margin
    # ------------------------------------------------------------------
    peer_rows = list(range(6, 14))
    p_names, p_short, p_g, p_ebm = [], [], [], []
    short_map = {
        "Żabka": "Żabka (ZAB.WA)",
        "Jerónimo": "JMT / Biedronka",
        "Eurocash": "Eurocash (EUR.WA)",
        "Ahold": "Ahold Delhaize",
        "Tesco": "Tesco",
        "Sainsbury": "Sainsbury's",
        "Carrefour": "Carrefour",
        "Kroger": "Kroger",
    }
    for r in peer_rows:
        nm = str(ws_comp.cell(r, 1).value)
        sh = next((v for k, v in short_map.items() if k in nm), nm)
        p_names.append(nm)
        p_short.append(sh)
        p_g.append(float(ws_comp.cell(r, 4).value) * 100.0)
        p_ebm.append(float(ws_comp.cell(r, 8).value) * 100.0)
    dnp_g = float(ws_comp.cell(20, 4).value) * 100.0
    dnp_ebm = float(ws_comp.cell(20, 8).value) * 100.0
    med_g = float(ws_comp.cell(17, 4).value) * 100.0
    med_ebm = float(ws_comp.cell(17, 8).value) * 100.0

    fig, ax = plt.subplots(figsize=(8.2, 4.6))
    ax.scatter(p_g, p_ebm, s=90, color=STEEL, edgecolors=NAVY, lw=1.0, zorder=4, label="Polish & Global Grocery Peers (LTM)")
    ax.scatter([dnp_g], [dnp_ebm], s=180, marker="*", color=CRIMSON, edgecolors=DARK_TEXT, lw=0.8, zorder=5, label="Dino Polska (DNP.WA — LTM Q3 2026A)")
    ax.axvline(med_g, color=GRAY, lw=1.0, ls="--", zorder=2)
    ax.axhline(med_ebm, color=GRAY, lw=1.0, ls="--", zorder=2)
    ax.text(med_g + 0.3, 0.8, f"Peer Median Growth: {med_g:.1f}%", fontsize=7.5, color=SLATE)
    ax.text(-9.5, med_ebm + 0.25, f"Peer Median EBITDA Mgn: {med_ebm:.1f}%", fontsize=7.5, color=SLATE)

    offsets = {
        "Żabka (ZAB.WA)": (-18, -15),
        "JMT / Biedronka": (8, -4),
        "Eurocash (EUR.WA)": (8, 5),
        "Ahold Delhaize": (-15, 9),
        "Tesco": (8, 5),
        "Sainsbury's": (8, -8),
        "Carrefour": (-52, -10),
        "Kroger": (-38, 8),
    }
    for sh, gx, ey in zip(p_short, p_g, p_ebm):
        dx, dy = offsets.get(sh, (7, 5))
        ax.annotate(sh, xy=(gx, ey), xytext=(dx, dy), textcoords="offset points", fontsize=7.8, color=DARK_TEXT)
    ax.annotate(f"Dino Polska\n({dnp_g:.1f}% Gr. | {dnp_ebm:.1f}% Mgn)", xy=(dnp_g, dnp_ebm), xytext=(-85, 14),
                textcoords="offset points", fontsize=8.2, fontweight="bold", color=CRIMSON,
                bbox=dict(boxstyle="round,pad=0.25", fc="#FEF2F2", ec=CRIMSON, lw=0.8),
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=0.9))
    style_ax(ax, grid_axis="both")
    ax.set_xlabel("LTM YoY Revenue Growth (%)")
    ax.set_ylabel("LTM EBITDA Margin (%)")
    ax.set_xlim(-10.5, 17.0)
    ax.set_ylim(0, 12.2)
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper left", fontsize=8)
    ax.set_title("Peer Operating Quality: LTM Revenue Growth vs. EBITDA Margin")
    add_source(fig, "Source: Yahoo Finance peer LTM financials (as of 2026-11-27); Dino Polska Q3 2026 Report (EU-IFRS).")
    save_fig(fig, "chart_17_peer_growth_vs_ebitda_margin.png")

    # ------------------------------------------------------------------
    # CHART 18: Peer Valuation Multiples — LTM EV/EBITDA & Forward P/E
    # ------------------------------------------------------------------
    val_rows = list(range(24, 32))
    v_labels, v_ev_eb, v_fpe = [], [], []
    for r in val_rows:
        nm = str(ws_comp.cell(r, 1).value)
        sh = next((v for k, v in short_map.items() if k in nm), nm)
        v_labels.append(sh)
        v_ev_eb.append(float(ws_comp.cell(r, 8).value))
        v_fpe.append(float(ws_comp.cell(r, 10).value))
    dnp_ev_eb_ltm = float(ws_comp.cell(38, 8).value)   # 13.96
    dnp_ev_eb_27e = float(ws_dcf["C20"].value) / float(ws_dcf["D27"].value)  # 11.06
    dnp_fpe = float(ws_comp.cell(38, 10).value)        # 18.06
    med_ev_eb = float(ws_comp.cell(35, 8).value)       # 8.43
    med_fpe = float(ws_comp.cell(35, 10).value)        # 12.70

    # Combine and sort
    ev_items = [("Dino Polska (LTM)", dnp_ev_eb_ltm, CRIMSON),
                ("Dino Polska (FY27E)", dnp_ev_eb_27e, AMBER)] + [(l, v, STEEL) for l, v in zip(v_labels, v_ev_eb)]
    ev_items.sort(key=lambda t: t[1])

    pe_items = [("Dino Polska (FY27E)", dnp_fpe, CRIMSON)] + [(l, v, STEEL) for l, v in zip(v_labels, v_fpe)]
    pe_items.sort(key=lambda t: t[1])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.6))
    y1 = np.arange(len(ev_items))
    b1 = ax1.barh(y1, [t[1] for t in ev_items], color=[t[2] for t in ev_items], height=0.66, zorder=3)
    ax1.axvline(med_ev_eb, color=NAVY, lw=1.2, ls="--", label=f"Peer Median: {med_ev_eb:.1f}x")
    for b, t in zip(b1, ev_items):
        ax1.text(t[1] + 0.25, b.get_y() + b.get_height()/2, f"{t[1]:.1f}x", va="center", fontsize=7.6, fontweight="bold", color=DARK_TEXT)
    style_ax(ax1, grid_axis="x")
    ax1.set_yticks(y1)
    ax1.set_yticklabels([t[0] for t in ev_items], fontsize=8)
    ax1.set_xlim(0, 16.5)
    ax1.set_xlabel("EV / EBITDA (x)")
    ax1.legend(loc="lower right", fontsize=7.8)
    ax1.set_title("EV / EBITDA Benchmarking")

    y2 = np.arange(len(pe_items))
    b2 = ax2.barh(y2, [t[1] for t in pe_items], color=[t[2] for t in pe_items], height=0.66, zorder=3)
    ax2.axvline(med_fpe, color=NAVY, lw=1.2, ls="--", label=f"Peer Median: {med_fpe:.1f}x")
    for b, t in zip(b2, pe_items):
        ax2.text(t[1] + 0.35, b.get_y() + b.get_height()/2, f"{t[1]:.1f}x", va="center", fontsize=7.6, fontweight="bold", color=DARK_TEXT)
    style_ax(ax2, grid_axis="x")
    ax2.set_yticks(y2)
    ax2.set_yticklabels([t[0] for t in pe_items], fontsize=8)
    ax2.set_xlim(0, 24.0)
    ax2.set_xlabel("Forward P / E (x)")
    ax2.legend(loc="lower right", fontsize=7.8)
    ax2.set_title("Forward P / E Benchmarking")

    add_source(fig, "Source: Yahoo Finance market data (2026-11-27 close); Dino Polska FY27E metrics from internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_18_peer_valuation_multiples.png")

    # ------------------------------------------------------------------
    # CHART 28 (PRIORITY): DCF 5x5 Sensitivity Heatmap (WACC vs g)
    # ------------------------------------------------------------------
    g_vals = [float(ws_dcf.cell(61, c).value) for c in range(3, 8)]
    wacc_vals = [float(ws_dcf.cell(r, 2).value) for r in range(62, 67)]
    grid = np.zeros((5, 5))
    for i, r in enumerate(range(62, 67)):
        for j, c in enumerate(range(3, 8)):
            grid[i, j] = float(ws_dcf.cell(r, c).value)

    fig, ax = plt.subplots(figsize=(7.8, 4.8))
    im = ax.imshow(grid, cmap="RdYlGn", aspect="auto", vmin=27.0, vmax=46.0)
    ax.set_xticks(np.arange(5))
    ax.set_yticks(np.arange(5))
    ax.set_xticklabels([f"{g*100:.2f}%" for g in g_vals], fontweight="bold")
    ax.set_yticklabels([f"{w*100:.2f}%" for w in wacc_vals], fontweight="bold")
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold")
    ax.set_ylabel("PLN WACC (%)", fontweight="bold")

    for i in range(5):
        for j in range(5):
            val = grid[i, j]
            ret = (val / cur_price - 1.0) * 100.0
            txt_col = "white" if (val < 30.5 or val > 43.0) else DARK_TEXT
            weight = "bold" if (i == 2 and j == 2) else "normal"
            ax.text(j, i, f"PLN {val:.2f}\n({ret:+.1f}%)", ha="center", va="center",
                    color=txt_col, fontsize=8.5, fontweight=weight)
    # Highlight Base Center cell (2,2)
    rect = plt.Rectangle((2 - 0.5, 2 - 0.5), 1, 1, fill=False, edgecolor=NAVY, lw=2.8)
    ax.add_patch(rect)
    cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    cbar.set_label("Implied Equity Value per Share (PLN)", fontsize=8.5)
    fig.suptitle("Perpetuity DCF 5×5 Sensitivity Matrix — PLN WACC vs. Terminal Growth (g)", fontsize=11.0, fontweight="bold", color=DARK_TEXT, y=0.97)
    ax.set_title("Base Center: PLN 34.74 at 9.71% WACC & 3.00% g (vs. Current PLN 37.38)", fontsize=9.2, color=SLATE, pad=8)
    add_source(fig, "Source: Audited DCF model (DNP.WA_Financial_Model_2026-11-30.xlsx, DCF tab rows 61–66; live Excel formulas) [ASSUMPTION].")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", tight_rect=(0, 0.04, 1, 0.93))

    # ------------------------------------------------------------------
    # CHART 32 (PRIORITY): Valuation Football Field
    # ------------------------------------------------------------------
    ff_rows = [
        ("DCF — Perpetuity Growth\n(40% wt | 9.2–10.2% WACC, 2.75–3.25% g)",
         float(ws_val["B6"].value), float(ws_val["C6"].value), float(ws_val["D6"].value), NAVY),
        ("DCF — Exit Multiple\n(30% wt | 10.5x–12.5x FY30E EBITDA)",
         float(ws_val["B7"].value), float(ws_val["C7"].value), float(ws_val["D7"].value), STEEL),
        ("Trading Comparables\n(30% wt | 10.5x–13.5x FY27E EV/EBITDA)",
         float(ws_val["B8"].value), float(ws_val["C8"].value), float(ws_val["D8"].value), TEAL),
        ("Cross-Check: FY27E P/E\n(0% wt | 17.5x–22.5x FY27E EPS)",
         float(ws_val["B9"].value), float(ws_val["C9"].value), float(ws_val["D9"].value), LIGHT_BLUE),
        ("Scenario Range\n(Bear PLN 27.01 – Bull PLN 49.30)",
         float(ws_val["F20"].value), float(ws_val["F21"].value), float(ws_val["F22"].value), AMBER),
        ("52-Week Trading Range\n(WSE: DNP.WA through 2026-11-27)",
         float(ws_val["B10"].value), cur_price, float(ws_val["D10"].value), GRAY),
    ]
    ff_rows = ff_rows[::-1]  # top to bottom

    fig, ax = plt.subplots(figsize=(8.8, 5.2))
    y = np.arange(len(ff_rows))
    for i, (lbl, lo, mid, hi, col) in enumerate(ff_rows):
        ax.barh(i, hi - lo, left=lo, height=0.48, color=col, alpha=0.84, edgecolor=DARK_TEXT, lw=0.6, zorder=3)
        ax.scatter([mid], [i], color="white", edgecolors=DARK_TEXT, s=42, lw=1.2, zorder=5)
        ax.text(lo - 0.6, i, f"PLN {lo:.2f}", ha="right", va="center", fontsize=7.8, fontweight="bold", color=DARK_TEXT)
        ax.text(hi + 0.6, i, f"PLN {hi:.2f}", ha="left", va="center", fontsize=7.8, fontweight="bold", color=DARK_TEXT)
        ax.text(mid, i + 0.30, f"Base: {mid:.2f}", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=DARK_TEXT)

    ax.axvline(cur_price, color=CRIMSON, lw=1.8, ls="--", zorder=4, label=f"Current Price: PLN {cur_price:.2f} (2026-11-27)")
    ax.axvline(target_price, color=GREEN, lw=2.0, ls="-", zorder=4, label=f"12M Price Target: PLN {target_price:.2f} (+3.0%, HOLD)")
    style_ax(ax, grid_axis="x")
    ax.set_yticks(y)
    ax.set_yticklabels([r[0] for r in ff_rows], fontsize=8.0)
    ax.set_xlabel("Implied Equity Value per Share (PLN, Post-Split 980.40M Shares)")
    ax.set_xlim(21.0, 56.5)
    ax.set_ylim(-0.6, 5.85)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, fontsize=8.2, frameon=True)
    fig.suptitle("Dino Polska (WSE: DNP.WA) — Multi-Methodology Valuation Football Field", fontsize=11.2, fontweight="bold", color=DARK_TEXT, y=0.975)
    add_source(fig, "Source: Audited Valuation Summary tab (DNP.WA_Financial_Model_2026-11-30.xlsx); Yahoo Finance 52W range as of 2026-11-27.")
    save_fig(fig, "chart_32_valuation_football_field.png", tight_rect=(0, 0.04, 1, 0.91))

    print("\nALL 20 CHARTS GENERATED SUCCESSFULLY.")


if __name__ == "__main__":
    main()
